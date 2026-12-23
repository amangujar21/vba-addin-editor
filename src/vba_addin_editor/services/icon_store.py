"""Office's own icons (imageMso) for the Ribbon view, kept on disk once read.

``picture`` answers at once from what is known; ``request`` has the missing
ones read on a thread (``platform/office_icons.py`` starts a hidden Excel for
it, some seconds) and ``version`` tells the window when there is more to draw.
The icons stay on this computer: they are Microsoft's, so none ship with the
program. A new Office build may draw them anew, so each has a folder of its own.
"""

from __future__ import annotations

import io
import re
import shutil
import tempfile
import threading
from collections.abc import Callable, Iterable
from pathlib import Path

from vba_addin_editor.adapters.pyopenvba_adapter import write_code_addin
from vba_addin_editor.platform import office_icons
from vba_addin_editor.platform.paths import appdata_root

_NAME_RE = re.compile(r"[A-Za-z0-9_]{1,120}")
_PROBE = "AutoSum"  # a plain stroke with no fill: shows which ground Office drew for
_NEUTRAL = 24  # how far apart the channels of a grey may be

Reader = Callable[..., office_icons.IconBits]


def is_icon_name(name: str) -> bool:
    return _NAME_RE.fullmatch(name) is not None


def flip_greys(pixels: bytes) -> bytes:
    """Greys of BGRA or RGBA pixels turned from light to dark and back; colours stay.

    That is the difference between Office's icons for a dark and a light ground.
    """
    out = bytearray(pixels)
    for i in range(0, len(out), 4):
        a, b, c = out[i], out[i + 1], out[i + 2]
        if max(a, b, c) - min(a, b, c) <= _NEUTRAL:
            out[i], out[i + 1], out[i + 2] = 255 - a, 255 - b, 255 - c
    return bytes(out)


def drawn_for_dark(probe: bytes) -> bool:
    """Whether Office drew ``probe`` (BGRA) in light strokes, for a dark ground."""
    solid = [probe[i] for i in range(0, len(probe), 4) if probe[i + 3] >= 200]
    return not solid or sum(solid) / len(solid) >= 128


class IconStore:
    """Icons by name and size in pixels; one reading at a time."""

    def __init__(self, folder: Path | None = None, reader: Reader | None = None) -> None:
        self._base = folder if folder is not None else appdata_root() / "office-icons"
        self._reader = reader
        self._folder: Path | None = None
        self._dark: dict[tuple[str, int], bytes | None] = {}  # PNG for a dark ground; None: not on disk
        self._light: dict[tuple[str, int], bytes] = {}
        self._unknown: set[str] = set()
        self._looked: set[str] = set()  # names whose .none file was looked for: a redraw asks for every icon
        self._tried: set[tuple[str, int]] = set()
        self._thread: threading.Thread | None = None
        self._cancel = threading.Event()
        self._lock = threading.Lock()
        self.version = 0  # one more after every reading
        self.error = ""  # why the last reading failed, for the user

    # -- what is known -------------------------------------------------------

    def _dir(self) -> Path:
        if self._folder is None:
            exe = office_icons.excel_path()
            try:
                build = f"{exe.stat().st_mtime_ns:x}" if exe is not None else "none"
            except OSError:
                build = "none"
            self._folder = self._base / build
        return self._folder

    def _file(self, name: str, edge: int) -> Path:
        # Windows file names ignore case, and so does Office with icon names.
        return self._dir() / f"{name}.{edge}.png"

    def picture(self, name: str, edge: int, *, dark: bool = True) -> bytes | None:
        """The PNG of icon ``name`` for a dark or a light ground; None while it is not known."""
        if not is_icon_name(name):
            return None
        key = (name.casefold(), edge)
        with self._lock:
            if key not in self._dark:
                try:
                    self._dark[key] = self._file(name, edge).read_bytes()
                except OSError:
                    self._dark[key] = None
            data = self._dark[key]
            if data is None or dark:
                return data
            if key not in self._light:
                self._light[key] = _flipped_png(data)
            return self._light[key]

    def is_unknown(self, name: str) -> bool:
        """Whether Office is known to have no such icon (it then shows none)."""
        key = name.casefold()
        if key not in self._looked:
            self._looked.add(key)
            if not is_icon_name(name) or (self._dir() / f"{name}.none").is_file():
                self._unknown.add(key)
        return key in self._unknown

    # -- reading more ----------------------------------------------------------

    @property
    def busy(self) -> bool:
        return self._thread is not None and self._thread.is_alive()

    def missing(self, names: Iterable[str], edges: Iterable[int]) -> set[str]:
        sizes = set(edges)
        return {
            name for name in set(names)
            if not self.is_unknown(name)
            and any(self.picture(name, e) is None and (name.casefold(), e) not in self._tried for e in sizes)
        }

    def request(self, names: Iterable[str], edges: Iterable[int]) -> bool:
        """Read what is missing on a thread. True while a reading is under way."""
        if self.busy:
            return True
        sizes = sorted(set(edges))
        wanted = self.missing(names, sizes)
        if not wanted:
            return False
        self._tried |= {(name.casefold(), edge) for name in wanted for edge in sizes}
        # Not a daemon: closing the editor must not leave the hidden Excel behind.
        self._thread = threading.Thread(target=self._read, args=(wanted, sizes), name="vbaae-icons")
        self._thread.start()
        return True

    def cancel(self) -> None:
        """The window closes: end the reading as soon as Excel lets go."""
        self._cancel.set()

    def join(self) -> None:
        if self._thread is not None:
            self._thread.join()

    def _read(self, names: set[str], sizes: list[int]) -> None:
        error = ""
        try:
            reader = self._reader or office_icons.read_icons
            with tempfile.TemporaryDirectory(prefix="vbaae-icons-", ignore_cleanup_errors=True) as work:
                found = reader(names | {_PROBE}, sizes, write_code_addin, Path(work), cancelled=self._cancel)
            self._keep(found, names)
        except office_icons.IconReadError as exc:
            error = str(exc)
        except OSError as exc:
            error = f"Office's icons could not be kept ({exc})."
        self.error = error
        self.version += 1

    def _keep(self, found: office_icons.IconBits, names: set[str]) -> None:
        folder = self._dir()
        folder.mkdir(parents=True, exist_ok=True)
        fresh: dict[tuple[str, int], bytes] = {}
        for (name, edge), pixels in found.pixels.items():
            probe = found.pixels.get((_PROBE, edge))
            if probe is not None and not drawn_for_dark(probe):
                pixels = flip_greys(pixels)
            data = _png(pixels, edge)
            fresh[name.casefold(), edge] = data
            self._file(name, edge).write_bytes(data)
        unknown = {name for name in found.unknown if name in names}
        for name in unknown:
            (folder / f"{name}.none").touch()
        with self._lock:
            self._dark.update(fresh)
            for key in fresh:
                self._light.pop(key, None)
            self._unknown |= {name.casefold() for name in unknown}
        for other in self._base.iterdir():  # of Office builds before this one
            if other.is_dir() and other != folder:
                shutil.rmtree(other, ignore_errors=True)


def _png(pixels: bytes, edge: int) -> bytes:
    from PIL import Image

    out = io.BytesIO()
    Image.frombuffer("RGBA", (edge, edge), pixels, "raw", "BGRA", 0, 1).save(out, "PNG")
    return out.getvalue()


def _flipped_png(data: bytes) -> bytes:
    from PIL import Image

    with Image.open(io.BytesIO(data)) as image:
        picture = image.convert("RGBA")
    out = io.BytesIO()
    Image.frombytes("RGBA", picture.size, flip_greys(picture.tobytes())).save(out, "PNG")
    return out.getvalue()
