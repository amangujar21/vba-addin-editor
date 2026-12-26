<#
.SYNOPSIS
  Find a ribbon button in a running Office window by its label, through UI
  Automation, and optionally click it. Used by the live-reload tests to prove a
  button is really on the ribbon Office built, not only in the file's XML.

.PARAMETER ProcessId  Office process whose main window holds the ribbon.
.PARAMETER Tab        Label of the ribbon tab to select first.
.PARAMETER Button     Label of the button to look for.
.PARAMETER Menu       Menus to open on the way to the button, outermost first, separated by |.
.PARAMETER Picture    File for a picture of the Office window's top part with the menus open.
.PARAMETER Click      Invoke the button once found.

FOUND is followed by the labels of the button's group in the order Office shows
them. WAS SELECTED: the tab was showing already. Prints FOUND / CLICKED, or MISSING: <what>; exit code 0 only when found
(and clicked, with -Click).
#>
param(
    [Parameter(Mandatory = $true)][int]$ProcessId,
    [Parameter(Mandatory = $true)][string]$Tab,
    [Parameter(Mandatory = $true)][string]$Button,
    [string]$Menu = "",
    [string]$Picture = "",
    [switch]$Click,
    [int]$TimeoutSeconds = 20
)

Add-Type -AssemblyName UIAutomationClient
Add-Type -AssemblyName UIAutomationTypes
$ae = [System.Windows.Automation.AutomationElement]
$tree = [System.Windows.Automation.TreeScope]

function Find-Named($root, [string]$name, $controlType) {
    $byName = New-Object System.Windows.Automation.PropertyCondition($ae::NameProperty, $name)
    $byType = New-Object System.Windows.Automation.PropertyCondition($ae::ControlTypeProperty, $controlType)
    $both = New-Object System.Windows.Automation.AndCondition($byName, $byType)
    # Office redraws its ribbon when its window becomes active: what goes meanwhile is not found yet.
    try { return $root.FindFirst($tree::Descendants, $both) } catch { return $null }
}

function Wait-For([scriptblock]$probe) {
    $deadline = (Get-Date).AddSeconds($TimeoutSeconds)
    do {
        $found = & $probe
        if ($found) { return $found }
        Start-Sleep -Milliseconds 250
    } while ((Get-Date) -lt $deadline)
    return $null
}

# Not through the desktop's own element: it asks every window there is, and one of a
# program that has died never answers.
Add-Type -Name Windows -Namespace Native -MemberDefinition @'
public delegate bool Visit(IntPtr window, IntPtr extra);
[DllImport("user32.dll")] static extern bool EnumWindows(Visit visit, IntPtr extra);
[DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr window, out uint process);
[DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr window);
public static IntPtr[] Of(uint process) {
    var found = new System.Collections.Generic.List<IntPtr>();
    EnumWindows((window, extra) => {
        uint owner; GetWindowThreadProcessId(window, out owner);
        if (owner == process && IsWindowVisible(window)) found.Add(window);
        return true;
    }, IntPtr.Zero);
    return found.ToArray();
}
'@
function Get-OfficeWindows {
    foreach ($h in [Native.Windows]::Of($ProcessId)) { try { $ae::FromHandle($h) } catch { } }
}

# Office can have several top-level windows (a dialog, a second document);
# look in each for the tab.
function Find-InWindows([string]$name, $controlType) {
    foreach ($w in Get-OfficeWindows) {
        $hit = Find-Named $w $name $controlType
        if ($hit) { return @($w, $hit) }
    }
    return $null
}

function Describe-Windows {
    foreach ($w in Get-OfficeWindows) {
        Write-Output ("  window [" + $w.Current.Name + "] class=" + $w.Current.ClassName)
        $isTab = New-Object System.Windows.Automation.PropertyCondition(
            $ae::ControlTypeProperty, [System.Windows.Automation.ControlType]::TabItem)
        $names = @($w.FindAll($tree::Descendants, $isTab) | ForEach-Object { $_.Current.Name })
        Write-Output ("    tabs: " + ($names -join " | "))
    }
}

# A button found while Office is still redrawing is one it is about to drop.
Start-Sleep -Milliseconds 700
$found = Wait-For { Find-InWindows $Tab ([System.Windows.Automation.ControlType]::TabItem) }
if (-not $found) { Write-Output "MISSING: tab $Tab"; Describe-Windows; exit 1 }
$window = $found[0]
$selection = $found[1].GetCurrentPattern([System.Windows.Automation.SelectionItemPattern]::Pattern)
if ($selection.Current.IsSelected) { Write-Output "WAS SELECTED" }
$found[1].GetCurrentPattern([System.Windows.Automation.SelectionItemPattern]::Pattern).Select()

function Find-Doing([string]$name, $pattern) {
    # An open menu is a window of its own, and Office gives its items various control types.
    $byName = New-Object System.Windows.Automation.PropertyCondition($ae::NameProperty, $name)
    foreach ($w in Get-OfficeWindows) {
        try {
            foreach ($e in $w.FindAll($tree::Descendants, $byName)) {
                $can = $null
                if ($e.TryGetCurrentPattern($pattern, [ref]$can)) { return @($e, $can) }
            }
        } catch { }
    }
    return $null
}

if ($Menu) {
    foreach ($name in $Menu.Split("|")) {
        $open = Wait-For { Find-Doing $name ([System.Windows.Automation.ExpandCollapsePattern]::Pattern) }
        if (-not $open) { Write-Output "MISSING: menu $name"; Describe-Windows; exit 1 }
        $open[1].Expand()
        Start-Sleep -Milliseconds 500
        Write-Output "OPENED $name"
    }
    $item = Wait-For { Find-Doing $Button ([System.Windows.Automation.InvokePattern]::Pattern) }
    if (-not $item) { Write-Output "MISSING: button $Button"; Describe-Windows; exit 1 }
    Write-Output "FOUND"
    if ($Picture) {
        Add-Type -AssemblyName System.Drawing
        Add-Type -Name Dpi -Namespace Native -MemberDefinition '[DllImport("user32.dll")] public static extern bool SetProcessDPIAware();'
        [Native.Dpi]::SetProcessDPIAware() | Out-Null
        $box = $window.Current.BoundingRectangle
        $size = New-Object System.Drawing.Size([int][Math]::Min($box.Width, 1100), [int][Math]::Min($box.Height, 520))
        $image = New-Object System.Drawing.Bitmap($size.Width, $size.Height)
        $draw = [System.Drawing.Graphics]::FromImage($image)
        $draw.CopyFromScreen([int]$box.X, [int]$box.Y, 0, 0, $size)
        $image.Save($Picture)
    }
    if ($Click) { $item[1].Invoke(); Write-Output "CLICKED" }
    exit 0
}

$target = Wait-For { Find-Named $window $Button ([System.Windows.Automation.ControlType]::Button) }
if (-not $target) { Write-Output "MISSING: button $Button"; Describe-Windows; exit 1 }
Write-Output "FOUND"
$walk = [System.Windows.Automation.TreeWalker]::ControlViewWalker
$labels = @()
$item = $walk.GetFirstChild($walk.GetParent($target))
while ($item) { $labels += $item.Current.Name; $item = $walk.GetNextSibling($item) }
Write-Output ("ORDER: " + ($labels -join " | "))
if ($Click) {
    # A toggleButton is pressed through its Toggle pattern; Invoke does not change it.
    $toggle = $null
    if ($target.TryGetCurrentPattern([System.Windows.Automation.TogglePattern]::Pattern, [ref]$toggle)) {
        $toggle.Toggle()
    } else {
        $target.GetCurrentPattern([System.Windows.Automation.InvokePattern]::Pattern).Invoke()
    }
    Write-Output "CLICKED"
}
exit 0
