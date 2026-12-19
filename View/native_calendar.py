"""Календарь Windows или macOS для выбора одной даты."""

import base64
from datetime import date
import os
from pathlib import Path
import subprocess
import sys


_WINDOWS_POPUP = """
$ErrorActionPreference = 'Stop'
# CustomTkinter passes button coordinates in physical pixels.
Add-Type -Namespace Calendar -Name Dpi -MemberDefinition @'
[System.Runtime.InteropServices.DllImport("shcore.dll")]
public static extern int SetProcessDpiAwareness(int awareness);
'@
[void][Calendar.Dpi]::SetProcessDpiAwareness(2)
Add-Type -AssemblyName System.Windows.Forms
[System.Windows.Forms.Application]::EnableVisualStyles()

$form = New-Object System.Windows.Forms.Form
$form.FormBorderStyle = 'None'
$form.ShowInTaskbar = $false
$form.StartPosition = 'Manual'
$form.TopMost = $true
$form.KeyPreview = $true
$form.AutoSize = $true
$form.AutoSizeMode = 'GrowAndShrink'

$layout = New-Object System.Windows.Forms.FlowLayoutPanel
$layout.AutoSize = $true
$layout.AutoSizeMode = 'GrowAndShrink'
$layout.FlowDirection = 'TopDown'
$layout.Padding = New-Object System.Windows.Forms.Padding(3)
$form.Controls.Add($layout)

$calendar = New-Object System.Windows.Forms.MonthCalendar
$calendar.MaxSelectionCount = 1
$culture = [System.Globalization.CultureInfo]::InvariantCulture
$calendar.SetDate([DateTime]::ParseExact('__DATE__', 'yyyy-MM-dd', $culture))
$layout.Controls.Add($calendar)
$calendar.Add_DateSelected({ $form.DialogResult = 'OK' })

if (__CLEAR__) {
    $clear = New-Object System.Windows.Forms.Button
    $clear.Text = 'Очистить дату'
    $clear.AutoSize = $true
    $clear.DialogResult = 'Retry'
    $layout.Controls.Add($clear)
}
$form.Add_KeyDown({
    param($sender, $eventArgs)
    if ($eventArgs.KeyCode -eq 'Escape') { $form.DialogResult = 'Cancel' }
    if ($eventArgs.KeyCode -eq 'Enter') { $form.DialogResult = 'OK' }
})
$form.Add_Deactivate({
    if ($form.DialogResult -eq 'None') { $form.DialogResult = 'Cancel' }
})
$form.PerformLayout()
$anchor = New-Object System.Drawing.Point(__X__, __BOTTOM__)
$screen = [System.Windows.Forms.Screen]::FromPoint($anchor).WorkingArea
$left = [Math]::Max($screen.Left, [Math]::Min($anchor.X, $screen.Right - $form.Width))
$top = $anchor.Y
if ($top + $form.Height -gt $screen.Bottom) {
    $top = [Math]::Max($screen.Top, __TOP__ - $form.Height)
}
$form.Location = New-Object System.Drawing.Point($left, $top)

try {
    switch ($form.ShowDialog()) {
        OK { $calendar.SelectionStart.ToString('yyyy-MM-dd', $culture) }
        Retry { 'clear' }
        default { 'cancel' }
    }
} finally {
    $form.Dispose()
}
"""


def open_calendar(widget, current: date | None) -> subprocess.Popen:
    initial = (current or date.today()).isoformat()
    left = widget.winfo_rootx()
    top = widget.winfo_rooty()
    bottom = top + widget.winfo_height()
    options = {}
    if sys.platform == "darwin":
        args = [initial, str(left), str(top), str(widget.winfo_width()), str(widget.winfo_height()),
                str(int(current is not None))]
        command = [sys.executable, str(Path(__file__).with_name("mac_calendar.py")), *args]
    elif sys.platform == "win32":
        script = (_WINDOWS_POPUP.replace("__DATE__", initial)
                  .replace("__X__", str(left)).replace("__TOP__", str(top))
                  .replace("__BOTTOM__", str(bottom)).replace("__CLEAR__", "$true" if current else "$false"))
        encoded = base64.b64encode(script.encode("utf-16-le")).decode("ascii")
        powershell = Path(os.environ["SystemRoot"]) / "System32/WindowsPowerShell/v1.0/powershell.exe"
        command = [str(powershell), "-NoProfile", "-STA", "-EncodedCommand", encoded]
        options["creationflags"] = subprocess.CREATE_NO_WINDOW
    else:
        raise OSError("Нативный календарь доступен в Windows и macOS.")

    return subprocess.Popen(command, stdout=subprocess.PIPE, stderr=subprocess.DEVNULL, **options)


def read_date(process: subprocess.Popen, current: date | None) -> date | None:
    output, _ = process.communicate()
    if process.returncode:
        raise subprocess.CalledProcessError(process.returncode, process.args)
    selection = output.decode("ascii").strip()
    if selection == "cancel":
        return current
    if selection == "clear":
        return None
    return date.fromisoformat(selection)
