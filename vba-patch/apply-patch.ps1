# Tao ban v23 tu v22: them modAutoFit + chen "FitForm Me" vao moi UserForm.
# Can bat: Excel > File > Options > Trust Center > Trust Center Settings >
#          Macro Settings > [x] Trust access to the VBA project object model
param(
    [string]$Src = "$PSScriptRoot\..\Phieu-giao-hang-v22.xlsm",
    [string]$Dst = "$PSScriptRoot\..\Phieu-giao-hang-v23.xlsm"
)
$ErrorActionPreference = 'Stop'
$Src = (Resolve-Path $Src).Path
if (Test-Path $Dst) { throw "Da co $Dst - xoa hoac doi ten truoc khi chay lai." }
Copy-Item $Src $Dst
$Dst = (Resolve-Path $Dst).Path

$xl = New-Object -ComObject Excel.Application
try {
    $xl.Visible = $false
    $xl.DisplayAlerts = $false
    $xl.EnableEvents = $false
    $xl.AutomationSecurity = 3   # tat macro khi mo, khong chay Workbook_Open
    $wb = $xl.Workbooks.Open($Dst)
    $proj = $wb.VBProject
    $null = $proj.VBComponents.Import("$PSScriptRoot\modAutoFit.bas")

    foreach ($c in $proj.VBComponents) {
        if ($c.Type -ne 3) { continue }   # 3 = UserForm
        $cm = $c.CodeModule
        $all = if ($cm.CountOfLines -gt 0) { $cm.Lines(1, $cm.CountOfLines) } else { '' }
        if ($all -match 'FitForm Me') { "skip  $($c.Name)"; continue }
        $body = 0
        try { $body = $cm.ProcBodyLine('UserForm_Initialize', 0) } catch {}
        if ($body -gt 0) {
            $cm.InsertLines($body + 1, '    FitForm Me')
        } else {
            $cm.AddFromString("Private Sub UserForm_Initialize()`r`n    FitForm Me`r`nEnd Sub")
        }
        "ok    $($c.Name)"
    }
    $wb.Save()
    $wb.Close($false)
} finally {
    $xl.Quit()
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
}
"Xong: $Dst"
