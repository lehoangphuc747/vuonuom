Attribute VB_Name = "ThisWorkbook"
Attribute VB_Base = "0{00020819-0000-0000-C000-000000000046}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = True
' =========================================================================
' CODE CHO THISWORKBOOK (T? Ð?NG BACKUP THEO NGÀY VÀO THU M?C RIÊNG + T? Ð?NG LUU)
' =========================================================================

Public NextSaveTime As Double

Private Sub Workbook_Open()
    On Error Resume Next
    Application.Visible = False
    
    ' --- T? Ð?NG SAO LUU D?A TRÊN ÐU?NG D?N TRONG NAME RANGE ---
    Dim backupPath As String, destFile As String
    Dim fso As Object, fName As String, dotPos As Long, baseName As String, fileExt As String
    
    If ThisWorkbook.Path = "" Then GoTo SkipBackup
    
    ' Ð?c du?ng d?n t? Name Range "BackupFolderPath"
    On Error Resume Next
    backupPath = ThisWorkbook.Names("BackupFolderPath").RefersTo
    backupPath = Replace(backupPath, "=", "")
    backupPath = Replace(backupPath, """", "")
    On Error GoTo 0
    
    ' N?u Name Range tr?ng ho?c du?ng d?n không h?p l?, m?c d?nh dùng thu m?c g?c c?a file
    If backupPath = "" Or InStr(backupPath, ":") = 0 Then
        backupPath = ThisWorkbook.Path & "\Backup\"
    End If
    
    ' Ð?m b?o du?ng d?n có "\" ? cu?i
    If Right(backupPath, 1) <> "\" Then backupPath = backupPath & "\"
    
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(backupPath) Then
        fso.CreateFolder backupPath
    End If
    
    ' T?o tên file backup
    fName = ThisWorkbook.name
    dotPos = InStrRev(fName, ".")
    baseName = Left(fName, dotPos - 1)
    fileExt = Mid(fName, dotPos)
    destFile = backupPath & baseName & "_" & Format(Date, "yyyy-mm-dd") & fileExt
    
    ' Luu file chính và sao luu
    ThisWorkbook.Save
    If Not fso.FileExists(destFile) Then
        ThisWorkbook.SaveCopyAs destFile
    End If

SkipBackup:
    ' 3. B?t Form dang nh?p
    frmDangNhap.Show
    
    ' 4. Các tác v? ng?m
    On Error Resume Next
    ThisWorkbook.Sheets("Báo cáo").Activate
    ThisWorkbook.Sheets("Chi tiet dat hang").Protect UserInterfaceOnly:=True
    Call BatDauTuDongLuu
    On Error GoTo 0
End Sub

' Lên l?ch ch?y l?i sau m?i 1 phút
Public Sub BatDauTuDongLuu()
    NextSaveTime = Now + TimeValue("00:01:00")
    Application.OnTime NextSaveTime, "LuuFileTuDong"
End Sub

' Th?c hi?n luu file ng?m
Public Sub LuuFileTuDong()
    On Error Resume Next
    Application.DisplayAlerts = False
    ThisWorkbook.Save
    Application.DisplayAlerts = True
    On Error GoTo 0
    
    ' Ti?p t?c lên l?ch cho phút ti?p theo
    Call BatDauTuDongLuu
End Sub

' Khi t?t file thì h?y l?ch h?n gi? d? gi?i phóng b? nh?
Private Sub Workbook_BeforeClose(Cancel As Boolean)
    On Error Resume Next
    Application.OnTime NextSaveTime, "LuuFileTuDong", , False
    On Error GoTo 0
End Sub
