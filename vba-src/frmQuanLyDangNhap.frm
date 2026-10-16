Attribute VB_Name = "frmQuanLyDangNhap"
Attribute VB_Base = "0{4173F833-6380-4DF7-A487-F7F0BE48B526}{C3E656C7-F133-4B7E-9B20-2E3E59C424B4}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
' =========================================================================
' CODE FORM QU?N LÝ ÐANG NH?P (frmQuanLyDangNhap) - C?P NH?T THÊM ÐU?NG D?N PDF/EXCEL
' =========================================================================

Private Sub UserForm_Initialize()
    On Error Resume Next
    
    ' N?p m?t kh?u vào các ô tuong ?ng
    Me.txtMatKhauAdmin.Text = GetSettingPass("AdminPass", "admin123")
    Me.txtMatKhauNhanVien.Text = GetSettingPass("StaffPass", "123")
    Me.txtMatKhauXacNhan.Text = GetSettingPass("ConfirmPass", "123456")
    
    ' N?p du?ng d?n Backup hi?n t?i lên ô txtBackupPath
    Dim curPath As String
    curPath = ThisWorkbook.Names("BackupFolderPath").RefersTo
    curPath = Replace(curPath, "=", "")
    curPath = Replace(curPath, """", "")
    If curPath = "" Then curPath = ThisWorkbook.Path
    Me.txtBackupPath.Text = curPath
    
    ' N?p du?ng d?n Xu?t PDF/Excel hi?n t?i lên ô txtPDFPath
    Dim pdfPath As String
    pdfPath = ThisWorkbook.Names("PDFExportPath").RefersTo
    pdfPath = Replace(pdfPath, "=", "")
    pdfPath = Replace(pdfPath, """", "")
    If pdfPath = "" Then pdfPath = ThisWorkbook.Path ' M?c d?nh chung thu m?c file n?u chua có
    Me.txtPDFPath.Text = pdfPath
    
    On Error GoTo 0
End Sub

' NÚT LUU M?T KH?U VÀ ÐU?NG D?N (btnLuu_Click)
Private Sub btnLuu_Click()
    ' 1. Ki?m tra không du?c d? tr?ng b?t k? ô nào
    If Trim(Me.txtMatKhauAdmin.Text) = "" Then
        MsgBox "Vui long nhap Mat khau Quan tri vien!", vbExclamation, "Thong Bao"
        Me.txtMatKhauAdmin.SetFocus: Exit Sub
    End If
    
    If Trim(Me.txtMatKhauNhanVien.Text) = "" Then
        MsgBox "Vui long nhap Mat khau Nhan vien!", vbExclamation, "Thong Bao"
        Me.txtMatKhauNhanVien.SetFocus: Exit Sub
    End If
    
    If Trim(Me.txtMatKhauXacNhan.Text) = "" Then
        MsgBox "Vui long nhap Mat khau Xac nhan!", vbExclamation, "Thong Bao"
        Me.txtMatKhauXacNhan.SetFocus: Exit Sub
    End If
    
    If Trim(Me.txtBackupPath.Text) = "" Then
        MsgBox "Vui long nhap duong dan file Backup!", vbExclamation, "Thong Bao"
        Me.txtBackupPath.SetFocus: Exit Sub
    End If
    
    If Trim(Me.txtPDFPath.Text) = "" Then
        MsgBox "Vui long nhap duong dan xuat PDF/Excel!", vbExclamation, "Thong Bao"
        Me.txtPDFPath.SetFocus: Exit Sub
    End If
    
    ' 2. Luu m?t kh?u vào h? th?ng Excel
    Call SaveSettingPass("AdminPass", Trim(Me.txtMatKhauAdmin.Text))
    Call SaveSettingPass("StaffPass", Trim(Me.txtMatKhauNhanVien.Text))
    Call SaveSettingPass("ConfirmPass", Trim(Me.txtMatKhauXacNhan.Text))
    
    ' 3. Luu du?ng d?n thu m?c Backup và PDF vào Name Range
    ThisWorkbook.Names.Add name:="BackupFolderPath", RefersTo:="=""" & Trim(Me.txtBackupPath.Text) & """"
    ThisWorkbook.Names.Add name:="PDFExportPath", RefersTo:="=""" & Trim(Me.txtPDFPath.Text) & """"
    
    ' 4. Luu c?ng file l?i d? c?p nh?t toàn b? cài d?t
    ThisWorkbook.Save
    
    MsgBox "Da cap nhat thong tin thanh cong!", vbInformation, "Thong Bao"
    
    ' 5. Ðóng Form sau khi luu thành công
    Unload Me
End Sub

' NÚT H?Y
Private Sub btnHuy_Click()
    Unload Me
End Sub

' HÀM LUU & Ð?C M?T KH?U AN TOÀN
Public Function GetSettingPass(ByVal KeyName As String, ByVal DefaultVal As String) As String
    On Error Resume Next
    Dim valStr As String
    valStr = ThisWorkbook.Names(KeyName).RefersTo
    If valStr <> "" Then
        valStr = Replace(valStr, "=", "")
        valStr = Replace(valStr, """", "")
        GetSettingPass = valStr
    Else
        GetSettingPass = DefaultVal
    End If
    If GetSettingPass = "" Then GetSettingPass = DefaultVal
    On Error GoTo 0
End Function

Public Sub SaveSettingPass(ByVal KeyName As String, ByVal valStr As String)
    On Error Resume Next
    ThisWorkbook.Names.Add name:=KeyName, RefersTo:="=""" & valStr & """", Visible:=False
    On Error GoTo 0
End Sub
