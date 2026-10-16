Attribute VB_Name = "frmDangNhap"
Attribute VB_Base = "0{5465B2FB-803A-4DF3-BEE3-964003AD4A43}{5801AB7F-4024-4E0A-BD4D-06778FE25CB6}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
' =========================================================================
' CODE FORM ÐANG NH?P (frmDangNhap) - B?O M?T TUY?T Ð?I, CH?N D?U X VÀ NÚT THOÁT
' =========================================================================

Private Sub UserForm_Initialize()
    On Error Resume Next
    Me.cboVaiTro.Clear
    Me.cboVaiTro.AddItem "Qu" & ChrW(7843) & "n tr" & ChrW(7883) & " vi" & ChrW(234) & "n"    ' ListIndex = 0
    Me.cboVaiTro.AddItem "Nhân viên"                                                           ' ListIndex = 1
    
    Me.cboVaiTro.Style = fmStyleDropDownList
    Me.cboVaiTro.ListIndex = 0
    Me.txtMatKhau.Text = ""
    On Error GoTo 0
End Sub

Private Sub btnDangNhap_Click()
    Dim idxRole As Long
    Dim matKhau As String
    Dim passAdminReal As String, passStaffReal As String
    
    idxRole = Me.cboVaiTro.ListIndex
    matKhau = Trim(Me.txtMatKhau.Text)
    
    ' Ð?c m?t kh?u th?c t? t? h? th?ng
    passAdminReal = GetSettingPass("AdminPass", "admin123")
    passStaffReal = GetSettingPass("StaffPass", "123")
    
    ' 1. ÐANG NH?P QU?N TR? VIÊN
    If idxRole = 0 Then
        If matKhau = passAdminReal Then
            IsAdminGlobal = True ' Luu vào bi?n toàn c?c
            Unload Me
            frmMenuChinh.IsAdmin = True
            frmMenuChinh.Show
        Else
            MsgBox "Mat khau Quan tri vien khong dung!", vbCritical, "Loi"
            Me.txtMatKhau.Text = ""
            Me.txtMatKhau.SetFocus
        End If
        
    ' 2. ÐANG NH?P NHÂN VIÊN
    Else
        If matKhau = passStaffReal Then
            IsAdminGlobal = False
            Unload Me
            frmMenuChinh.IsAdmin = False
            frmMenuChinh.Show
        Else
            MsgBox "Mat khau Nhan vien khong dung!", vbCritical, "Loi"
            Me.txtMatKhau.Text = ""
            Me.txtMatKhau.SetFocus
        End If
    End If
End Sub

Private Function GetSettingPass(ByVal KeyName As String, ByVal DefaultVal As String) As String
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

Private Sub btnThoat_Click()
    ' Thoát hoàn toàn file Excel, không cho l?t vào trong
    Application.DisplayAlerts = False
    ThisWorkbook.Close SaveChanges:=False
End Sub

' --- T?T H?N FILE VÀ ?NG D?NG EXCEL KHI B?M NÚT X ---
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then
        Application.DisplayAlerts = False
        ThisWorkbook.Close SaveChanges:=False
        Application.Quit
    End If
End Sub
