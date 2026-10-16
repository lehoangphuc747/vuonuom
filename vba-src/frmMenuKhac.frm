Attribute VB_Name = "frmMenuKhac"
Attribute VB_Base = "0{BBA62A74-C64E-43B2-83DF-3377C2A0D70F}{89BF41AB-3CAE-43BB-84A6-AD0437A44749}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
' =========================================================================
' CODE FORM DANH M?C KHÁC (frmMenuKhac) - ÐÃ B? SUNG KI?M TRA AN TOÀN
' =========================================================================

Private Sub btnKhoanChi_Click()

End Sub

Private Sub UserForm_Initialize()
    On Error Resume Next
    Me.btnThongKe.Caption = "Th" & ChrW(7889) & "ng k" & ChrW(234) & " b" & ChrW(225) & "o c" & ChrW(225) & "o"
    Me.btnCaiDat.Caption = "C" & ChrW(224) & "i " & ChrW(273) & ChrW(7863) & "t"
    Me.btnThoat.Caption = "Tho" & ChrW(225) & "t"
    On Error GoTo 0
End Sub

Private Sub btnThongKe_Click()
    frmThongKeBaoCao.Show
End Sub

' NÚT V?T TU -> B?T FORM V?T TU (frmVatTu)
Private Sub btnVatTu_Click()
    On Error Resume Next
    frmVatTu.Show
    On Error GoTo 0
End Sub

' NÚT QU?N LÝ ÐANG NH?P
Private Sub btnQuanLyDangNhap_Click()
    On Error GoTo ErrHandler
    frmQuanLyDangNhap.Show
    Exit Sub
ErrHandler:
    MsgBox "Chua tao Form 'frmQuanLyDangNhap' hoac ten Form khong dung!" & vbCrLf & _
           "Vui long kiem tra lai trong danh sach UserForm.", vbCritical, "Thong Bao Loi"
End Sub

' 4. NÚT CÀI Ð?T: T?T FORM VÀ CHUY?N TH?NG V? SHEET BÁO CÁO
Private Sub btnCaiDat_Click()
    On Error Resume Next
    ' T?t c?p nh?t màn hình d? ?n/hi?n Excel không b? ch?p
    Application.ScreenUpdating = False
    
    Application.Visible = True
    Unload Me
    Unload frmMenuChinh
    
    ThisWorkbook.Sheets("Báo cáo").Activate
    If Err.Number <> 0 Then ThisWorkbook.Sheets("Bao cao").Activate
    
    ' B?t l?i c?p nh?t màn hình
    Application.ScreenUpdating = True
    On Error GoTo 0
End Sub

' 5. NÚT THOÁT: ÐÓNG FORM
Private Sub btnThoat_Click()
    Unload Me
End Sub

