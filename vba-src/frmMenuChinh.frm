Attribute VB_Name = "frmMenuChinh"
Attribute VB_Base = "0{4207BD4E-35D7-40B2-AF0E-C7460C7B18D2}{4DA79260-5561-493E-A72A-129EF05F629B}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
' =========================================================================
' CODE FORM MENU CHÍNH (frmMenuChinh) - PHÂN QUY?N TRÊN FORM & ÐANG XU?T
' =========================================================================

Public IsAdmin As Boolean ' Bi?n nh?n quy?n t? Form Ðang Nh?p

' =========================================================================
' PHÂN QUY?N TRÊN MENU CHÍNH: LÀM M? NÚT (ENABLED = FALSE) CHO NHÂN VIÊN
' =========================================================================
Private Sub UserForm_Activate()
    ' Luôn hi?n d?y d? t?t c? các nút trên màn hình
    Me.btnGiaoHang.Visible = True
    Me.btnTimKiem.Visible = True
    Me.btnNhanCong.Visible = True
    Me.btnKhac.Visible = True
    
    ' S? d?ng bi?n toàn c?c IsAdminGlobal d? ki?m tra quy?n
    If IsAdminGlobal Then
        ' Quy?n Qu?n tr? viên: B?t sáng full nút
        Me.btnNhanCong.Enabled = True
        Me.btnKhac.Enabled = True
        Me.Caption = "HE THONG QUAN LY - QUYEN QUAN TRI VIEN"
    Else
        ' Quy?n Nhân viên: Làm m? và khóa không cho b?m vào
        Me.btnNhanCong.Enabled = False
        Me.btnKhac.Enabled = False
        Me.Caption = "HE THONG QUAN LY - QUYEN NHAN VIEN"
    End If
End Sub
' 1. NÚT GIAO HÀNG
' =========================================================================
' NÚT GIAO HÀNG TRÊN MENU CHÍNH (frmMenuChinh)
' =========================================================================
Private Sub btnGiaoHang_Click()
    On Error Resume Next
    
    ' Th? m? Form theo tên frmGiaoHang
    frmGiaoHang.Show
    
    ' N?u không tìm th?y frmGiaoHang thì m? UserForm1
    If Err.Number <> 0 Then
        Err.Clear
        UserForm1.Show
    End If
    
    On Error GoTo 0
End Sub
' -------------------------------------------------------------------------
' 2. NÚT TÌM KI?M: M? MÀN HÌNH L?A CH?N TRA C?U (LUA CHON TRA CUU)
' -------------------------------------------------------------------------
Private Sub btnTimKiem_Click()
    On Error Resume Next
    
    ' B?t Form l?a ch?n tra c?u
    frmMenuSearch.Show
    
    ' D? phòng n?u Form c?a b?n d?t tên khác
    If Err.Number <> 0 Then
        Err.Clear
        Call HienThiBangTimKiem
    End If
    
    On Error GoTo 0
End Sub

' =========================================================================
' NÚT NHÂN CÔNG TRÊN MENU CHÍNH -> HI?N B?X CH?N LO?I NHÂN CÔNG TH?NG
' =========================================================================
Private Sub btnNhanCong_Click()
    On Error Resume Next
    frmChonNhanCong.Show
    On Error GoTo 0
End Sub

' NÚT KHÁC TRÊN MENU CHÍNH: M? FORM DANH M?C KHÁC
Private Sub btnKhac_Click()
    On Error Resume Next
    frmMenuKhac.Show
    On Error GoTo 0
End Sub

' 5. NÚT ÐANG XU?T: B?T L?I MÀN HÌNH ÐANG NH?P
Private Sub btnDangXuat_Click()
    ThisWorkbook.Save
    Unload Me
    frmDangNhap.Show ' M? l?i h?p tho?i Ðang nh?p
End Sub


' =========================================================================
' HÀM M? FORM DU?I QUY?N QU?N LÝ (G?I T? SHEET BÁO CÁO)
' =========================================================================
Public Sub MoQuyenQuanLy()
    IsAdmin = True
    Me.Caption = "HE THONG QUAN LY - QUYEN QUAN TRI VIEN"
    
    Me.btnNhanCong.Visible = True
    Me.btnKhac.Visible = True
    Me.btnNhanCong.Enabled = True
    Me.btnKhac.Enabled = True
    
    Me.Show
End Sub
' =========================================================================
' VÔ HI?U HÓA HO?C CH?N NÚT X (CLOSE) C?A C?A S?
' =========================================================================
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    ' N?u ngu?i dùng b?m d?u X (vbFormControlMenu), h? th?ng s? ch?n l?i không cho t?t
    If CloseMode = vbFormControlMenu Then
        Cancel = True ' H?y l?nh dóng c?a s?
    End If
End Sub
