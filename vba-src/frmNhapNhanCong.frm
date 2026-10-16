Attribute VB_Name = "frmNhapNhanCong"
Attribute VB_Base = "0{E1559A9D-3A9A-4803-A14D-AEB69D461115}{3DE69478-8F96-4D96-844D-20458651086C}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
' =========================================================================
' CODE CHU?N FORM NH?P NHÂN CÔNG (frmNhapNhanCong) - FIX TRI?T Ð? L?I Ð?O NGÀY THÁNG
' =========================================================================

Public EditRowIndex As Long
Public TargetSheet As String

Private Sub UserForm_Initialize()
    On Error Resume Next
    Me.cboDVT.Clear
    Me.cboDVT.AddItem "V" & ChrW(7881)  ' V?
    Me.cboDVT.AddItem "Thi" & ChrW(234) & "n" ' Thiên
    Me.cboDVT.ListIndex = 0
    On Error GoTo 0
    
    On Error Resume Next
    Me.cboTrangThai.Clear
    Me.cboTrangThai.AddItem "Ch" & ChrW(432) & "a thanh to" & ChrW(225) & "n"
    Me.cboTrangThai.AddItem "Ð" & ChrW(227) & " thanh to" & ChrW(225) & "n"
    Me.cboTrangThai.ListIndex = 0
    On Error GoTo 0
    
    If EditRowIndex = 0 Then
        Me.txtNgay.Text = Format(Date, "dd/mm/yyyy")
        Me.txtSoLuong.Text = ""
        Me.txtDonGia.Text = ""
        Me.txtThuongThem.Text = "0"
        Me.txtGhiChu.Text = ""
    End If
    
    Call CapNhatLabelDonGia
End Sub

Private Sub cboDVT_Change()
    Call CapNhatLabelDonGia
End Sub

Private Sub CapNhatLabelDonGia()
    On Error Resume Next
    Dim unitText As String
    unitText = UCase(Trim(Me.cboDVT.Text))
    
    If InStr(unitText, "THIÊN") > 0 Or InStr(unitText, "THIEN") > 0 Then
        Me.lblDonGia.Caption = "(VN" & ChrW(272) & "/Thi" & ChrW(234) & "n)"
    Else
        Me.lblDonGia.Caption = "(VN" & ChrW(272) & "/V" & ChrW(7881) & ")"
    End If
    On Error GoTo 0
End Sub

Private Sub txtNgay_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    On Error Resume Next
    Set frmCalendar.TargetTextBox = Me.txtNgay
    frmCalendar.Show
    On Error GoTo 0
End Sub

' -------------------------------------------------------------------------
' T? Ð?NG ÐI?N D?U PH?Y NGAN CÁCH CHO Ô ÐON GIÁ VÀ THU?NG THÊM
' -------------------------------------------------------------------------
Private Sub txtDonGia_Change()
    Static isFormattingDG As Boolean
    If isFormattingDG Then Exit Sub
    On Error Resume Next
    isFormattingDG = True
    Dim rawVal As Double
    rawVal = val(Replace(Replace(Me.txtDonGia.Text, ".", ""), ",", ""))
    If rawVal > 0 Then
        Me.txtDonGia.Text = Format(rawVal, "#,##0")
    ElseIf Trim(Me.txtDonGia.Text) = "" Then
        Me.txtDonGia.Text = ""
    End If
    isFormattingDG = False
    On Error GoTo 0
End Sub

Private Sub txtThuongThem_Change()
    Static isFormattingTT As Boolean
    If isFormattingTT Then Exit Sub
    On Error Resume Next
    isFormattingTT = True
    Dim rawVal As Double
    rawVal = val(Replace(Replace(Me.txtThuongThem.Text, ".", ""), ",", ""))
    If rawVal > 0 Then
        Me.txtThuongThem.Text = Format(rawVal, "#,##0")
    ElseIf Trim(Me.txtThuongThem.Text) = "" Then
        Me.txtThuongThem.Text = "0"
    End If
    isFormattingTT = False
    On Error GoTo 0
End Sub

Private Sub btnHuy_Click()
    Unload Me
End Sub

' N?P D? LI?U CU LÊN FORM KHI B?M S?A
Public Sub LoadDataToEdit()
    Dim wsNC As Worksheet
    Dim r As Long
    Dim dEdit As Date
    
    If EditRowIndex < 2 Then Exit Sub
    
    Set wsNC = ThisWorkbook.Sheets(TargetSheet)
    If wsNC Is Nothing Then Set wsNC = ThisWorkbook.Sheets("Nhân công")
    If wsNC Is Nothing Then Set wsNC = ThisWorkbook.Sheets("Nhan cong")
    
    If wsNC Is Nothing Then Exit Sub
    r = EditRowIndex
    
    On Error Resume Next
    ' N?p Ngày ch?ng d?o tháng/ngày
    dEdit = ParseVNDate(wsNC.Cells(r, 1).Value)
    Me.txtNgay.Text = Format(dEdit, "dd/mm/yyyy")
    
    Me.txtSoLuong.Text = Format(val(wsNC.Cells(r, 2).Value), "#,##0")
    Me.cboDVT.Text = "V" & ChrW(7881)
    Me.txtDonGia.Text = Format(val(wsNC.Cells(r, 3).Value), "#,##0")
    Me.txtThuongThem.Text = "0"
    Me.cboTrangThai.Text = wsNC.Cells(r, 6).Value
    Me.txtGhiChu.Text = wsNC.Cells(r, 7).Value
    
    Call CapNhatLabelDonGia
    On Error GoTo 0
End Sub

' NÚT LUU D? LI?U
Private Sub btnLuu_Click()
    Dim wsNC As Worksheet
    Dim r As Long
    Dim valInputSoLuong As Double, donGia As Double, thuongThem As Double
    Dim soLuongVi As Double, soLuongThien As Double
    Dim thanhTienFinal As Double
    Dim unitText As String
    Dim dSave As Date
    
    Set wsNC = ThisWorkbook.Sheets(TargetSheet)
    If wsNC Is Nothing Then Set wsNC = ThisWorkbook.Sheets("Nhân công")
    If wsNC Is Nothing Then Set wsNC = ThisWorkbook.Sheets("Nhan cong")
    
    If wsNC Is Nothing Then
        MsgBox "Khong tim thay Sheet Nhan cong!", vbCritical, "Loi"
        Exit Sub
    End If
    
    valInputSoLuong = val(Replace(Replace(Me.txtSoLuong.Text, ".", ""), ",", ""))
    donGia = val(Replace(Replace(Me.txtDonGia.Text, ".", ""), ",", ""))
    thuongThem = val(Replace(Replace(Me.txtThuongThem.Text, ".", ""), ",", ""))
    
    If valInputSoLuong <= 0 Or donGia <= 0 Then
        MsgBox "Vui long nhap So luong va Don gia hop le!", vbExclamation, "Thong Bao"
        Exit Sub
    End If
    
    thanhTienFinal = (valInputSoLuong * donGia) + thuongThem
    
    unitText = UCase(Trim(Me.cboDVT.Text))
    If InStr(unitText, "THIÊN") > 0 Or InStr(unitText, "THIEN") > 0 Then
        soLuongThien = valInputSoLuong
        soLuongVi = valInputSoLuong * 5
    Else
        soLuongVi = valInputSoLuong
        soLuongThien = valInputSoLuong / 5
    End If
    
    If EditRowIndex >= 2 Then
        r = EditRowIndex
    Else
        r = wsNC.Cells(wsNC.Rows.Count, "A").End(xlUp).Row + 1
    End If
    
    ' ÉP CHU?N KI?U NGÀY D?NG VAN B?N TRÁNH Ð?O NGÀY/THÁNG
    dSave = ParseVNDate(Me.txtNgay.Text)
    wsNC.Cells(r, 1).NumberFormat = "@"
    wsNC.Cells(r, 1).Value = "'" & Format(dSave, "dd/mm/yyyy")
    
    wsNC.Cells(r, 2).Value = soLuongVi
    wsNC.Cells(r, 3).Value = donGia
    wsNC.Cells(r, 4).Value = thanhTienFinal
    wsNC.Cells(r, 5).Value = soLuongThien
    wsNC.Cells(r, 6).Value = Me.cboTrangThai.Text
    wsNC.Cells(r, 7).Value = Me.txtGhiChu.Text
    
    On Error Resume Next
    If frmNhanCong.Visible Then Call frmNhanCong.LoadDataNhanCong(False)
    On Error GoTo 0
    ThisWorkbook.Save
    Unload Me
End Sub

Private Function ParseVNDate(ByVal varInput As Variant) As Date
    Dim txtDate As String
    Dim s() As String
    Dim d As Integer, M As Integer, Y As Integer
    
    On Error Resume Next
    txtDate = Trim(CStr(varInput))
    txtDate = Replace(txtDate, " | ", "")
    txtDate = Replace(txtDate, " ", "")
    
    If InStr(txtDate, "/") > 0 Then
        s = Split(txtDate, "/")
        If UBound(s) = 2 Then
            d = val(s(0))  ' Ngày luôn là ph?n t? d?u tiên
            M = val(s(1))  ' Tháng luôn là ph?n t? th? hai
            Y = val(s(2))  ' Nam luôn là ph?n t? th? ba
            If d > 0 And M > 0 And Y > 0 Then
                ParseVNDate = DateSerial(Y, M, d)
                Exit Function
            End If
        End If
    ElseIf InStr(txtDate, "-") > 0 Then
        s = Split(txtDate, "-")
        If UBound(s) = 2 Then
            d = val(s(0))
            M = val(s(1))
            Y = val(s(2))
            If d > 0 And M > 0 And Y > 0 Then
                ParseVNDate = DateSerial(Y, M, d)
                Exit Function
            End If
        End If
    End If
    
    If IsNumeric(varInput) And val(varInput) > 30000 Then
        Dim tempD As Date
        tempD = CDate(varInput)
        ParseVNDate = DateSerial(Year(tempD), Month(tempD), Day(tempD))
        Exit Function
    End If
    
    ParseVNDate = DateValue(txtDate)
    If Err.Number <> 0 Then ParseVNDate = Date
    On Error GoTo 0
End Function
