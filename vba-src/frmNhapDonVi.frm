Attribute VB_Name = "frmNhapDonVi"
Attribute VB_Base = "0{9A14B963-6D69-45D8-ADB6-56202BB1E304}{A99D6F99-6B0A-4590-B8F0-402C46FDA1BC}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
' =========================================================================
' CODE CHU?N FORM NH?P LI?U CÔNG DÂN V? (frmNhapDonVi) - ÉP CHÍNH XÁC SHEET DON VI
' =========================================================================

Public EditRowIndex As Long

Private Sub Label1_Click()

End Sub

Private Sub UserForm_Initialize()
    Me.txtNgay.Text = Format(Date, "dd/mm/yyyy")
    
    With Me.cboTrangThai
        .Clear
        .AddItem "Ch" & ChrW(432) & "a thanh to" & ChrW(225) & "n"
        .AddItem ChrW(272) & ChrW(227) & " thanh to" & ChrW(225) & "n"
        .ListIndex = 0
    End With
End Sub

Private Sub txtNgay_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    On Error Resume Next
    Set frmCalendar.TargetTextBox = Me.txtNgay
    frmCalendar.Show
    On Error GoTo 0
End Sub

' T? Ð?NG ÐI?N D?U PH?Y NGAN CÁCH KHI NH?P S? TI?N
Private Sub txtTongTien_Change()
    Static isFormatting As Boolean
    If isFormatting Then Exit Sub
    
    On Error Resume Next
    isFormatting = True
    Dim rawVal As Double
    rawVal = val(Replace(Replace(Me.txtTongTien.Text, ".", ""), ",", ""))
    
    If rawVal > 0 Then
        Me.txtTongTien.Text = Format(rawVal, "#,##0")
    ElseIf Trim(Me.txtTongTien.Text) = "" Then
        Me.txtTongTien.Text = ""
    End If
    
    isFormatting = False
    On Error GoTo 0
End Sub

' HÀM Ð?C D? LI?U Ð? S?A
Public Sub LoadDataToEdit()
    Dim wsDV As Worksheet
    
    Set wsDV = GetExactDonViSheet()
    
    If Not wsDV Is Nothing And EditRowIndex >= 2 Then
        If IsDate(wsDV.Cells(EditRowIndex, 1).Value) Then
            Me.txtNgay.Text = Format(wsDV.Cells(EditRowIndex, 1).Value, "dd/mm/yyyy")
        Else
            Me.txtNgay.Text = wsDV.Cells(EditRowIndex, 1).Text
        End If
        
        Me.txtHangMuc.Text = wsDV.Cells(EditRowIndex, 2).Value
        Me.txtTongTien.Text = Format(val(wsDV.Cells(EditRowIndex, 3).Value), "#,##0")
        
        Dim ttStr As String
        ttStr = wsDV.Cells(EditRowIndex, 4).Value
        If InStr(UCase(ttStr), "ÐÃ THANH TOÁN") > 0 Or InStr(UCase(ttStr), "DA THANH TOAN") > 0 Then
            Me.cboTrangThai.ListIndex = 1
        Else
            Me.cboTrangThai.ListIndex = 0
        End If
        
        On Error Resume Next
        Me.txtGhiChu.Text = wsDV.Cells(EditRowIndex, 5).Value
        On Error GoTo 0
    End If
End Sub

' NÚT LUU D? LI?U
Private Sub btnLuu_Click()
    Dim wsDV As Worksheet
    Dim TargetRow As Long
    Dim tongTienVal As Double
    Dim dtNgay As Date
    Dim ghiChuVal As String
    
    ' 1. KI?M TRA Ð?U VÀO
    If Trim(Me.txtHangMuc.Text) = "" Then
        MsgBox "Vui long nhap hang muc chinh!", vbExclamation, "Canh Bao"
        Me.txtHangMuc.SetFocus
        Exit Sub
    End If
    
    If Trim(Me.txtTongTien.Text) = "" Or val(Replace(Replace(Me.txtTongTien.Text, ".", ""), ",", "")) <= 0 Then
        MsgBox "Vui long nhap tong so tien hop le!", vbExclamation, "Canh Bao"
        Me.txtTongTien.SetFocus
        Exit Sub
    End If
    
    ' 2. B?T CHÍNH XÁC SHEET ÐON V? (KHÔNG NH?M V?I S?A HÓA ÐON)
    Set wsDV = GetExactDonViSheet()
    
    If wsDV Is Nothing Then
        MsgBox "Khong tim thay Sheet 'Don vi' tren file Excel!", vbCritical, "Loi"
        Exit Sub
    End If
    
    ' 3. TÌM DÒNG TR?NG TRÊN SHEET ÐON V?
    If EditRowIndex >= 2 Then
        TargetRow = EditRowIndex
    Else
        TargetRow = wsDV.Cells(wsDV.Rows.Count, "A").End(xlUp).Row + 1
        If TargetRow < 2 Then TargetRow = 2
    End If
    
    ' 4. X? LÝ D? LI?U
    tongTienVal = val(Replace(Replace(Me.txtTongTien.Text, ".", ""), ",", ""))
    
    On Error Resume Next
    Dim s() As String
    s = Split(Trim(Me.txtNgay.Text), "/")
    If UBound(s) = 2 Then
        dtNgay = DateSerial(val(s(2)), val(s(1)), val(s(0)))
    Else
        dtNgay = Date
    End If
    On Error GoTo 0
    
    On Error Resume Next
    ghiChuVal = Trim(Me.txtGhiChu.Text)
    On Error GoTo 0
    
    ' 5. GHI D? LI?U CHÍNH XÁC XU?NG SHEET ÐON V?
    wsDV.Cells(TargetRow, 1).Value = dtNgay
    wsDV.Cells(TargetRow, 1).NumberFormat = "dd/mm/yyyy"
    wsDV.Cells(TargetRow, 2).Value = Trim(Me.txtHangMuc.Text)
    wsDV.Cells(TargetRow, 3).Value = tongTienVal
    wsDV.Cells(TargetRow, 3).NumberFormat = "#,##0"
    wsDV.Cells(TargetRow, 4).Value = Me.cboTrangThai.Text
    wsDV.Cells(TargetRow, 5).Value = ghiChuVal
    
    ' 6. THÔNG BÁO VÀ T?I L?I B?NG
    ThisWorkbook.Save
    MsgBox "Da LUU thanh cong vao Sheet '" & wsDV.name & "'!", vbInformation, "Thong Bao"
    
    On Error Resume Next
    Call frmDonVi.LoadDataDonVi(False)
    On Error GoTo 0
    
    Unload Me
End Sub

Private Sub btnHuy_Click()
    Unload Me
End Sub

' HÀM B?T CHÍNH XÁC SHEET CÓ TÊN CH?A T? "V?" HO?C "VI" MÀ KHÔNG PH?I "HÓA ÐON"
Private Function GetExactDonViSheet() As Worksheet
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Sheets
        If InStr(UCase(ws.name), "VI") > 0 Or InStr(UCase(ws.name), "V?") > 0 Then
            Set GetExactDonViSheet = ws
            Exit Function
        End If
    Next ws
    
    On Error Resume Next
    Set GetExactDonViSheet = ThisWorkbook.Sheets("Don vi")
    On Error GoTo 0
End Function
