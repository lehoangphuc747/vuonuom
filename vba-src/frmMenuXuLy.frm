Attribute VB_Name = "frmMenuXuLy"
Attribute VB_Base = "0{673B1900-DF9B-4171-9FF9-CE7FF448D186}{AE73D3AF-891E-474E-AEDA-06E79B8EC13D}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
' =========================================================================
' CODE Ð?Y Ð? VÀ HOÀN CH?NH FORM X? L? ÐÕN HÀNG (frmMenuXuLy)
' Ð? FIX L?I SO SÁNH L?CH TI?N DO GI?M GIÁ (KHÔNG T?M TH?Y ÐÕN HÀNG)
' =========================================================================
Public SelectedDate As String
Public SelectedCustomer As String
Public SelectedPhone As String
Public SelectedTotal As String
Public SelectedPaid As String
Public SelectedLeft As String
Public TargetRow As Long

' --- 1. S? KI?N KHI M? FORM ---
Private Sub UserForm_Activate()
    On Error Resume Next
    Dim txtCust As String, txtDate As String, txtPhone As String, txtTotal As String, txtPaid As String, txtLeft As String
    
    ' Fix l?i Font ti?ng Vi?t b?ng cách dùng ChrW
    txtCust = "Kh" & ChrW(225) & "ch h" & ChrW(224) & "ng: " & SelectedCustomer
    txtDate = "Ng" & ChrW(224) & "y giao: " & SelectedDate
    txtPhone = "S" & ChrW(7889) & " " & ChrW(273) & "i" & ChrW(7879) & "n tho" & ChrW(7841) & "i: " & SelectedPhone
    txtTotal = "T" & ChrW(7893) & "ng c" & ChrW(7897) & "ng " & ChrW(273) & ChrW(417) & "n: " & SelectedTotal
    txtPaid = ChrW(272) & ChrW(227) & " thanh to" & ChrW(225) & "n: " & SelectedPaid
    txtLeft = "C" & ChrW(242) & "n l" & ChrW(7841) & "i: " & SelectedLeft
    
    Me.lblThongTinDon.Caption = txtCust & vbCrLf & txtDate & vbCrLf & txtPhone & vbCrLf & txtTotal & vbCrLf & txtPaid & vbCrLf & txtLeft
    
    ' Ð? FIX: Ch? t? quét l?i d?ng n?u chýa nh?n ðý?c TargetRow t? UserForm1 truy?n sang
    If Me.TargetRow <= 0 Then
        Me.TargetRow = TimDongGocChinhXac(SelectedDate, SelectedCustomer, SelectedPhone, SelectedTotal)
    End If
    On Error GoTo 0
End Sub

' --- 2. NÚT S?A HÓA ÐÕN ---
Private Sub btnSua_Click()
    Dim mkInput As String, realPassConfirm As String
    realPassConfirm = GetSettingPass("ConfirmPass", "123456")
    mkInput = InputBox("Vui long nhap mat khau xac nhan de sua hoa don:", "Xac Thuc Quyen")
    If mkInput = "" Then Exit Sub
    If mkInput <> realPassConfirm Then MsgBox "Mat khau khong dung!", vbCritical: Exit Sub

    Dim realRow As Long
    realRow = TimDongGocChinhXac(SelectedDate, SelectedCustomer, SelectedPhone, SelectedTotal)
    If realRow = 0 Then realRow = Me.TargetRow
    
    If realRow <= 0 Then MsgBox "Khong tim thay vi tri don hang!", vbExclamation: Exit Sub

    frmSuahoadon.TargetRow = realRow
    ThisWorkbook.Save
    Unload Me
    frmSuahoadon.Show
End Sub

' --- 3. NÚT H?Y HÓA ÐÕN ---
Private Sub btnHuy_Click()
    Dim mkInput As String, realPassConfirm As String
    realPassConfirm = GetSettingPass("ConfirmPass", "123456")
    mkInput = InputBox("Vui long nhap mat khau xac nhan de HUY hoa don nay:", "Canh Bao Bao Mat")
    If mkInput <> realPassConfirm Then Exit Sub

    Dim wsData As Worksheet
    Dim lastRow As Long, startRow As Long, endRow As Long
    
    If MsgBox("Ban co thuc su muon HUY don hang nay khong?", vbYesNo + vbCritical) = vbNo Then Exit Sub
    
    Set wsData = GetSheetChiTiet()
    startRow = TimDongGocChinhXac(SelectedDate, SelectedCustomer, SelectedPhone, SelectedTotal)
    If startRow = 0 Then startRow = Me.TargetRow
    
    lastRow = wsData.Cells(wsData.Rows.Count, "E").End(xlUp).Row
    endRow = startRow
    
    Dim nextR As Long: nextR = startRow + 1
    Do While nextR <= lastRow
        If Trim(wsData.Cells(nextR, 1).Value) <> "" Or Trim(wsData.Cells(nextR, 2).Value) <> "" Then Exit Do
        If Trim(wsData.Cells(nextR, 5).Value) = "" Then Exit Do
        nextR = nextR + 1
    Loop
    endRow = nextR - 1
    
    wsData.Rows(startRow & ":" & endRow).Delete Shift:=xlUp
    ThisWorkbook.Save
    MsgBox "Da huy thanh cong!", vbInformation
    Unload Me
End Sub

' --- 4. NÚT IN HÓA ÐÕN (PDF) ---
Private Sub btnIn_Click()
    On Error Resume Next
    Dim wsData As Worksheet, wsPGH As Worksheet
    Dim lastRow As Long, r As Long, startR As Long, i As Long
    Dim custName As String, custPhone As String, custAddress As String, strDate As String
    Dim tongGoc As Double, tienGiam As Double, tongSauGiam As Double, daThanhToan As Double
    Dim pdfFolder As String, pdfFile As String
    
    Set wsData = GetSheetChiTiet()
    Set wsPGH = ThisWorkbook.Sheets("Phieu Giao Hang")
    
    Dim realRow As Long
    realRow = TimDongGocChinhXac(SelectedDate, SelectedCustomer, SelectedPhone, SelectedTotal)
    If realRow = 0 Then realRow = Me.TargetRow
    
    lastRow = wsData.Cells(wsData.Rows.Count, "E").End(xlUp).Row
    strDate = Trim(wsData.Cells(realRow, 1).Text)
    custName = Trim(wsData.Cells(realRow, 2).Value)
    custPhone = Trim(wsData.Cells(realRow, 3).Value)
    custAddress = Trim(wsData.Cells(realRow, 4).Value)
    
    tongGoc = CDbl(wsData.Cells(realRow, 10).Value)
    tienGiam = CDbl(wsData.Cells(realRow, 14).Value)
    tongSauGiam = tongGoc - tienGiam
    daThanhToan = CDbl(wsData.Cells(realRow, 11).Value) + CDbl(wsData.Cells(realRow, 12).Value) + CDbl(wsData.Cells(realRow, 13).Value)
            
    ' Reset vùng in an toàn
    wsPGH.Range("E6, C7:C9, B13:G17, H19").Value = ""
    
    wsPGH.Range("E6").NumberFormat = "@"
    wsPGH.Range("E6").Value = "Ngày giao: " & strDate
    wsPGH.Range("C7").Value = custName
    wsPGH.Range("C8").Value = custPhone
    wsPGH.Range("C9").Value = custAddress
    
    startR = 13: i = 1: r = realRow
    Do While r <= lastRow
        If r > realRow And (Trim(wsData.Cells(r, 1).Value) <> "" Or Trim(wsData.Cells(r, 2).Value) <> "") Then Exit Do
        If Trim(wsData.Cells(r, 5).Value) <> "" Then
            wsPGH.Cells(startR, 2).Value = i
            wsPGH.Cells(startR, 3).Value = Trim(wsData.Cells(r, 5).Value)
            wsPGH.Cells(startR, 4).Value = CDbl(wsData.Cells(r, 6).Value)
            wsPGH.Cells(startR, 5).Value = Trim(wsData.Cells(r, 7).Value)
            wsPGH.Cells(startR, 7).Value = CDbl(wsData.Cells(r, 8).Value)
            wsPGH.Cells(startR, 8).Value = CDbl(wsData.Cells(r, 9).Value)
            i = i + 1: startR = startR + 1
            If startR > 17 Then Exit Do
        End If
        r = r + 1
    Loop
    
    wsPGH.Range("H18").Value = tongSauGiam
    wsPGH.Range("H19").Value = daThanhToan
    
    ' --- ÐO?N CODE Ð?C ÐÝ?NG D?N PDF C?U H?NH ---
    pdfFolder = Replace(Replace(ThisWorkbook.Names("PDFExportPath").RefersTo, "=", ""), """", "")
    Dim fso As Object: Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(pdfFolder) Then pdfFolder = ThisWorkbook.Path
    If Right(pdfFolder, 1) <> "\" Then pdfFolder = pdfFolder & "\"
    
    pdfFile = pdfFolder & "PhieuGiaoHang_" & Format(Now, "ddmmyy_hhmmss") & ".pdf"
    
    wsPGH.ExportAsFixedFormat Type:=xlTypePDF, fileName:=pdfFile, Quality:=xlQualityStandard, OpenAfterPublish:=True
                        
    ' Reset vùng in
    wsPGH.Range("E6, C7:C9, B13:G17, H19").Value = ""
    wsPGH.Range("H18").Formula = "=SUM(H13:H17)"
    
    Unload Me
    On Error GoTo 0
End Sub

' --- 5. NÚT TR? N? / T?T TOÁN ---
Private Sub btnTraNo_Click()
    On Error Resume Next
    Dim wsData As Worksheet, realRow As Long, remainingDebt As Double
    Set wsData = GetSheetChiTiet()
    
    realRow = TimDongGocChinhXac(SelectedDate, SelectedCustomer, SelectedPhone, SelectedTotal)
    If realRow = 0 Then realRow = Me.TargetRow
    
    remainingDebt = CDbl(wsData.Cells(realRow, 15).Value)
    If remainingDebt <= 0 Then MsgBox "Da thanh toan xong!", vbInformation: Exit Sub
    
    If MsgBox("Tat toan: " & Format(remainingDebt, "#,##0") & " ?", vbYesNo) = vbNo Then Exit Sub
    
    ' C?p nh?t c?t K, L, M và Ngày thanh toán týõng ?ng Q, R, S
    If val(wsData.Cells(realRow, 11).Value) = 0 Then
        wsData.Cells(realRow, 11).Value = remainingDebt: wsData.Cells(realRow, 17).NumberFormat = "@": wsData.Cells(realRow, 17).Value = "'" & Format(Date, "dd/mm/yyyy")
    ElseIf val(wsData.Cells(realRow, 12).Value) = 0 Then
        wsData.Cells(realRow, 12).Value = remainingDebt: wsData.Cells(realRow, 18).NumberFormat = "@": wsData.Cells(realRow, 18).Value = "'" & Format(Date, "dd/mm/yyyy")
    Else
        wsData.Cells(realRow, 13).Value = remainingDebt: wsData.Cells(realRow, 19).NumberFormat = "@": wsData.Cells(realRow, 19).Value = "'" & Format(Date, "dd/mm/yyyy")
    End If
    
    wsData.Cells(realRow, 15).Value = 0
    ThisWorkbook.Save
    MsgBox "Tat toan thanh cong!", vbInformation
    Unload Me
    Call UserForm1.ThucHienTraCuu(False)
End Sub

' --- CÁC HÀM H? TR? ---
Public Function GetSettingPass(ByVal KeyName As String, ByVal DefaultVal As String) As String
    On Error Resume Next
    GetSettingPass = Replace(Replace(ThisWorkbook.Names(KeyName).RefersTo, "=", ""), """", "")
    If GetSettingPass = "" Then GetSettingPass = DefaultVal
End Function

' =================================================================================
' Ð? S?A: TÍNH ÐÚNG T?NG TI?N (TR? GI?M GIÁ) Ð? SO SÁNH KH?P 100% V?I B?NG TRA C?U
' =================================================================================
Private Function TimDongGocChinhXac(ByVal pDate As String, ByVal pCust As String, ByVal pPhone As String, ByVal pTotal As String) As Long
    Dim wsData As Worksheet, lastR As Long, r As Long
    Dim cellDate As String, cellCust As String, cellTotal As String
    Dim valGoc As Double, valGiam As Double
    
    Set wsData = GetSheetChiTiet()
    lastR = wsData.Cells(wsData.Rows.Count, "E").End(xlUp).Row
    
    ' V?ng l?p ch?y ngý?c t? dý?i lên trên
    For r = lastR To 3 Step -1
        cellDate = Trim(wsData.Cells(r, 1).Text)
        If cellDate = "" Then cellDate = Trim(CStr(wsData.Cells(r, 1).Value))
        cellCust = Trim(wsData.Cells(r, 2).Value)
        
        ' L?y C?t J (T?ng g?c) tr? ði C?t N (Gi?m giá) ð? so kh?p v?i pTotal trên b?ng
        valGoc = val(wsData.Cells(r, 10).Value)
        valGiam = val(wsData.Cells(r, 14).Value)
        cellTotal = CStr(valGoc - valGiam)
        
        ' Ki?m tra ð? kh?p c?a Ngày, Khách hàng và Giá ti?n
        If cellDate = pDate And cellCust = pCust Then
            ' N?u có truy?n t?ng ti?n th? ki?m tra thêm t?ng ti?n ð? phân bi?t tuy?t ð?i
            If pTotal <> "" And IsNumeric(Replace(pTotal, ",", "")) Then
                If val(Replace(pTotal, ",", "")) = val(cellTotal) Then
                    TimDongGocChinhXac = r
                    Exit Function
                End If
            Else
                TimDongGocChinhXac = r
                Exit Function
            End If
        End If
    Next r
    
    TimDongGocChinhXac = 0
End Function

Private Function GetSheetChiTiet() As Worksheet
    Set GetSheetChiTiet = ThisWorkbook.Sheets("Chi tiet dat hang")
    If GetSheetChiTiet Is Nothing Then Set GetSheetChiTiet = ThisWorkbook.Sheets("Chi ti?t d?t hàng")
End Function

Private Function CleanPhone(ByVal valInput As Variant) As String
    Dim i As Long, ch As String
    For i = 1 To Len(valInput)
        ch = Mid(valInput, i, 1)
        If ch >= "0" And ch <= "9" Then CleanPhone = CleanPhone & ch
    Next i
End Function

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    On Error Resume Next
    Call UserForm1.ThucHienTraCuu(False)
End Sub
