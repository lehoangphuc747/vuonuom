Attribute VB_Name = "UserForm1"
Attribute VB_Base = "0{B142CDC6-0901-4012-A4D7-71C4BB90FDD6}{D1F8B45E-1132-49CF-84ED-86FA16203C82}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
' =========================================================================
' CODE HOÀN CH?NH FORM TRA C?U ÐÕN HÀNG (UserForm1)
' Ð? FIX: TR? TI?N GI?M GIÁ VÀO T?NG TI?N & L?I CLICK ÐÚP SAI ÐÕN
' =========================================================================

Public tongsoluongcaydadat As Double ' T?ng s? lu?ng cây d?t TOÀN SHEET
Public soluongcaydadat As Double      ' S? lu?ng cây d?t HI?N TH? THEO B?NG L?C

' -------------------------------------------------------------------------
' 1. KH?I T?O FORM (USERFORM_INITIALIZE)
' -------------------------------------------------------------------------
Private Sub UserForm_Initialize()
    Dim wsData As Worksheet
    Dim lastRow As Long, i As Long
    Dim dict As Object
    Dim nameKey As Variant
    
    Set wsData = GetSheetChiTietDatHang()
    
    ' Ð?t ngày m?c d?nh trên ô nh?p li?u
    Me.TextBox1.Text = "01/" & Format(Date, "mm/yyyy")
    Me.TextBox2.Text = Format(Date, "dd/mm/yyyy")
    
    ' N?p danh sách Khách hàng vào ComboBox1
    Me.ComboBox1.Clear
    Me.ComboBox1.AddItem "T" & ChrW(7845) & "t c" & ChrW(7843) & " kh" & ChrW(225) & "ch h" & ChrW(224) & "ng"
    
    If Not wsData Is Nothing Then
        lastRow = wsData.Cells(wsData.Rows.Count, "E").End(xlUp).Row
        Set dict = CreateObject("Scripting.Dictionary")
        If lastRow >= 3 Then
            For i = 3 To lastRow
                Dim custName As String
                custName = Trim(wsData.Cells(i, 2).Value)
                If custName <> "" And UCase(custName) <> "KHÁCH HÀNG" Then
                    dict(custName) = 1
                End If
            Next i
        End If
        
        For Each nameKey In dict.Keys
            Me.ComboBox1.AddItem nameKey
        Next nameKey
    End If
    
    Me.ComboBox1.ListIndex = 0
    
    ' Thi?t l?p d? r?ng và s? c?t t?i uu (Ðã n?i r?ng d? không b? c?t ch? và hi?n th? d? Ghi chú)
    With Me.lstResults
        .ColumnCount = 13
        .ColumnWidths = "85;115;100;120;95;80;70;90;105;100;100;95;150"
    End With
    
    Call SetupListBoxHeader
    Call TinhTongSoLuongCayToanTrang
    
    ' M?C Ð?NH L?N Ð?U VÀO FORM: HI?N TH? TOÀN B? T?T C? ÐON HÀNG
    Call ThucHienTraCuu(False)
    
    Me.Caption = "Tra Cuu Don Hang"
    On Error Resume Next
    Call HookMouseWheel(Me.Caption, Me.lstResults)
    On Error GoTo 0
End Sub

' -------------------------------------------------------------------------
' 2. NÚT B?M TÌM KI?M (CommandButton1)
' -------------------------------------------------------------------------
Public Sub CommandButton1_Click()
    Call ThucHienTraCuu(True)
End Sub

' -------------------------------------------------------------------------
' 3. TH? T?C TH?C HI?N TRA C?U VÀ QUÉT B?NG D? LI?U
' -------------------------------------------------------------------------
Public Sub ThucHienTraCuu(ByVal isFilter As Boolean)
    Dim wsData As Worksheet
    Dim lastRow As Long, r As Long, startR As Long, endR As Long
    Dim dateFrom As Date, dateTo As Date
    Dim selectCust As String, flagMatch As Boolean, countFind As Long, listIdx As Long
    Dim currentInvoiceDate As Date, currentInvoiceCust As String, currentInvoicePhone As String
    Dim currentInvoiceAddress As String, currentInvoiceTotal As String, currentInvoiceNote As String
    Dim strDateCell As String
    Dim donGiaVal As String, thanhTienVal As String
    Dim rowPaid As Double, rowLeft As Double
    Dim sumTongTien As Double, sumThanhToan As Double, sumConLai As Double
    Dim sumSoCayHienThi As Double
    
    sumTongTien = 0: sumThanhToan = 0: sumConLai = 0: sumSoCayHienThi = 0
    soluongcaydadat = 0
    
    Set wsData = GetSheetChiTietDatHang()
    If wsData Is Nothing Then Exit Sub
    
    lastRow = wsData.Cells(wsData.Rows.Count, "E").End(xlUp).Row
    If lastRow < 3 Then Exit Sub
    
    If isFilter Then
        On Error GoTo ErrDate
        dateFrom = ParseVNDate(Me.TextBox1.Text)
        dateTo = ParseVNDate(Me.TextBox2.Text)
        On Error GoTo 0
        selectCust = Me.ComboBox1.Text
    End If
    
    countFind = 0
    Dim totalRowsToCreate As Long
    totalRowsToCreate = 1
    
    For r = 3 To lastRow
        strDateCell = Trim(wsData.Cells(r, 1).Text)
        If strDateCell = "" Then strDateCell = Trim(CStr(wsData.Cells(r, 1).Value))
        
        If strDateCell <> "" Then
            currentInvoiceDate = ParseVNDate(strDateCell)
            currentInvoiceCust = Trim(wsData.Cells(r, 2).Value)
        End If
        
        flagMatch = False
        If isFilter Then
            If currentInvoiceDate >= dateFrom And currentInvoiceDate <= dateTo Then
                If selectCust = "T" & ChrW(7845) & "t c" & ChrW(7843) & " kh" & ChrW(225) & "ch h" & ChrW(224) & "ng" Or currentInvoiceCust = selectCust Then
                    flagMatch = True
                End If
            End If
        Else
            flagMatch = True
        End If
        
        If flagMatch Then
            If strDateCell <> "" And totalRowsToCreate > 1 Then
                totalRowsToCreate = totalRowsToCreate + 1
            End If
            totalRowsToCreate = totalRowsToCreate + 1
        End If
    Next r
    
    Dim resultsArr() As Variant
    ReDim resultsArr(0 To totalRowsToCreate - 1, 0 To 12)
    
    ' T?o tiêu d? b?ng ListBox (Ð? 13 c?t)
    resultsArr(0, 0) = "Ng" & ChrW(224) & "y giao"
    resultsArr(0, 1) = " |  Kh" & ChrW(225) & "ch h" & ChrW(224) & "ng"
    resultsArr(0, 2) = " |  S" & ChrW(7889) & " " & ChrW(273) & "i" & ChrW(7879) & "n tho" & ChrW(7841) & "i"
    resultsArr(0, 3) = " |  " & ChrW(272) & "i" & ChrW(7883) & "a ch" & ChrW(7881)
    resultsArr(0, 4) = " |  Lo" & ChrW(7841) & "i gi" & ChrW(7889) & "ng"
    resultsArr(0, 5) = " |  S" & ChrW(7889) & " l" & ChrW(432) & ChrW(7907) & "ng"
    resultsArr(0, 6) = " |  " & ChrW(272) & "VT"
    resultsArr(0, 7) = " |  " & ChrW(272) & ChrW(417) & "n gi" & ChrW(225)
    resultsArr(0, 8) = " |  Th" & ChrW(224) & "nh ti" & ChrW(7873) & "n"
    resultsArr(0, 9) = " |  T" & ChrW(7893) & "ng ti" & ChrW(7873) & "n"
    resultsArr(0, 10) = " |  " & ChrW(272) & "ã thanh to" & ChrW(225) & "n"
    resultsArr(0, 11) = " |  C" & ChrW(242) & "n l" & ChrW(7841) & "i"
    resultsArr(0, 12) = " |  Ghi ch" & ChrW(250)
    
    listIdx = 1
    Dim isFirstRowAdded As Boolean
    isFirstRowAdded = False
    
    r = lastRow
    Do While r >= 3
        If wsData.Cells(r, 5).Value <> "" Then
            endR = r
            startR = r
            Do While startR > 3 And Trim(wsData.Cells(startR, 1).Text) = "" And Trim(CStr(wsData.Cells(startR, 1).Value)) = "" And wsData.Cells(startR - 1, 5).Value <> ""
                startR = startR - 1
            Loop
            
            strDateCell = Trim(wsData.Cells(startR, 1).Text)
            If strDateCell = "" Then strDateCell = Trim(CStr(wsData.Cells(startR, 1).Value))
            If strDateCell = "" Then startR = startR - 1: strDateCell = Trim(wsData.Cells(startR, 1).Text)
            
            currentInvoiceDate = ParseVNDate(strDateCell)
            currentInvoiceCust = Trim(wsData.Cells(startR, 2).Value)
            currentInvoicePhone = Trim(wsData.Cells(startR, 3).Value)
            currentInvoiceAddress = Trim(wsData.Cells(startR, 4).Value)
            
            ' =================================================================
            ' Ð? S?A L?I T?I ÐÂY: TÍNH T?NG TI?N CÓ TR? ÐI GI?M GIÁ
            ' =================================================================
            Dim valTongGoc As Double, valGiamGia As Double
            valTongGoc = val(wsData.Cells(startR, 10).Value) ' C?t J: T?ng ti?n hàng g?c
            valGiamGia = val(wsData.Cells(startR, 14).Value) ' C?t N: Gi?m giá
            currentInvoiceTotal = CStr(valTongGoc - valGiamGia) ' T?NG TI?N = G?C - GI?M GIÁ
            
            currentInvoiceNote = Trim(wsData.Cells(startR, 16).Value)   ' C?t P: Ghi chú
            
            flagMatch = False
            If isFilter Then
                If currentInvoiceDate >= dateFrom And currentInvoiceDate <= dateTo Then
                    If selectCust = "T" & ChrW(7845) & "t c" & ChrW(7843) & " kh" & ChrW(225) & "ch h" & ChrW(224) & "ng" Or currentInvoiceCust = selectCust Then
                        flagMatch = True
                    End If
                End If
            Else
                flagMatch = True
            End If
            
            If flagMatch Then
                If isFirstRowAdded Then
                    Dim cIdx As Integer
                    For cIdx = 0 To 12
                        If cIdx = 0 Then resultsArr(listIdx, cIdx) = "----------------" Else resultsArr(listIdx, cIdx) = " |  ----------------"
                    Next cIdx
                    listIdx = listIdx + 1
                End If
                
                isFirstRowAdded = True
                
                ' =================================================================
                ' Ð? S?A L?I T?I ÐÂY: T?NG K?T TI?N TÍNH C? GI?M GIÁ
                ' =================================================================
                sumTongTien = sumTongTien + (valTongGoc - valGiamGia)
                sumThanhToan = sumThanhToan + val(wsData.Cells(startR, 11).Value) + val(wsData.Cells(startR, 12).Value) + val(wsData.Cells(startR, 13).Value)
                sumConLai = sumConLai + val(wsData.Cells(startR, 15).Value)
                
                Dim subR As Long
                For subR = startR To endR
                    If subR = startR Then
                        resultsArr(listIdx, 0) = Format(currentInvoiceDate, "dd/mm/yyyy")
                        resultsArr(listIdx, 1) = " |  " & currentInvoiceCust
                        resultsArr(listIdx, 2) = " |  " & currentInvoicePhone
                        resultsArr(listIdx, 3) = " |  " & currentInvoiceAddress
                        
                        If IsNumeric(currentInvoiceTotal) And currentInvoiceTotal <> "" Then
                            resultsArr(listIdx, 9) = " |  " & Format(CDbl(currentInvoiceTotal), "#,##0")
                        Else
                            resultsArr(listIdx, 9) = " |  " & currentInvoiceTotal
                        End If
                        
                        rowPaid = val(wsData.Cells(subR, 11).Value) + val(wsData.Cells(subR, 12).Value) + val(wsData.Cells(subR, 13).Value)
                        rowLeft = val(wsData.Cells(subR, 15).Value)
                        
                        resultsArr(listIdx, 10) = " |  " & Format(rowPaid, "#,##0")
                        resultsArr(listIdx, 11) = " |  " & Format(rowLeft, "#,##0")
                    Else
                        resultsArr(listIdx, 0) = ""
                        resultsArr(listIdx, 1) = " | "
                        resultsArr(listIdx, 2) = " | "
                        resultsArr(listIdx, 3) = " | "
                        resultsArr(listIdx, 9) = " | "
                        resultsArr(listIdx, 10) = " | "
                        resultsArr(listIdx, 11) = " | "
                    End If
                    
                    resultsArr(listIdx, 4) = " |  " & wsData.Cells(subR, 5).Value ' Lo?i gi?ng (C?t E)
                    resultsArr(listIdx, 5) = " |  " & wsData.Cells(subR, 6).Value ' S? lu?ng (C?t F)
                    resultsArr(listIdx, 6) = " |  " & wsData.Cells(subR, 7).Value ' ÐVT (C?t G)
                    
                    sumSoCayHienThi = sumSoCayHienThi + val(wsData.Cells(subR, 6).Value)
                    
                    donGiaVal = Trim(wsData.Cells(subR, 8).Value)  ' Ðon giá (C?t H)
                    If IsNumeric(donGiaVal) And donGiaVal <> "" Then resultsArr(listIdx, 7) = " |  " & Format(CLng(donGiaVal), "#,##0") Else resultsArr(listIdx, 7) = " |  " & donGiaVal
                    
                    thanhTienVal = Trim(wsData.Cells(subR, 9).Value) ' Thành ti?n (C?t I)
                    If IsNumeric(thanhTienVal) And thanhTienVal <> "" Then resultsArr(listIdx, 8) = " |  " & Format(CDbl(thanhTienVal), "#,##0") Else resultsArr(listIdx, 8) = " |  " & thanhTienVal
                    
                    resultsArr(listIdx, 12) = " |  " & currentInvoiceNote ' C?t Ghi chú
                    
                    listIdx = listIdx + 1
                    countFind = countFind + 1
                Next subR
            End If
            
            r = startR - 1
        Else
            r = r - 1
        End If
    Loop
    
    Me.lstResults.Clear
    If countFind > 0 Then
        Me.lstResults.List = resultsArr
    Else
        Call SetupListBoxHeader
    End If
    
    soluongcaydadat = sumSoCayHienThi
    
    On Error Resume Next
    Me.txtTongTien.Text = Format(sumTongTien, "#,##0")
    Me.txtDaThanhToan.Text = Format(sumThanhToan, "#,##0")
    Me.txtConLai.Text = Format(sumConLai, "#,##0")
    
    If soluongcaydadat = Int(soluongcaydadat) Then
        Me.txtTongSoLuongCayLoc.Text = Format(soluongcaydadat, "0")
    Else
        Me.txtTongSoLuongCayLoc.Text = Format(soluongcaydadat, "0.##")
    End If
    On Error GoTo 0
    
    If countFind = 0 And isFilter Then
        MsgBox "Khong tìm thay k?t qu? nào phù h?p!", vbExclamation, "Thong Bao"
    End If
    Exit Sub

ErrDate:
    MsgBox "Ð?nh d?ng Ngày không h?p l?! Vui ?ng nh?p theo d?ng: dd/mm/yyyy", vbCritical, "Loi"
End Sub

' -------------------------------------------------------------------------
' TH? T?C NÚT XU?T EXCEL (ÐÃ C?P NH?T ÐÚNG THU M?C C?U HÌNH PDFExportPath)
' -------------------------------------------------------------------------
Public Sub CommandButtonXuatExcel_Click()
    On Error Resume Next
    Dim wbNew As Workbook, wsNew As Worksheet
    Dim folderPath As String, filePath As String
    Dim r As Long, C As Long
    Dim startRowExcel As Long, lastRowExcel As Long
    Dim cellVal As String
    
    If Me.lstResults.ListCount <= 1 Then
        MsgBox "Khong co du lieu de xuat Excel!", vbExclamation, "Thong Bao"
        Exit Sub
    End If
    
    ' Ð?C ÐU?NG D?N T? C?U HÌNH (NAME RANGE: PDFExportPath)
    folderPath = Replace(Replace(ThisWorkbook.Names("PDFExportPath").RefersTo, "=", ""), """", "")
    Dim fso As Object: Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(folderPath) Then folderPath = ThisWorkbook.Path
    If Right(folderPath, 1) <> "\" Then folderPath = folderPath & "\"
    
    Application.ScreenUpdating = False
    
    Set wbNew = Workbooks.Add(xlWBATWorksheet)
    Set wsNew = wbNew.Sheets(1)
    wsNew.name = "BaoCao_TraCuu"
    wsNew.Cells.Font.name = "Arial"
    
    wsNew.Cells(1, 1).Value = "B" & ChrW(225) & "o c" & ChrW(225) & "o tra c" & ChrW(7913) & "u d" & ChrW(417) & "n hàng"
    wsNew.Cells(1, 1).Font.Bold = True: wsNew.Cells(1, 1).Font.Size = 14
    wsNew.Cells(2, 1).Value = "T" & ChrW(7915) & " ngày: " & Me.TextBox1.Text & " - Ð" & ChrW(7871) & "n ngày: " & Me.TextBox2.Text & " - Khách hàng: " & Me.ComboBox1.Text
    wsNew.Cells(2, 1).Font.Italic = True
    
    wsNew.Cells(4, 1).Value = "T" & ChrW(7893) & "ng ti" & ChrW(7873) & "n:"
    wsNew.Cells(4, 2).Value = val(Replace(Me.txtTongTien.Text, ",", ""))
    wsNew.Cells(4, 2).NumberFormat = "#,##0"
    
    wsNew.Cells(5, 1).Value = "Ðã thanh toán:"
    wsNew.Cells(5, 2).Value = val(Replace(Me.txtDaThanhToan.Text, ",", ""))
    wsNew.Cells(5, 2).NumberFormat = "#,##0"
    
    wsNew.Cells(6, 1).Value = "C" & ChrW(242) & "n l" & ChrW(7841) & "i:"
    wsNew.Cells(6, 2).Value = val(Replace(Me.txtConLai.Text, ",", ""))
    wsNew.Cells(6, 2).NumberFormat = "#,##0"
    
    wsNew.Cells(7, 1).Value = "T" & ChrW(7893) & "ng s" & ChrW(7889) & " l" & ChrW(432) & ChrW(7907) & "ng cây d" & ChrW(227) & " d" & ChrW(7863) & "t:"
    wsNew.Cells(7, 2).Value = val(Replace(Me.txtTongSoLuongCayLoc.Text, ",", ""))
    wsNew.Cells(7, 2).NumberFormat = "#,##0.##"
    
    wsNew.Range("A4:A7").Font.Bold = True
    
    startRowExcel = 9
    Dim targetRowExcel As Long
    targetRowExcel = startRowExcel
    
    For r = 0 To Me.lstResults.ListCount - 1
        cellVal = Me.lstResults.List(r, 0)
        
        If InStr(cellVal, "---") = 0 Then
            For C = 0 To Me.lstResults.ColumnCount - 1
                cellVal = Me.lstResults.List(r, C)
                cellVal = Trim(Replace(cellVal, " | ", ""))
                cellVal = Trim(Replace(cellVal, "|", ""))
                
                If C = 0 And cellVal <> "" Then
                    wsNew.Cells(targetRowExcel, C + 1).NumberFormat = "@"
                    wsNew.Cells(targetRowExcel, C + 1).Value = "'" & Format(cellVal, "dd/mm/yyyy")
                    wsNew.Cells(targetRowExcel, C + 1).HorizontalAlignment = xlCenter
                Else
                    wsNew.Cells(targetRowExcel, C + 1).Value = cellVal
                End If
            Next C
            targetRowExcel = targetRowExcel + 1
        End If
    Next r
    
    wsNew.Rows(startRowExcel).Font.Bold = True
    wsNew.Rows(startRowExcel).Interior.Color = RGB(220, 230, 241)
    
    lastRowExcel = wsNew.Cells(wsNew.Rows.Count, "A").End(xlUp).Row
    
    With wsNew.Range(wsNew.Cells(startRowExcel, 1), wsNew.Cells(lastRowExcel, Me.lstResults.ColumnCount)).Borders
        .LineStyle = xlContinuous
        .Weight = xlThin
        .Color = RGB(150, 150, 150)
    End With
    
    wsNew.Columns.AutoFit
    
    filePath = folderPath & "BaoCao_TraCuu_" & Format(Now, "ddmmyy_hhmmss") & ".xlsx"
    
    wbNew.SaveAs fileName:=filePath, FileFormat:=xlOpenXMLWorkbook
    Application.ScreenUpdating = True
    
    MsgBox "Da xuat file Excel thanh cong tai:" & vbCrLf & filePath, vbInformation, "Thong Bao"
    Workbooks.Open filePath
    On Error GoTo 0
End Sub

' -------------------------------------------------------------------------
' 4. S? KI?N NH?P ÐÚP CHU?T VÀO ÐON HÀNG (Ð? FIX L?I NH?Y SAI D?NG)
' -------------------------------------------------------------------------
Private Sub lstResults_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    Dim selectedIdx As Long
    Dim rDate As String, rCust As String, rPhone As String, rTotal As String, rPaid As String, rLeft As String
    
    selectedIdx = Me.lstResults.ListIndex
    If selectedIdx <= 0 Then Exit Sub
    If Left(Trim(Me.lstResults.List(selectedIdx, 0)), 3) = "---" Then Exit Sub
    
    Dim tempIdx As Long
    tempIdx = selectedIdx
    Do While tempIdx > 0
        rDate = Trim(Me.lstResults.List(tempIdx, 0))
        rCust = Trim(Replace(Me.lstResults.List(tempIdx, 1), " |  ", ""))
        rCust = Trim(Replace(rCust, " | ", ""))
        rPhone = Trim(Replace(Me.lstResults.List(tempIdx, 2), " |  ", ""))
        rPhone = Trim(Replace(rPhone, " | ", ""))
        rTotal = Trim(Replace(Me.lstResults.List(tempIdx, 9), " |  ", ""))
        rTotal = Trim(Replace(rTotal, " | ", ""))
        
        rPaid = Trim(Replace(Me.lstResults.List(tempIdx, 10), " |  ", ""))
        rPaid = Trim(Replace(rPaid, " | ", ""))
        rLeft = Trim(Replace(Me.lstResults.List(tempIdx, 11), " |  ", ""))
        rLeft = Trim(Replace(rLeft, " | ", ""))
        
        If rCust <> "" And rDate <> "" Then Exit Do
        tempIdx = tempIdx - 1
    Loop
    
    Dim wsData As Worksheet
    Dim lastRow As Long, r As Long, targetRowOnSheet As Long
    Dim strCheckDate As String
    
    Set wsData = GetSheetChiTietDatHang()
    If wsData Is Nothing Then Exit Sub
    
    lastRow = wsData.Cells(wsData.Rows.Count, "E").End(xlUp).Row
    strCheckDate = Replace(rDate, " ", "")
    
    targetRowOnSheet = 0
    Dim occurrenceInList As Long, occurrenceCount As Long
    occurrenceInList = 0: occurrenceCount = 0
    
    Dim checkIdx As Long
    For checkIdx = 1 To tempIdx
        Dim tmpC As String, tmpD As String
        tmpD = Trim(Me.lstResults.List(checkIdx, 0))
        tmpC = Trim(Replace(Me.lstResults.List(checkIdx, 1), " |  ", ""))
        tmpC = Trim(Replace(tmpC, " | ", ""))
        If tmpD = rDate And tmpC = rCust Then
            occurrenceInList = occurrenceInList + 1
        End If
    Next checkIdx
    
    ' =================================================================
    ' Ð? FIX L?I T?I ÐÂY: Quét t? dý?i lên (Step -1) ð? kh?p ðúng hóa ðõn
    ' =================================================================
    For r = lastRow To 3 Step -1
        Dim cellDateText As String, sheetC As String
        cellDateText = Trim(wsData.Cells(r, 1).Text)
        If cellDateText = "" Then cellDateText = Trim(CStr(wsData.Cells(r, 1).Value))
        
        sheetC = Trim(wsData.Cells(r, 2).Value)
        
        If (cellDateText = strCheckDate Or InStr(cellDateText, strCheckDate) > 0) And sheetC = rCust Then
            occurrenceCount = occurrenceCount + 1
            If occurrenceCount = occurrenceInList Then
                targetRowOnSheet = r
                Exit For
            End If
        End If
    Next r
    
    If rCust <> "" And rDate <> "" And targetRowOnSheet > 0 Then
        frmMenuXuLy.SelectedDate = rDate
        frmMenuXuLy.SelectedCustomer = rCust
        frmMenuXuLy.SelectedPhone = rPhone
        frmMenuXuLy.SelectedTotal = rTotal
        frmMenuXuLy.SelectedPaid = rPaid
        frmMenuXuLy.SelectedLeft = rLeft
        frmMenuXuLy.TargetRow = targetRowOnSheet
        
        On Error Resume Next
        Call UnhookMouseWheel
        On Error GoTo 0
        
        frmMenuXuLy.Show
    Else
        MsgBox "Khong xac dinh duoc don hang hop le!", vbExclamation, "Thong Bao"
    End If
End Sub

' -------------------------------------------------------------------------
' 5. CÁC HÀM H? TR? L?Y SHEET, PARSE NGÀY VÀ ÐI?U HU?NG
' -------------------------------------------------------------------------
Private Function GetSheetChiTietDatHang() As Worksheet
    On Error Resume Next
    Set GetSheetChiTietDatHang = ThisWorkbook.Sheets("Chi tiet dat hang")
    If GetSheetChiTietDatHang Is Nothing Then Set GetSheetChiTietDatHang = ThisWorkbook.Sheets("Chi ti?t d?t hàng")
    If GetSheetChiTietDatHang Is Nothing Then Set GetSheetChiTietDatHang = ThisWorkbook.Sheets("Phieu Giao Hang")
    On Error GoTo 0
End Function

Private Function ParseVNDate(ByVal varInput As Variant) As Date
    Dim txtDate As String
    Dim s() As String
    Dim d As Integer, M As Integer, Y As Integer
    
    On Error Resume Next
    txtDate = CStr(varInput)
    txtDate = Replace(txtDate, " | ", "")
    txtDate = Replace(txtDate, " ", "")
    
    If InStr(txtDate, "/") > 0 Then
        s = Split(txtDate, "/")
        If UBound(s) = 2 Then
            d = val(s(0)): M = val(s(1)): Y = val(s(2))
            If d > 0 And M > 0 And Y > 0 Then
                ParseVNDate = DateSerial(Y, M, d)
                Exit Function
            End If
        End If
    End If
    
    If IsDate(varInput) Then
        ParseVNDate = CDate(varInput)
        If Err.Number = 0 Then Exit Function
    End If
    
    ParseVNDate = DateValue(txtDate)
    If Err.Number <> 0 Then ParseVNDate = Date
    On Error GoTo 0
End Function

Public Sub TinhTongSoLuongCayToanTrang()
    Dim wsData As Worksheet
    Dim lastRow As Long, r As Long
    
    tongsoluongcaydadat = 0
    Set wsData = GetSheetChiTietDatHang()
    
    If Not wsData Is Nothing Then
        lastRow = wsData.Cells(wsData.Rows.Count, "E").End(xlUp).Row
        For r = 3 To lastRow
            If IsNumeric(wsData.Cells(r, 6).Value) Then
                tongsoluongcaydadat = tongsoluongcaydadat + val(wsData.Cells(r, 6).Value)
            End If
        Next r
    End If
End Sub

Private Sub SetupListBoxHeader()
    Dim headerArr(0 To 0, 0 To 12) As Variant
    headerArr(0, 0) = "Ng" & ChrW(224) & "y giao"
    headerArr(0, 1) = " |  Kh" & ChrW(225) & "ch h" & ChrW(224) & "ng"
    headerArr(0, 2) = " |  S" & ChrW(7889) & " " & ChrW(273) & "i" & ChrW(7879) & "n tho" & ChrW(7841) & "i"
    headerArr(0, 3) = " |  " & ChrW(272) & "i" & ChrW(7883) & "a ch" & ChrW(7881)
    headerArr(0, 4) = " |  Lo" & ChrW(7841) & "i gi" & ChrW(7889) & "ng"
    headerArr(0, 5) = " |  S" & ChrW(7889) & " l" & ChrW(432) & ChrW(7907) & "ng"
    headerArr(0, 6) = " |  " & ChrW(272) & "VT"
    headerArr(0, 7) = " |  " & ChrW(272) & ChrW(417) & "n gi" & ChrW(225)
    headerArr(0, 8) = " |  Th" & ChrW(224) & "nh ti" & ChrW(7873) & "n"
    headerArr(0, 9) = " |  T" & ChrW(7893) & "ng ti" & ChrW(7873) & "n"
    headerArr(0, 10) = " |  " & ChrW(272) & "ã thanh to" & ChrW(225) & "n"
    headerArr(0, 11) = " |  C" & ChrW(242) & "n l" & ChrW(7841) & "i"
    headerArr(0, 12) = " |  Ghi ch" & ChrW(250)
    
    Me.lstResults.Clear
    Me.lstResults.List = headerArr
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    On Error Resume Next
    Call UnhookMouseWheel
    On Error GoTo 0
End Sub

Private Sub TextBox1_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    On Error Resume Next
    Set frmCalendar.TargetTextBox = Me.TextBox1
    frmCalendar.Show
    On Error GoTo 0
End Sub

Private Sub TextBox2_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    On Error Resume Next
    Set frmCalendar.TargetTextBox = Me.TextBox2
    frmCalendar.Show
    On Error GoTo 0
End Sub

Private Sub lstResults_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    On Error Resume Next
    Dim currentIndex As Long
    currentIndex = Me.lstResults.ListIndex
    
    Select Case KeyCode
        Case vbKeyPageDown
            If currentIndex + 5 < Me.lstResults.ListCount Then
                Me.lstResults.ListIndex = currentIndex + 5
            Else
                Me.lstResults.ListIndex = Me.lstResults.ListCount - 1
            End If
            KeyCode = 0
            
        Case vbKeyPageUp
            If currentIndex - 5 >= 0 Then
                Me.lstResults.ListIndex = currentIndex - 5
            Else
                Me.lstResults.ListIndex = 0
            End If
            KeyCode = 0
    End Select
    On Error GoTo 0
End Sub
