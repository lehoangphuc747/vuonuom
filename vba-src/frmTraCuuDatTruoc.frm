Attribute VB_Name = "frmTraCuuDatTruoc"
Attribute VB_Base = "0{C29F5550-3501-4EE8-965C-BA2F89E331DF}{F5E041AC-04D2-4EC4-8CE4-4DB88A019085}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
' =========================================================================
' CODE HOÀN CH?NH FORM TRA C?U Ð?T TRU?C (frmTraCuuDatTruoc)
' Ð?NG B? CHÍNH XÁC T?N KHO CÂY V?I TH?NG KÊ BÁO CÁO
' =========================================================================

Private isInitializing As Boolean

Private Sub UserForm_Initialize()
    Dim wsData As Worksheet
    Dim lastRow As Long, i As Long
    Dim dict As Object
    Dim nameKey As Variant
    
    isInitializing = True
    
    Set wsData = ThisWorkbook.Sheets("dat truoc")
    If Not wsData Is Nothing Then
        lastRow = wsData.Cells(wsData.Rows.Count, "F").End(xlUp).Row
        
        Me.ComboBox1.AddItem "T" & ChrW(7845) & "t c" & ChrW(7843) & " kh" & ChrW(225) & "ch h" & ChrW(224) & "ng"
        Me.ComboBox1.ListIndex = 0
        
        Set dict = CreateObject("Scripting.Dictionary")
        If lastRow >= 2 Then
            For i = 2 To lastRow
                Dim custName As String
                custName = Trim(wsData.Cells(i, 3).Value)
                If custName <> "" Then dict(custName) = 1
            Next i
        End If
        
        For Each nameKey In dict.Keys
            Me.ComboBox1.AddItem nameKey
        Next nameKey
    End If
    
    Me.TextBox1.Text = "01/" & Format(Date, "mm/yyyy")
    Me.TextBox2.Text = Format(Date, "dd/mm/yyyy")
    Me.ComboBox1.ListIndex = 0
    
    With Me.lstResults
        .ColumnCount = 9
        .ColumnWidths = "90;90;130;110;170;130;85;100;100"
    End With
    
    Me.txtDaThanhToan.Text = "0"
    Call SetupListBoxHeader
    
    Me.Caption = "Tra Cuu Don Hang Dat Truoc"
    On Error Resume Next
    Call HookMouseWheel(Me.Caption, Me.lstResults)
    On Error GoTo 0
    
    isInitializing = False
    Call CommandButton1_Click
End Sub

Private Sub SetupListBoxHeader()
    Dim headerArr(0 To 0, 0 To 8) As Variant
    headerArr(0, 0) = "Ng" & ChrW(224) & "y " & ChrW(273) & ChrW(7863) & "t"
    headerArr(0, 1) = " |  Ng" & ChrW(224) & "y giao"
    headerArr(0, 2) = " |  Kh" & ChrW(225) & "ch h" & ChrW(224) & "ng"
    headerArr(0, 3) = " |  S" & ChrW(7889) & " " & ChrW(273) & "i" & ChrW(7879) & "n tho" & ChrW(7841) & "i"
    headerArr(0, 4) = " |  " & ChrW(272) & "i" & ChrW(7883) & "a ch" & ChrW(7881)
    headerArr(0, 5) = " |  Lo" & ChrW(7841) & "i gi" & ChrW(7889) & "ng"
    headerArr(0, 6) = " |  S" & ChrW(7889) & " l" & ChrW(432) & ChrW(7907) & "ng"
    headerArr(0, 7) = " |  " & ChrW(272) & ChrW(417) & "n gi" & ChrW(225)
    headerArr(0, 8) = " |  " & ChrW(272) & ChrW(7863) & "t c" & ChrW(7885) & "c"
    
    Me.lstResults.Clear
    Me.lstResults.List = headerArr
End Sub

' -------------------------------------------------------------------------
' NÚT TÌM KI?M TRA C?U Ð?T TRU?C
' -------------------------------------------------------------------------
Public Sub CommandButton1_Click()
    Dim wsData As Worksheet
    Dim lastRow As Long, r As Long, startR As Long, endR As Long
    Dim dateFrom As Date, dateTo As Date
    Dim selectCust As String, flagMatch As Boolean, countFind As Long, listIdx As Long
    Dim currentBookDate As Date, currentInvoiceDate As Date
    Dim dateDatStr As String, dateGiaoStr As String
    Dim currentInvoiceCust As String, currentInvoicePhone As String, currentInvoiceAddress As String
    Dim donGiaVal As String, cocVal As String, soLuongVal As String
    Dim sumTongTien As Double, sumThanhToan As Double, sumConLai As Double
    Dim totalDatTruocTuyetDoi As Double
    Dim tonKhoCalculated As Double, conLaiVal As Double
    
    sumTongTien = 0: sumThanhToan = 0: sumConLai = 0: totalDatTruocTuyetDoi = 0
    Set wsData = ThisWorkbook.Sheets("dat truoc")
    
    If wsData Is Nothing Then Exit Sub
    lastRow = wsData.Cells(wsData.Rows.Count, "F").End(xlUp).Row
    
    dateFrom = ParseVNDate(Me.TextBox1.Text)
    dateTo = ParseVNDate(Me.TextBox2.Text)
    
    selectCust = Me.ComboBox1.Text
    countFind = 0
    
    ' 1. QUÉT PH?: L?Y T?NG Ð?T TRU?C TOÀN SHEET
    If lastRow >= 2 Then
        For r = 2 To lastRow
            If Trim(wsData.Cells(r, 6).Value) <> "" Then
                totalDatTruocTuyetDoi = totalDatTruocTuyetDoi + val(wsData.Cells(r, 7).Value)
            End If
        Next r
    End If
    
    ' 2. Ð?M S? DÒNG KH?P
    Dim totalRowsToCreate As Long
    totalRowsToCreate = 1
    If lastRow >= 2 Then
        For r = 2 To lastRow
            If Trim(wsData.Cells(r, 1).Value) <> "" Then
                currentBookDate = ParseVNDate(wsData.Cells(r, 1).Value)
                currentInvoiceCust = Trim(wsData.Cells(r, 3).Value)
            End If
            
            flagMatch = False
            If currentBookDate >= dateFrom And currentBookDate <= dateTo Then
                If selectCust = "T" & ChrW(7845) & "t c" & ChrW(7843) & " kh" & ChrW(225) & "ch h" & ChrW(224) & "ng" Or currentInvoiceCust = selectCust Then
                    flagMatch = True
                End If
            End If
            
            If flagMatch Then
                If Trim(wsData.Cells(r, 1).Value) <> "" And totalRowsToCreate > 1 Then
                    totalRowsToCreate = totalRowsToCreate + 1
                End If
                totalRowsToCreate = totalRowsToCreate + 1
            End If
        Next r
    End If
    
    Dim resultsArr() As Variant
    ReDim resultsArr(0 To totalRowsToCreate - 1, 0 To 8)
    
    resultsArr(0, 0) = "Ng" & ChrW(224) & "y " & ChrW(273) & ChrW(7863) & "t"
    resultsArr(0, 1) = " |  Ng" & ChrW(224) & "y giao"
    resultsArr(0, 2) = " |  Kh" & ChrW(225) & "ch h" & ChrW(224) & "ng"
    resultsArr(0, 3) = " |  S" & ChrW(7889) & " " & ChrW(273) & "i" & ChrW(7879) & "n tho" & ChrW(7841) & "i"
    resultsArr(0, 4) = " |  " & ChrW(272) & "i" & ChrW(7883) & "a ch" & ChrW(7881)
    resultsArr(0, 5) = " |  Lo" & ChrW(7841) & "i gi" & ChrW(7889) & "ng"
    resultsArr(0, 6) = " |  S" & ChrW(7889) & " l" & ChrW(432) & ChrW(7907) & "ng"
    resultsArr(0, 7) = " |  " & ChrW(272) & ChrW(417) & "n gi" & ChrW(225)
    resultsArr(0, 8) = " |  " & ChrW(272) & ChrW(7863) & "t c" & ChrW(7885) & "c"
    
    listIdx = 1
    Dim isFirstRowAdded As Boolean
    isFirstRowAdded = False
    
    ' 3. N?P D? LI?U B?NG LISTBOX
    r = lastRow
    Do While r >= 2
        If wsData.Cells(r, 6).Value <> "" Then
            endR = r
            startR = r
            Do While startR > 2 And wsData.Cells(startR, 1).Value = "" And wsData.Cells(startR - 1, 6).Value <> ""
                startR = startR - 1
            Loop
            If wsData.Cells(startR, 1).Value = "" Then startR = startR - 1
            
            currentBookDate = ParseVNDate(wsData.Cells(startR, 1).Value)
            currentInvoiceDate = ParseVNDate(wsData.Cells(startR, 2).Value)
            
            dateDatStr = Format(currentBookDate, "dd/mm/yyyy")
            dateGiaoStr = Format(currentInvoiceDate, "dd/mm/yyyy")
            
            currentInvoiceCust = Trim(wsData.Cells(startR, 3).Value)
            currentInvoicePhone = Trim(wsData.Cells(startR, 4).Value)
            currentInvoiceAddress = Trim(wsData.Cells(startR, 5).Value)
            
            flagMatch = False
            If currentBookDate >= dateFrom And currentBookDate <= dateTo Then
                If selectCust = "T" & ChrW(7845) & "t c" & ChrW(7843) & " kh" & ChrW(225) & "ch h" & ChrW(224) & "ng" Or currentInvoiceCust = selectCust Then
                    flagMatch = True
                End If
            End If
            
            If flagMatch Then
                If isFirstRowAdded Then
                    Dim cIdx As Integer
                    For cIdx = 0 To 8
                        If cIdx = 0 Then resultsArr(listIdx, cIdx) = "--------" Else resultsArr(listIdx, cIdx) = " | --------"
                    Next cIdx
                    listIdx = listIdx + 1
                End If
                
                isFirstRowAdded = True
                
                Dim nextR As Long, rowTotalBill As Double
                rowTotalBill = val(wsData.Cells(startR, 7).Value) * val(wsData.Cells(startR, 8).Value)
                For nextR = startR + 1 To endR
                    rowTotalBill = rowTotalBill + (val(wsData.Cells(nextR, 7).Value) * val(wsData.Cells(nextR, 8).Value))
                Next nextR
                
                sumTongTien = sumTongTien + rowTotalBill
                sumThanhToan = sumThanhToan + val(wsData.Cells(startR, 9).Value)
                
                Dim subR As Long
                For subR = startR To endR
                    If subR = startR Then
                        resultsArr(listIdx, 0) = dateDatStr
                        resultsArr(listIdx, 1) = " |  " & dateGiaoStr
                        resultsArr(listIdx, 2) = " |  " & currentInvoiceCust
                        resultsArr(listIdx, 3) = " |  " & currentInvoicePhone
                        resultsArr(listIdx, 4) = " |  " & currentInvoiceAddress
                    Else
                        resultsArr(listIdx, 0) = ""
                        resultsArr(listIdx, 1) = " | "
                        resultsArr(listIdx, 2) = " | "
                        resultsArr(listIdx, 3) = " | "
                        resultsArr(listIdx, 4) = " | "
                    End If
                    
                    resultsArr(listIdx, 5) = " |  " & wsData.Cells(subR, 6).Value
                    
                    soLuongVal = Trim(wsData.Cells(subR, 7).Value)
                    resultsArr(listIdx, 6) = " |  " & Format(val(soLuongVal), "#,##0")
                    
                    donGiaVal = Trim(wsData.Cells(subR, 8).Value)
                    resultsArr(listIdx, 7) = " |  " & Format(val(donGiaVal), "#,##0")
                    
                    cocVal = Trim(wsData.Cells(subR, 9).Value)
                    If subR = startR Then
                        resultsArr(listIdx, 8) = " |  " & Format(val(cocVal), "#,##0")
                    Else
                        resultsArr(listIdx, 8) = " | "
                    End If
                    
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
    
    Me.txtDaThanhToan.Text = Format(sumThanhToan, "#,##0")
    
    ' 4. TÍNH T?N KHO VÀ CÒN L?I (Ð?NG B? V?I TH?NG KÊ BÁO CÁO)
    On Error Resume Next
    tonKhoCalculated = GetTongCayTonKhoGlobal()
    
    If tonKhoCalculated = Int(tonKhoCalculated) Then
        Me.txtTonKho.Text = Format(tonKhoCalculated, "0")
    Else
        Me.txtTonKho.Text = Format(tonKhoCalculated, "0.##")
    End If
    
    If totalDatTruocTuyetDoi = Int(totalDatTruocTuyetDoi) Then
        Me.txtTongDatTruoc.Text = Format(totalDatTruocTuyetDoi, "0")
    Else
        Me.txtTongDatTruoc.Text = Format(totalDatTruocTuyetDoi, "0.##")
    End If
    
    conLaiVal = tonKhoCalculated - totalDatTruocTuyetDoi
    If conLaiVal = Int(conLaiVal) Then
        Me.txtConLai.Text = Format(conLaiVal, "0")
    Else
        Me.txtConLai.Text = Format(conLaiVal, "0.##")
    End If
    On Error GoTo 0
    
    If countFind = 0 Then
        MsgBox "Khong tim thay ket qua dat truoc nao phu hop!", vbExclamation, "Thong Bao"
    End If
    Exit Sub
End Sub

' -------------------------------------------------------------------------
' HÀM TRUY V?N T?NG T?N KHO TOÀN H? TH?NG (L?Y ÐÚNG T? SHEET TonKho, Nhân công VÀ Chi ti?t d?t hàng)
' -------------------------------------------------------------------------
Private Function GetTongCayTonKhoGlobal() As Double
    Dim wsTK As Worksheet, wsNC As Worksheet, wsDH As Worksheet
    Dim lastR As Long, i As Long
    Dim tongTonKho As Double
    Dim arrData As Variant
    
    tongTonKho = 0
    On Error Resume Next
    
    ' 1. L?y t?ng cây gi?ng nh?p t? l?ch s? Sheet TonKho
    Set wsTK = ThisWorkbook.Sheets("TonKho")
    If Not wsTK Is Nothing Then
        lastR = wsTK.Cells(wsTK.Rows.Count, "B").End(xlUp).Row
        If lastR >= 2 Then
            arrData = wsTK.Range("B2:B" & lastR).Value
            If IsArray(arrData) Then
                For i = 1 To UBound(arrData, 1)
                    If IsNumeric(arrData(i, 1)) Then tongTonKho = tongTonKho + val(arrData(i, 1))
                Next i
            Else
                tongTonKho = val(arrData)
            End If
        End If
    End If
    
    ' 2. C?ng thêm s? cây c?m v? t? Sheet Nhân công
    Set wsNC = ThisWorkbook.Sheets("Nhân công")
    If wsNC Is Nothing Then Set wsNC = ThisWorkbook.Sheets("Nhan cong")
    If Not wsNC Is Nothing Then
        lastR = wsNC.Cells(wsNC.Rows.Count, "A").End(xlUp).Row
        If lastR >= 2 Then
            arrData = wsNC.Range("E2:E" & lastR).Value
            If IsArray(arrData) Then
                For i = 1 To UBound(arrData, 1)
                    If IsNumeric(arrData(i, 1)) Then tongTonKho = tongTonKho + val(arrData(i, 1))
                Next i
            Else
                tongTonKho = tongTonKho + val(arrData)
            End If
        End If
    End If
    
    ' 3. Tr? di t?ng s? cây dã d?t/xu?t t? Sheet Chi ti?t d?t hàng
    Set wsDH = ThisWorkbook.Sheets("Chi tiet dat hang")
    If wsDH Is Nothing Then Set wsDH = ThisWorkbook.Sheets("Chi ti?t d?t hàng")
    If Not wsDH Is Nothing Then
        lastR = wsDH.Cells(wsDH.Rows.Count, "E").End(xlUp).Row
        If lastR >= 3 Then
            arrData = wsDH.Range("F3:F" & lastR).Value
            If IsArray(arrData) Then
                For i = 1 To UBound(arrData, 1)
                    If IsNumeric(arrData(i, 1)) Then tongTonKho = tongTonKho - val(arrData(i, 1))
                Next i
            Else
                tongTonKho = tongTonKho - val(arrData)
            End If
        End If
    End If
    On Error GoTo 0
    
    GetTongCayTonKhoGlobal = tongTonKho
End Function

' -------------------------------------------------------------------------
' HÀM PARSE NGÀY AN TOÀN VI?T NAM (D/M/Y)
' -------------------------------------------------------------------------
Private Function ParseVNDate(ByVal varInput As Variant) As Date
    Dim txtDate As String
    Dim s() As String
    Dim d As Integer, M As Integer, Y As Integer
    
    On Error Resume Next
    If VarType(varInput) = vbDate Then
        ParseVNDate = CDate(varInput)
        Exit Function
    End If
    
    txtDate = Trim(CStr(varInput))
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
    ElseIf InStr(txtDate, "-") > 0 Then
        s = Split(txtDate, "-")
        If UBound(s) = 2 Then
            d = val(s(0)): M = val(s(1)): Y = val(s(2))
            If d > 0 And M > 0 And Y > 0 Then
                ParseVNDate = DateSerial(Y, M, d)
                Exit Function
            End If
        End If
    End If
    
    If IsNumeric(varInput) And val(varInput) > 30000 Then
        ParseVNDate = CDate(varInput)
        Exit Function
    End If
    
    ParseVNDate = DateValue(txtDate)
    If Err.Number <> 0 Then ParseVNDate = Date
    On Error GoTo 0
End Function

Private Sub txtTonKho_Change()
    If isInitializing Then Exit Sub
    Dim tonKhoVal As Double, datTruocVal As Double, conLaiVal As Double
    On Error Resume Next
    tonKhoVal = val(Replace(Replace(Me.txtTonKho.Text, ".", ""), ",", ""))
    datTruocVal = val(Replace(Replace(Me.txtTongDatTruoc.Text, ".", ""), ",", ""))
    
    conLaiVal = tonKhoVal - datTruocVal
    If conLaiVal = Int(conLaiVal) Then
        Me.txtConLai.Text = Format(conLaiVal, "0")
    Else
        Me.txtConLai.Text = Format(conLaiVal, "0.##")
    End If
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

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    On Error Resume Next
    Call UnhookMouseWheel
    On Error GoTo 0
End Sub

Private Sub lstResults_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    Dim selectedIdx As Long
    Dim rDate As String, rCust As String, rPhone As String
    
    selectedIdx = Me.lstResults.ListIndex
    If selectedIdx <= 0 Then Exit Sub
    If Left(Trim(Me.lstResults.List(selectedIdx, 0)), 3) = "---" Then Exit Sub
    
    Dim tempIdx As Long
    tempIdx = selectedIdx
    Do While tempIdx > 0
        rDate = Trim(Me.lstResults.List(tempIdx, 0))
        rCust = Trim(Replace(Me.lstResults.List(tempIdx, 2), " |  ", ""))
        rCust = Trim(Replace(rCust, " | ", ""))
        rPhone = Trim(Replace(Me.lstResults.List(tempIdx, 3), " |  ", ""))
        rPhone = Trim(Replace(rPhone, " | ", ""))
        
        If rCust <> "" And rDate <> "" Then Exit Do
        tempIdx = tempIdx - 1
    Loop
    
    Dim wsData As Worksheet
    Dim lastRow As Long, r As Long, targetRowOnSheet As Long
    Dim checkDate As Date
    
    Set wsData = ThisWorkbook.Sheets("dat truoc")
    If wsData Is Nothing Then Exit Sub
    
    lastRow = wsData.Cells(wsData.Rows.Count, "F").End(xlUp).Row
    checkDate = ParseVNDate(rDate)
    
    targetRowOnSheet = 0
    Dim occurrenceInList As Long, occurrenceCount As Long
    occurrenceInList = 0: occurrenceCount = 0
    
    Dim checkIdx As Long
    For checkIdx = 1 To tempIdx
        Dim tmpC As String, tmpD As String
        tmpD = Trim(Me.lstResults.List(checkIdx, 0))
        tmpC = Trim(Replace(Me.lstResults.List(checkIdx, 2), " |  ", ""))
        tmpC = Trim(Replace(tmpC, " | ", ""))
        If tmpD = rDate And tmpC = rCust Then
            occurrenceInList = occurrenceInList + 1
        End If
    Next checkIdx
    
    For r = 2 To lastRow
        If Trim(wsData.Cells(r, 1).Value) <> "" Then
            Dim sheetD As Date, sheetC As String
            sheetD = ParseVNDate(wsData.Cells(r, 1).Value)
            sheetC = Trim(wsData.Cells(r, 3).Value)
            
            If sheetD = checkDate And sheetC = rCust Then
                occurrenceCount = occurrenceCount + 1
                If occurrenceCount = occurrenceInList Then
                    targetRowOnSheet = r
                    Exit For
                End If
            End If
        End If
    Next r
    
    If targetRowOnSheet > 0 Then
        frmMenuXuLyDatTruoc.TargetRow = targetRowOnSheet
        frmMenuXuLyDatTruoc.TiencocGlobal = val(wsData.Cells(targetRowOnSheet, 9).Value)
        frmMenuXuLyDatTruoc.Show
    Else
        MsgBox "Khong xac dinh duoc dong goc hop le cua don hang!", vbExclamation, "Thong Bao"
    End If
End Sub
