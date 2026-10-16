Attribute VB_Name = "frmNhanCong"
Attribute VB_Base = "0{58DFEA17-85F6-4598-9BC7-3E3E9A8FD917}{15B39C42-98B1-4A05-8812-A3CDE4FEE6FE}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
' =========================================================================
' CODE HOÀN CH?NH FORM QU?N LÝ C?M V? (frmNhanCong) - FIX CHU?N Ð?NH D?NG NGÀY
' =========================================================================

Public CurrentSheetName As String

Public caytonkhobandau As Double
Public tongsoluongcaydacam As Double
Public tongsoluongcaydadat As Double
Public tongcaytonkho As Double
Public soluongcaydacam As Double

Private Sub UserForm_Initialize()
    With Me.lstNhanCong
        .ColumnCount = 7
        .ColumnWidths = "85;110;125;110;135;150;160"
    End With
    
    CurrentSheetName = "Nhân công"
    
    Me.txtTuNgay.Text = "01/" & Format(Date, "mm/yyyy")
    Me.txtDenNgay.Text = Format(Date, "dd/mm/yyyy")
    
    Call LoadDataNhanCong(False)
End Sub

Private Sub lstNhanCong_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    Dim selectedIdx As Long
    Dim targetRowOnSheet As Long
    
    selectedIdx = Me.lstNhanCong.ListIndex
    If selectedIdx <= 0 Then Exit Sub
    
    On Error Resume Next
    targetRowOnSheet = CLng(Me.lstNhanCong.List(selectedIdx, 7))
    On Error GoTo 0
    
    If targetRowOnSheet >= 2 Then
        frmMenuXuLyNhanCong.TargetRow = targetRowOnSheet
        frmMenuXuLyNhanCong.TargetSheet = CurrentSheetName
        frmMenuXuLyNhanCong.Show
    Else
        MsgBox "Khong xac dinh duoc dong goc hop le!", vbExclamation, "Thong Bao"
    End If
End Sub

Private Sub txtTuNgay_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    On Error Resume Next
    Set frmCalendar.TargetTextBox = Me.txtTuNgay
    frmCalendar.Show
    On Error GoTo 0
End Sub

Private Sub txtDenNgay_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    On Error Resume Next
    Set frmCalendar.TargetTextBox = Me.txtDenNgay
    frmCalendar.Show
    On Error GoTo 0
End Sub

Private Sub btnTimKiem_Click()
    Call LoadDataNhanCong(True)
End Sub

Private Sub SetupListBoxHeader()
    Dim headerArr(0 To 0, 0 To 6) As Variant
    headerArr(0, 0) = "Ng" & ChrW(224) & "y"
    headerArr(0, 1) = " |  S" & ChrW(7889) & " l" & ChrW(432) & ChrW(7907) & "ng (V" & ChrW(7881) & ")"
    headerArr(0, 2) = " |  " & ChrW(272) & ChrW(417) & "n gi" & ChrW(225) & " (VN" & ChrW(272) & "/V" & ChrW(7881) & ")"
    headerArr(0, 3) = " |  Th" & ChrW(224) & "nh ti" & ChrW(7873) & "n"
    headerArr(0, 4) = " |  S" & ChrW(7889) & " l" & ChrW(432) & ChrW(7907) & "ng (Thi" & ChrW(234) & "n)"
    headerArr(0, 5) = " |  Tr" & ChrW(7841) & "ng th" & ChrW(225) & "i thanh to" & ChrW(225) & "n"
    headerArr(0, 6) = " |  Ghi ch" & ChrW(250)
    
    Me.lstNhanCong.Clear
    Me.lstNhanCong.List = headerArr
    
    On Error Resume Next
    Me.txtTongTienCamVi.Text = "0 VNÐ"
    Me.txtTongCayDaCam.Text = "0"
    
    Dim tmpTon As Double
    tmpTon = GetTongCayTonKhoGlobal()
    If tmpTon = Int(tmpTon) Then
        Me.txtTongCayTonKho.Text = Format(tmpTon, "0")
    Else
        Me.txtTongCayTonKho.Text = Format(tmpTon, "0.##")
    End If
    On Error GoTo 0
End Sub

Public Sub LoadDataNhanCong(ByVal isFilter As Boolean)
    Dim wsNC As Worksheet
    Dim lastRow As Long, r As Long, i As Long, j As Long
    Dim tuNgay As Date, denNgay As Date, ngayRow As Date
    Dim valColA As String
    Dim isMatch As Boolean
    Dim countMatch As Long
    Dim sumThanhTienHienThi As Double
    
    sumThanhTienHienThi = 0
    soluongcaydacam = 0
    
    Set wsNC = GetSheetNhanCong()
    If wsNC Is Nothing Then
        Call SetupListBoxHeader
        Exit Sub
    End If
    
    lastRow = wsNC.Cells(wsNC.Rows.Count, "A").End(xlUp).Row
    
    tongsoluongcaydacam = 0
    If lastRow >= 2 Then
        Dim arrNC As Variant
        arrNC = wsNC.Range("E2:E" & lastRow).Value
        If IsArray(arrNC) Then
            For i = 1 To UBound(arrNC, 1)
                If IsNumeric(arrNC(i, 1)) Then tongsoluongcaydacam = tongsoluongcaydacam + val(arrNC(i, 1))
            Next i
        Else
            tongsoluongcaydacam = val(arrNC)
        End If
    End If
    
    tongsoluongcaydadat = GetTongSoLuongCayDaDat()
    
    If isFilter Then
        tuNgay = ParseVNDate(Me.txtTuNgay.Text)
        denNgay = ParseVNDate(Me.txtDenNgay.Text)
    End If
    
    countMatch = 0
    If lastRow >= 2 Then
        For r = 2 To lastRow
            valColA = UCase(Trim(wsNC.Cells(r, 1).Text))
            If valColA <> "" And InStr(valColA, "NGÀY") = 0 And InStr(valColA, "STT") = 0 Then
                isMatch = False
                
                ngayRow = ParseVNDate(wsNC.Cells(r, 1).Value)
                
                If isFilter Then
                    If ngayRow >= tuNgay And ngayRow <= denNgay Then isMatch = True
                Else
                    isMatch = True
                End If
                If isMatch Then countMatch = countMatch + 1
            End If
        Next r
    End If
    
    If countMatch = 0 Then
        Call SetupListBoxHeader
        If isFilter Then MsgBox "Khong tim thay du lieu nhan cong phu hop!", vbExclamation, "Thong Bao"
        Exit Sub
    End If
    
    Dim tempArr() As Variant
    ReDim tempArr(1 To countMatch, 1 To 9)
    
    Dim idx As Long
    idx = 0
    For r = 2 To lastRow
        valColA = UCase(Trim(wsNC.Cells(r, 1).Text))
        If valColA <> "" And InStr(valColA, "NGÀY") = 0 And InStr(valColA, "STT") = 0 Then
            isMatch = False
            
            ngayRow = ParseVNDate(wsNC.Cells(r, 1).Value)
            
            If isFilter Then
                If ngayRow >= tuNgay And ngayRow <= denNgay Then isMatch = True
            Else
                isMatch = True
            End If
            
            If isMatch Then
                idx = idx + 1
                tempArr(idx, 1) = Format(ngayRow, "dd/mm/yyyy")
                
                tempArr(idx, 2) = " |  " & Format(val(wsNC.Cells(r, 2).Value), "#,##0")
                tempArr(idx, 3) = " |  " & Format(val(wsNC.Cells(r, 3).Value), "#,##0")
                tempArr(idx, 4) = " |  " & Format(val(wsNC.Cells(r, 4).Value), "#,##0")
                
                Dim valThien As Double
                valThien = val(wsNC.Cells(r, 5).Value)
                If valThien = Int(valThien) Then
                    tempArr(idx, 5) = " |  " & Format(valThien, "0")
                Else
                    tempArr(idx, 5) = " |  " & Format(valThien, "0.##")
                End If
                
                tempArr(idx, 6) = " |  " & wsNC.Cells(r, 6).Value
                tempArr(idx, 7) = " |  " & wsNC.Cells(r, 7).Value
                tempArr(idx, 8) = ngayRow
                tempArr(idx, 9) = r
                
                sumThanhTienHienThi = sumThanhTienHienThi + val(wsNC.Cells(r, 4).Value)
                soluongcaydacam = soluongcaydacam + valThien
            End If
        End If
    Next r
    
    Dim tempVal As Variant, colK As Long
    For i = 1 To countMatch - 1
        For j = i + 1 To countMatch
            If CDate(tempArr(i, 8)) < CDate(tempArr(j, 8)) Then
                For colK = 1 To 9
                    tempVal = tempArr(i, colK)
                    tempArr(i, colK) = tempArr(j, colK)
                    tempArr(j, colK) = tempVal
                Next colK
            End If
        Next j
    Next i
    
    Dim dataArr() As Variant
    ReDim dataArr(0 To countMatch, 0 To 7)
    
    dataArr(0, 0) = "Ng" & ChrW(224) & "y"
    dataArr(0, 1) = " |  S" & ChrW(7889) & " l" & ChrW(432) & ChrW(7907) & "ng (V" & ChrW(7881) & ")"
    dataArr(0, 2) = " |  " & ChrW(272) & ChrW(417) & "n gi" & ChrW(225) & " (VN" & ChrW(272) & "/V" & ChrW(7881) & ")"
    dataArr(0, 3) = " |  Th" & ChrW(224) & "nh ti" & ChrW(7873) & "n"
    dataArr(0, 4) = " |  S" & ChrW(7889) & " l" & ChrW(432) & ChrW(7907) & "ng (Thi" & ChrW(234) & "n)"
    dataArr(0, 5) = " |  Tr" & ChrW(7841) & "ng th" & ChrW(225) & "i thanh to" & ChrW(225) & "n"
    dataArr(0, 6) = " |  Ghi ch" & ChrW(250)
    dataArr(0, 7) = ""
    
    For i = 1 To countMatch
        For j = 1 To 7
            dataArr(i, j - 1) = tempArr(i, j)
        Next j
        dataArr(i, 7) = tempArr(i, 9)
    Next i
    
    Me.lstNhanCong.Clear
    Me.lstNhanCong.List = dataArr
    
    tongcaytonkho = GetTongCayTonKhoGlobal()
    
    On Error Resume Next
    Me.txtTongTienCamVi.Text = Format(sumThanhTienHienThi, "#,##0") & " VNÐ"
    
    If soluongcaydacam = Int(soluongcaydacam) Then
        Me.txtTongCayDaCam.Text = Format(soluongcaydacam, "0")
    Else
        Me.txtTongCayDaCam.Text = Format(soluongcaydacam, "0.##")
    End If
    
    If tongcaytonkho = Int(tongcaytonkho) Then
        Me.txtTongCayTonKho.Text = Format(tongcaytonkho, "0")
    Else
        Me.txtTongCayTonKho.Text = Format(tongcaytonkho, "0.##")
    End If
    On Error GoTo 0
End Sub

Private Function GetTongCayTonKhoGlobal() As Double
    Dim wsTK As Worksheet, wsNC As Worksheet, wsDH As Worksheet
    Dim lastR As Long, i As Long
    Dim tongTonKho As Double
    Dim arrData As Variant
    
    tongTonKho = 0
    On Error Resume Next
    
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
    
    Set wsNC = GetSheetNhanCong()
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

Private Function GetTongSoLuongCayDaDat() As Double
    Dim wsDH As Worksheet
    Dim arrDH As Variant
    Dim lastR As Long, i As Long
    Dim sumCay As Double
    
    sumCay = 0
    On Error Resume Next
    Set wsDH = ThisWorkbook.Sheets("Chi tiet dat hang")
    If wsDH Is Nothing Then Set wsDH = ThisWorkbook.Sheets("Chi ti?t d?t hàng")
    
    If Not wsDH Is Nothing Then
        lastR = wsDH.Cells(wsDH.Rows.Count, "E").End(xlUp).Row
        If lastR >= 3 Then
            arrDH = wsDH.Range("F3:F" & lastR).Value
            If IsArray(arrDH) Then
                For i = 1 To UBound(arrDH, 1)
                    If IsNumeric(arrDH(i, 1)) Then sumCay = sumCay + val(arrDH(i, 1))
                Next i
            Else
                sumCay = val(arrDH)
            End If
        End If
    End If
    
    GetTongSoLuongCayDaDat = sumCay
    On Error GoTo 0
End Function

Private Function GetSheetNhanCong() As Worksheet
    On Error Resume Next
    Set GetSheetNhanCong = ThisWorkbook.Sheets("Nhân công")
    If GetSheetNhanCong Is Nothing Then Set GetSheetNhanCong = ThisWorkbook.Sheets("Nhan cong")
    On Error GoTo 0
End Function

Private Sub btnThemMoi_Click()
    frmNhapNhanCong.EditRowIndex = 0
    frmNhapNhanCong.TargetSheet = "Nhân công"
    frmNhapNhanCong.Show
End Sub

' =========================================================================
' NÚT XU?T FILE EXCEL - ÐÃ Ð?NG B? ÐU?NG D?N C?U HÌNH "PDFExportPath"
' =========================================================================
Private Sub btnXuatFile_Click()
    On Error Resume Next
    Dim wbNew As Workbook
    Dim wsNew As Worksheet
    Dim r As Long, C As Long
    Dim cellVal As String
    Dim fileName As String, filePath As String, folderPath As String
    
    If Me.lstNhanCong.ListCount <= 1 Then
        MsgBox "Khong co du lieu nhan cong de xuat file!", vbExclamation, "Thong Bao"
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
    wsNew.name = "NhanCong_CamVi"
    
    wsNew.Cells.Font.name = "Arial"
    
    wsNew.Cells(1, 1).Value = "B" & ChrW(193) & "O C" & ChrW(193) & "O D" & ChrW(7918) & " LI" & ChrW(7878) & "U C" & ChrW(7850) & "M V" & ChrW(7880) & " NH" & ChrW(194) & "N C" & ChrW(212) & "NG"
    wsNew.Cells(1, 1).Font.Bold = True
    wsNew.Cells(1, 1).Font.Size = 14
    
    wsNew.Cells(2, 1).Value = "Th" & ChrW(7901) & "i gian xu" & ChrW(7845) & "t: " & Format(Now, "dd/mm/yyyy hh:mm:ss") & " (L" & ChrW(7885) & "c t" & ChrW(7913) & ": " & Me.txtTuNgay.Text & " " & ChrW(273) & ChrW(7871) & "n: " & Me.txtDenNgay.Text & ")"
    wsNew.Cells(2, 1).Font.Italic = True
    
    wsNew.Cells(4, 1).Value = "STT"
    wsNew.Cells(4, 2).Value = "Ng" & ChrW(224) & "y"
    wsNew.Cells(4, 3).Value = "S" & ChrW(7889) & " l" & ChrW(432) & ChrW(7907) & "ng (V" & ChrW(7881) & ")"
    wsNew.Cells(4, 4).Value = " " & ChrW(272) & ChrW(417) & "n gi" & ChrW(225) & " (VN" & ChrW(272) & "/V" & ChrW(7881) & ")"
    wsNew.Cells(4, 5).Value = "Th" & ChrW(224) & "nh ti" & ChrW(7873) & "n"
    wsNew.Cells(4, 6).Value = "S" & ChrW(7889) & " l" & ChrW(432) & ChrW(7907) & "ng (Thi" & ChrW(234) & "n)"
    wsNew.Cells(4, 7).Value = "Tr" & ChrW(7841) & "ng th" & ChrW(225) & "i thanh to" & ChrW(225) & "n"
    wsNew.Cells(4, 8).Value = "Ghi ch" & ChrW(250)
    
    wsNew.Range("A4:H4").Font.Bold = True
    wsNew.Range("A4:H4").Interior.Color = RGB(220, 230, 241)
    wsNew.Range("A4:H4").HorizontalAlignment = xlCenter
    
    Dim outRow As Long
    outRow = 5
    For r = 1 To Me.lstNhanCong.ListCount - 1
        wsNew.Cells(outRow, 1).Value = r
        wsNew.Cells(outRow, 1).HorizontalAlignment = xlCenter
        
        cellVal = Trim(Replace(Me.lstNhanCong.List(r, 0), " | ", ""))
        wsNew.Cells(outRow, 2).NumberFormat = "@"
        wsNew.Cells(outRow, 2).Value = "'" & cellVal
        wsNew.Cells(outRow, 2).HorizontalAlignment = xlCenter
        
        cellVal = Trim(Replace(Me.lstNhanCong.List(r, 1), " | ", ""))
        wsNew.Cells(outRow, 3).Value = val(Replace(Replace(cellVal, ".", ""), ",", ""))
        wsNew.Cells(outRow, 3).NumberFormat = "#,##0"
        
        cellVal = Trim(Replace(Me.lstNhanCong.List(r, 2), " | ", ""))
        wsNew.Cells(outRow, 4).Value = val(Replace(Replace(cellVal, ".", ""), ",", ""))
        wsNew.Cells(outRow, 4).NumberFormat = "#,##0"
        
        cellVal = Trim(Replace(Me.lstNhanCong.List(r, 3), " | ", ""))
        wsNew.Cells(outRow, 5).Value = val(Replace(Replace(cellVal, ".", ""), ",", ""))
        wsNew.Cells(outRow, 5).NumberFormat = "#,##0"
        
        cellVal = Trim(Replace(Me.lstNhanCong.List(r, 4), " | ", ""))
        wsNew.Cells(outRow, 6).Value = val(Replace(cellVal, ",", "."))
        wsNew.Cells(outRow, 6).NumberFormat = "0.##"
        
        cellVal = Trim(Replace(Me.lstNhanCong.List(r, 5), " | ", ""))
        wsNew.Cells(outRow, 7).Value = cellVal
        wsNew.Cells(outRow, 7).HorizontalAlignment = xlCenter
        
        cellVal = Trim(Replace(Me.lstNhanCong.List(r, 6), " | ", ""))
        wsNew.Cells(outRow, 8).Value = cellVal
        
        outRow = outRow + 1
    Next r
    
    wsNew.Cells(outRow, 1).Value = "T" & ChrW(7893) & "NG C" & ChrW(7893) & "NG"
    wsNew.Cells(outRow, 1).Font.Bold = True
    wsNew.Range(wsNew.Cells(outRow, 1), wsNew.Cells(outRow, 2)).Merge
    wsNew.Range(wsNew.Cells(outRow, 1), wsNew.Cells(outRow, 2)).HorizontalAlignment = xlCenter
    
    wsNew.Cells(outRow, 5).Formula = "=SUM(E5:E" & (outRow - 1) & ")"
    wsNew.Cells(outRow, 5).Font.Bold = True
    wsNew.Cells(outRow, 5).NumberFormat = "#,##0"
    
    wsNew.Cells(outRow, 6).Formula = "=SUM(F5:F" & (outRow - 1) & ")"
    wsNew.Cells(outRow, 6).Font.Bold = True
    wsNew.Cells(outRow, 6).NumberFormat = "0.##"
    
    wsNew.Range(wsNew.Cells(outRow, 1), wsNew.Cells(outRow, 8)).Interior.Color = RGB(255, 242, 204)
    
    With wsNew.Range(wsNew.Cells(4, 1), wsNew.Cells(outRow, 8)).Borders
        .LineStyle = xlContinuous
        .Weight = xlThin
        .Color = RGB(150, 150, 150)
    End With
    
    wsNew.Columns("B:G").AutoFit
    wsNew.Columns("A").ColumnWidth = 8
    wsNew.Columns("H").ColumnWidth = 35
    
    fileName = "BaoCao_NhanCong_" & Format(Now, "ddmmyy_hhmmss") & ".xlsx"
    filePath = folderPath & fileName
    
    wbNew.SaveAs fileName:=filePath, FileFormat:=xlOpenXMLWorkbook
    Application.ScreenUpdating = True
    
    MsgBox "Da xuat file Excel thanh cong tai:" & vbCrLf & filePath, vbInformation, "Thong Bao"
    Workbooks.Open filePath
    On Error GoTo 0
End Sub

' =========================================================================
' HÀM PARSE NGÀY CHU?N VI?T NAM (ÉP ÐÚNG Ð?NH D?NG dd/mm/yyyy)
' =========================================================================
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
        Dim tempDate As Date
        tempDate = CDate(varInput)
        ParseVNDate = DateSerial(Year(tempDate), Month(tempDate), Day(tempDate))
        Exit Function
    End If
    
    ParseVNDate = DateValue(txtDate)
    If Err.Number <> 0 Then ParseVNDate = Date
    On Error GoTo 0
End Function
