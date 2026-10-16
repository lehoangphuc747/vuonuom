Attribute VB_Name = "frmVatTu"
Attribute VB_Base = "0{029C513E-3409-486F-97DD-ABCB27696F7D}{3CF2435C-5DD3-4591-B756-8D177EDB9503}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
' =========================================================================
' CODE HOÀN CH?NH FORM V?T TU (frmVatTu)
' TÍCH H?P COMBOBOX D?I MUI TÊN X? V?T TU + T? Ð?NG ÐI?N ÐON GIÁ & ÐVT
' =========================================================================

Private editingRowSheet As Long ' Luu dòng dang ch?n s?a trên Sheet VatTu_Data

' -------------------------------------------------------------------------
' 1. KH?I T?O FORM VÀ Ð?NH D?NG B?NG FULL MÀN HÌNH
' -------------------------------------------------------------------------
Private Sub UserForm_Initialize()
    Dim lstW As Double
    lstW = Me.lstVatTu.Width - 15
    If lstW < 400 Then lstW = 600
    
    With Me.lstVatTu
        .ColumnCount = 8
        .ColumnWidths = CLng(lstW * 0.06) & ";" & CLng(lstW * 0.12) & ";" & CLng(lstW * 0.22) & ";" & _
                        CLng(lstW * 0.13) & ";" & CLng(lstW * 0.08) & ";" & CLng(lstW * 0.1) & ";" & _
                        CLng(lstW * 0.15) & ";" & CLng(lstW * 0.14)
    End With
    
    Me.txtNgayThang.Text = Format(Date, "dd/mm/yyyy")
    editingRowSheet = 0
    Me.btnThemMoi.Caption = "Th" & ChrW(234) & "m m" & ChrW(7899) & "i"
    
    Call LoadDataVatTu
End Sub

' -------------------------------------------------------------------------
' 2. M? B?NG L?CH CH?N NGÀY CHU?N dd/mm/yyyy
' -------------------------------------------------------------------------
Private Sub txtNgayThang_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    On Error Resume Next
    Set frmCalendar.TargetTextBox = Me.txtNgayThang
    frmCalendar.Show
    On Error GoTo 0
End Sub

' -------------------------------------------------------------------------
' 3. S? KI?N CH?N V?T TU T? COMBOBOX -> T? Ð?NG ÐI?N ÐON GIÁ & ÐVT M?I NH?T
' -------------------------------------------------------------------------
Private Sub cboTenVatTu_Change()
    On Error Resume Next
    Dim wsVT As Worksheet
    Dim lastR As Long, r As Long
    Dim selectVT As String
    Dim dgVal As Double
    
    selectVT = Trim(Me.cboTenVatTu.Text)
    If selectVT = "" Or editingRowSheet > 0 Then Exit Sub
    
    Set wsVT = GetOrCreateSheetVatTu()
    lastR = wsVT.Cells(wsVT.Rows.Count, "C").End(xlUp).Row
    
    ' Dò t? du?i lên d? l?y Ðon giá & ÐVT c?a l?n nh?p g?n nh?t
    For r = lastR To 2 Step -1
        If UCase(Trim(wsVT.Cells(r, 3).Value)) = UCase(selectVT) Then
            dgVal = ParseVNNumber(wsVT.Cells(r, 4).Value)
            If dgVal > 0 Then Me.txtDonGia.Text = Format(dgVal, "#,##0")
            Me.txtDVT.Text = wsVT.Cells(r, 5).Value
            Exit For
        End If
    Next r
    On Error GoTo 0
End Sub

' -------------------------------------------------------------------------
' 4. Ð?NH D?NG D?U PH?Y D? NHÌN KHI NH?P ÐON GIÁ & S? LU?NG
' -------------------------------------------------------------------------
Private Sub txtDonGia_AfterUpdate()
    On Error Resume Next
    Dim v As Double
    v = ParseVNNumber(Me.txtDonGia.Text)
    If v > 0 Then Me.txtDonGia.Text = Format(v, "#,##0")
    On Error GoTo 0
End Sub

Private Sub txtSoLuong_AfterUpdate()
    On Error Resume Next
    Dim v As Double
    v = ParseVNNumber(Me.txtSoLuong.Text)
    If v > 0 Then
        If v = Int(v) Then
            Me.txtSoLuong.Text = Format(v, "0")
        Else
            Me.txtSoLuong.Text = Format(v, "0.##")
        End If
    End If
    On Error GoTo 0
End Sub

' -------------------------------------------------------------------------
' 5. N?P D? LI?U T? SHEET 'VatTu_Data' VÀ N?P DANH SÁCH VÀO COMBOBOX
' -------------------------------------------------------------------------
Public Sub LoadDataVatTu()
    On Error Resume Next
    Dim wsVT As Worksheet
    Dim lastR As Long, r As Long, i As Long, j As Long, k As Long
    Dim tongTien As Double, thanhTienRow As Double
    Dim dgVal As Double, slVal As Double
    Dim dictVT As Object, vtName As String
    
    Set wsVT = GetOrCreateSheetVatTu()
    lastR = wsVT.Cells(wsVT.Rows.Count, "C").End(xlUp).Row
    
    Set dictVT = CreateObject("Scripting.Dictionary")
    
    Dim headerArr(0 To 0, 0 To 7) As Variant
    headerArr(0, 0) = "STT"
    headerArr(0, 1) = "Ng" & ChrW(224) & "y th" & ChrW(7845) & "ng"
    headerArr(0, 2) = "V" & ChrW(7853) & "t t" & ChrW(432)
    headerArr(0, 3) = " " & ChrW(272) & "on gi" & ChrW(225)
    headerArr(0, 4) = " " & ChrW(272) & "VT"
    headerArr(0, 5) = "S" & ChrW(7889) & " l" & ChrW(432) & ChrW(7907) & "ng"
    headerArr(0, 6) = "Th" & ChrW(224) & "nh ti" & ChrW(7873) & "n"
    headerArr(0, 7) = "Ghi ch" & ChrW(250)
    
    Me.lstVatTu.Clear
    Me.cboTenVatTu.Clear
    
    If lastR < 2 Then
        Me.lstVatTu.List = headerArr
        Me.txtTongTienVatTu.Text = "0 VNÐ"
        Exit Sub
    End If
    
    Dim countData As Long
    countData = lastR - 1
    
    Dim tempArr() As Variant
    ReDim tempArr(1 To countData, 1 To 10)
    
    tongTien = 0
    Dim idx As Long
    idx = 0
    For r = 2 To lastR
        vtName = Trim(wsVT.Cells(r, 3).Value)
        If vtName <> "" Then
            idx = idx + 1
            
            If Not dictVT.exists(vtName) Then dictVT.Add vtName, 1
            
            dgVal = ParseVNNumber(wsVT.Cells(r, 4).Value)
            slVal = ParseVNNumber(wsVT.Cells(r, 6).Value)
            thanhTienRow = ParseVNNumber(wsVT.Cells(r, 7).Value)
            
            If thanhTienRow = 0 And (dgVal > 0 Or slVal > 0) Then thanhTienRow = dgVal * slVal
            tongTien = tongTien + thanhTienRow
            
            tempArr(idx, 1) = ParseVNDateLocal(wsVT.Cells(r, 2).Value)
            tempArr(idx, 2) = Format(tempArr(idx, 1), "dd/mm/yyyy")
            tempArr(idx, 3) = vtName
            tempArr(idx, 4) = Format(dgVal, "#,##0")
            tempArr(idx, 5) = wsVT.Cells(r, 5).Value
            
            If slVal = Int(slVal) Then
                tempArr(idx, 6) = Format(slVal, "0")
            Else
                tempArr(idx, 6) = Format(slVal, "0.##")
            End If
            
            tempArr(idx, 7) = Format(thanhTienRow, "#,##0")
            tempArr(idx, 8) = wsVT.Cells(r, 8).Value
            tempArr(idx, 9) = r
        End If
    Next r
    
    Dim keyVT As Variant
    For Each keyVT In dictVT.Keys
        Me.cboTenVatTu.AddItem keyVT
    Next keyVT
    
    If idx = 0 Then
        Me.lstVatTu.List = headerArr
        Me.txtTongTienVatTu.Text = "0 VNÐ"
        Exit Sub
    End If
    
    Dim tempVal As Variant
    For i = 1 To idx - 1
        For j = i + 1 To idx
            If CDate(tempArr(i, 1)) < CDate(tempArr(j, 1)) Then
                For k = 1 To 9
                    tempVal = tempArr(i, k)
                    tempArr(i, k) = tempArr(j, k)
                    tempArr(j, k) = tempVal
                Next k
            End If
        Next j
    Next i
    
    Dim listArr() As Variant
    ReDim listArr(0 To idx, 0 To 8)
    
    listArr(0, 0) = "STT"
    listArr(0, 1) = "Ng" & ChrW(224) & "y th" & ChrW(7845) & "ng"
    listArr(0, 2) = "V" & ChrW(7853) & "t t" & ChrW(432)
    listArr(0, 3) = " " & ChrW(272) & "on gi" & ChrW(225)
    listArr(0, 4) = " " & ChrW(272) & "VT"
    listArr(0, 5) = "S" & ChrW(7889) & " l" & ChrW(432) & ChrW(7907) & "ng"
    listArr(0, 6) = "Th" & ChrW(224) & "nh ti" & ChrW(7873) & "n"
    listArr(0, 7) = "Ghi ch" & ChrW(250)
    listArr(0, 8) = ""
    
    For i = 1 To idx
        listArr(i, 0) = i
        listArr(i, 1) = tempArr(i, 2)
        listArr(i, 2) = tempArr(i, 3)
        listArr(i, 3) = tempArr(i, 4)
        listArr(i, 4) = tempArr(i, 5)
        listArr(i, 5) = tempArr(i, 6)
        listArr(i, 6) = tempArr(i, 7)
        listArr(i, 7) = tempArr(i, 8)
        listArr(i, 8) = tempArr(i, 9)
    Next i
    
    Me.lstVatTu.Clear
    Me.lstVatTu.List = listArr
    
    Me.txtTongTienVatTu.Text = Format(tongTien, "#,##0") & " VNÐ"
    On Error GoTo 0
End Sub

' -------------------------------------------------------------------------
' 6. NH?P ÐÚP Ð?Y D? LI?U LÊN Ð? S?A
' -------------------------------------------------------------------------
Private Sub lstVatTu_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    On Error Resume Next
    Dim selIdx As Long
    selIdx = Me.lstVatTu.ListIndex
    
    If selIdx <= 0 Then Exit Sub
    
    editingRowSheet = CLng(Me.lstVatTu.List(selIdx, 8))
    
    Me.txtNgayThang.Text = Me.lstVatTu.List(selIdx, 1)
    Me.cboTenVatTu.Text = Me.lstVatTu.List(selIdx, 2)
    Me.txtDonGia.Text = Me.lstVatTu.List(selIdx, 3)
    Me.txtDVT.Text = Me.lstVatTu.List(selIdx, 4)
    Me.txtSoLuong.Text = Me.lstVatTu.List(selIdx, 5)
    Me.txtGhiChu.Text = Me.lstVatTu.List(selIdx, 7)
    
    Me.btnThemMoi.Caption = "C" & ChrW(7853) & "p nh" & ChrW(7853) & "t"
    On Error GoTo 0
End Sub

' -------------------------------------------------------------------------
' 7. NÚT THÊM M?I / C?P NH?T / XÓA B? N?U NH?P B?NG 0
' -------------------------------------------------------------------------
Private Sub btnThemMoi_Click()
    On Error Resume Next
    Dim wsVT As Worksheet
    Dim valSL As Double, valDG As Double, valThanhTien As Double
    Dim strTenVT As String, strDVT As String, strNgay As String, strGhiChu As String
    Dim lastR As Long
    
    strTenVT = Trim(Me.cboTenVatTu.Text)
    strDVT = Trim(Me.txtDVT.Text)
    strGhiChu = Trim(Me.txtGhiChu.Text)
    strNgay = Format(ParseVNDateLocal(Me.txtNgayThang.Text), "dd/mm/yyyy")
    
    valSL = ParseVNNumber(Me.txtSoLuong.Text)
    valDG = ParseVNNumber(Me.txtDonGia.Text)
    valThanhTien = valSL * valDG
    
    Set wsVT = GetOrCreateSheetVatTu()
    
    If editingRowSheet >= 2 Then
        If valSL <= 0 And valDG <= 0 Then
            wsVT.Rows(editingRowSheet).Delete Shift:=xlUp
            MsgBox "Da xoa dong du lieu vat tu!", vbInformation, "Thong Bao"
        Else
            wsVT.Cells(editingRowSheet, 1).Value = editingRowSheet - 1
            wsVT.Cells(editingRowSheet, 2).NumberFormat = "@"
            wsVT.Cells(editingRowSheet, 2).Value = "'" & strNgay
            wsVT.Cells(editingRowSheet, 3).Value = strTenVT
            wsVT.Cells(editingRowSheet, 4).Value = valDG
            wsVT.Cells(editingRowSheet, 5).Value = strDVT
            wsVT.Cells(editingRowSheet, 6).Value = valSL
            wsVT.Cells(editingRowSheet, 7).Value = valThanhTien
            wsVT.Cells(editingRowSheet, 8).Value = strGhiChu
            
            MsgBox "Da cap nhat vat tu thanh cong!", vbInformation, "Thong Bao"
        End If
        
        editingRowSheet = 0
        Me.btnThemMoi.Caption = "Th" & ChrW(234) & "m m" & ChrW(7899) & "i"
    Else
        If strTenVT = "" Then
            MsgBox "Vui long nhap ten vat tu!", vbExclamation, "Thong Bao"
            Exit Sub
        End If
        
        If valSL <= 0 And valDG <= 0 Then
            MsgBox "Vui long nhap So luong hoac Don gia hop le (> 0)!", vbExclamation, "Thong Bao"
            Exit Sub
        End If
        
        lastR = wsVT.Cells(wsVT.Rows.Count, "C").End(xlUp).Row + 1
        If lastR < 2 Then lastR = 2
        
        wsVT.Cells(lastR, 1).Value = lastR - 1
        wsVT.Cells(lastR, 2).NumberFormat = "@"
        wsVT.Cells(lastR, 2).Value = "'" & strNgay
        wsVT.Cells(lastR, 3).Value = strTenVT
        wsVT.Cells(lastR, 4).Value = valDG
        wsVT.Cells(lastR, 5).Value = strDVT
        wsVT.Cells(lastR, 6).Value = valSL
        wsVT.Cells(lastR, 7).Value = valThanhTien
        wsVT.Cells(lastR, 8).Value = strGhiChu
        
        MsgBox "Da them moi vat tu thanh cong!", vbInformation, "Thong Bao"
    End If
    
    Me.cboTenVatTu.Text = ""
    Me.txtDonGia.Text = ""
    Me.txtDVT.Text = ""
    Me.txtSoLuong.Text = ""
    Me.txtGhiChu.Text = ""
    Me.txtNgayThang.Text = Format(Date, "dd/mm/yyyy")
    ThisWorkbook.Save
    Call LoadDataVatTu
    On Error GoTo 0
End Sub

' -------------------------------------------------------------------------
' 8. NÚT XU?T EXCEL (ÐÃ C?P NH?T ÐÚNG THU M?C C?U HÌNH PDFExportPath)
' -------------------------------------------------------------------------
Private Sub btnXuatExcel_Click()
    On Error Resume Next
    Dim wbNew As Workbook, wsNew As Worksheet
    Dim r As Long, outR As Long
    Dim filePath As String, folderPath As String
    
    If Me.lstVatTu.ListCount <= 1 Then
        MsgBox "Khong co du lieu vat tu de xuat file!", vbExclamation, "Thong Bao"
        Exit Sub
    End If
    
    ' Ð?C ÐU?NG D?N T? C?U HÌNH (NAME RANGE: PDFExportPath)
    folderPath = Replace(Replace(ThisWorkbook.Names("PDFExportPath").RefersTo, "=", ""), """", "")
    Dim fso As Object: Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(folderPath) Then folderPath = ThisWorkbook.Path
    If Right(folderPath, 1) <> "\" Then folderPath = folderPath & "\"
    
    Set wbNew = Workbooks.Add(xlWBATWorksheet)
    Set wsNew = wbNew.Sheets(1)
    wsNew.name = "BaoCao_VatTu"
    wsNew.Cells.Font.name = "Arial"
    
    wsNew.Cells(1, 1).Value = "B" & ChrW(193) & "O C" & ChrW(193) & "O QU" & ChrW(7842) & "N L" & ChrW(221) & " V" & ChrW(7853) & "T T" & ChrW(432)
    wsNew.Cells(1, 1).Font.Bold = True: wsNew.Cells(1, 1).Font.Size = 14
    wsNew.Cells(2, 1).Value = "Th" & ChrW(7901) & "i gian xu" & ChrW(7845) & "t: " & Format(Now, "dd/mm/yyyy hh:mm:ss")
    wsNew.Cells(2, 1).Font.Italic = True
    
    wsNew.Cells(4, 1).Value = "STT"
    wsNew.Cells(4, 2).Value = "Ng" & ChrW(224) & "y th" & ChrW(7845) & "ng"
    wsNew.Cells(4, 3).Value = "V" & ChrW(7853) & "t t" & ChrW(432)
    wsNew.Cells(4, 4).Value = " " & ChrW(272) & "on gi" & ChrW(225)
    wsNew.Cells(4, 5).Value = " " & ChrW(272) & "VT"
    wsNew.Cells(4, 6).Value = "S" & ChrW(7889) & " l" & ChrW(432) & ChrW(7907) & "ng"
    wsNew.Cells(4, 7).Value = "Th" & ChrW(224) & "nh ti" & ChrW(7873) & "n"
    wsNew.Cells(4, 8).Value = "Ghi ch" & ChrW(250)
    
    wsNew.Range("A4:H4").Font.Bold = True
    wsNew.Range("A4:H4").Interior.Color = RGB(220, 230, 241)
    wsNew.Range("A4:H4").HorizontalAlignment = xlCenter
    
    outR = 5
    For r = 1 To Me.lstVatTu.ListCount - 1
        wsNew.Cells(outR, 1).Value = r
        wsNew.Cells(outR, 1).HorizontalAlignment = xlCenter
        
        wsNew.Cells(outR, 2).NumberFormat = "@"
        wsNew.Cells(outR, 2).Value = "'" & Me.lstVatTu.List(r, 1)
        wsNew.Cells(outR, 2).HorizontalAlignment = xlCenter
        
        wsNew.Cells(outR, 3).Value = Me.lstVatTu.List(r, 2)
        
        wsNew.Cells(outR, 4).Value = ParseVNNumber(Me.lstVatTu.List(r, 3))
        wsNew.Cells(outR, 4).NumberFormat = "#,##0"
        
        wsNew.Cells(outR, 5).Value = Me.lstVatTu.List(r, 4)
        wsNew.Cells(outR, 5).HorizontalAlignment = xlCenter
        
        wsNew.Cells(outR, 6).Value = ParseVNNumber(Me.lstVatTu.List(r, 5))
        wsNew.Cells(outR, 6).NumberFormat = "0.##"
        
        wsNew.Cells(outR, 7).Value = ParseVNNumber(Me.lstVatTu.List(r, 6))
        wsNew.Cells(outR, 7).NumberFormat = "#,##0"
        
        wsNew.Cells(outR, 8).Value = Me.lstVatTu.List(r, 7)
        
        outR = outR + 1
    Next r
    
    wsNew.Cells(outR, 1).Value = "T" & ChrW(7893) & "NG C" & ChrW(7893) & "NG"
    wsNew.Cells(outR, 1).Font.Bold = True
    wsNew.Range(wsNew.Cells(outR, 1), wsNew.Cells(outR, 6)).Merge
    wsNew.Range(wsNew.Cells(outR, 1), wsNew.Cells(outR, 6)).HorizontalAlignment = xlCenter
    
    wsNew.Cells(outR, 7).Formula = "=SUM(G5:G" & (outR - 1) & ")"
    wsNew.Cells(outR, 7).Font.Bold = True
    wsNew.Cells(outR, 7).NumberFormat = "#,##0"
    
    wsNew.Range(wsNew.Cells(outR, 1), wsNew.Cells(outR, 8)).Interior.Color = RGB(255, 242, 204)
    
    With wsNew.Range(wsNew.Cells(4, 1), wsNew.Cells(outR, 8)).Borders
        .LineStyle = xlContinuous
        .Weight = xlThin
        .Color = RGB(150, 150, 150)
    End With
    
    wsNew.Columns("B:G").AutoFit
    wsNew.Columns("A").ColumnWidth = 8
    wsNew.Columns("H").ColumnWidth = 30
    
    filePath = folderPath & "BaoCao_VatTu_" & Format(Now, "ddmmyy_hhmmss") & ".xlsx"
    
    wbNew.SaveAs fileName:=filePath, FileFormat:=xlOpenXMLWorkbook
    MsgBox "Da xuat file Excel thanh cong tai:" & vbCrLf & filePath, vbInformation, "Thong Bao"
    Workbooks.Open filePath
    On Error GoTo 0
End Sub

' -------------------------------------------------------------------------
' 9. NÚT ÐÓNG FORM
' -------------------------------------------------------------------------
Private Sub btnDong_Click()
    Unload Me
End Sub

' -------------------------------------------------------------------------
' 10. HÀM TR? GIÚP BÓC TÁCH CHU?I S? & NGÀY THÁNG
' -------------------------------------------------------------------------
Private Function ParseVNNumber(ByVal valInput As Variant) As Double
    Dim strVal As String
    On Error Resume Next
    strVal = Trim(CStr(valInput))
    strVal = Replace(strVal, ",", "")
    strVal = Replace(strVal, ".", "")
    strVal = Replace(strVal, " ", "")
    ParseVNNumber = val(strVal)
    On Error GoTo 0
End Function

Private Function GetOrCreateSheetVatTu() As Worksheet
    On Error Resume Next
    Set GetOrCreateSheetVatTu = ThisWorkbook.Sheets("VatTu_Data")
    
    If GetOrCreateSheetVatTu Is Nothing Then
        Set GetOrCreateSheetVatTu = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
        GetOrCreateSheetVatTu.name = "VatTu_Data"
        GetOrCreateSheetVatTu.Range("A1:H1").Value = Array("STT", "NgayThang", "TenVatTu", "DonGia", "DVT", "SoLuong", "ThanhTien", "GhiChu")
        GetOrCreateSheetVatTu.Range("A1:H1").Font.Bold = True
    End If
    On Error GoTo 0
End Function

Private Function ParseVNDateLocal(ByVal txtInput As Variant) As Date
    Dim s() As String, txtStr As String
    Dim d As Integer, M As Integer, Y As Integer
    On Error Resume Next
    If VarType(txtInput) = vbDate Then ParseVNDateLocal = CDate(txtInput): Exit Function
    txtStr = Trim(CStr(txtInput))
    If InStr(txtStr, "/") > 0 Then
        s = Split(txtStr, "/")
        If UBound(s) = 2 Then
            d = val(s(0)): M = val(s(1)): Y = val(s(2))
            If d > 0 And M > 0 And Y > 0 Then ParseVNDateLocal = DateSerial(Y, M, d): Exit Function
        End If
    End If
    If IsDate(txtInput) Then ParseVNDateLocal = CDate(txtInput) Else ParseVNDateLocal = Date
    On Error GoTo 0
End Function

