Attribute VB_Name = "frmDonVi"
Attribute VB_Base = "0{59F8FE38-1829-4FB0-A28D-AD6AA96F4619}{F3939D9C-16F4-40D2-A0A9-B2D2599270E9}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
' =========================================================================
' CODE HOÀN CH?NH FORM QU?N LÝ CÔNG ÐON V? (frmDonVi)
' ÐÃ FIX L?I PHÔNG CH? & Ð?NG B? XU?T EXCEL
' =========================================================================

Private Sub UserForm_Initialize()
    With Me.lstDonVi
        .ColumnCount = 5
        .ColumnWidths = "90;210;130;185;180"
    End With
    
    Me.txtTuNgay.Text = "01/" & Format(Date, "mm/yyyy")
    Me.txtDenNgay.Text = Format(Date, "dd/mm/yyyy")
    
    Call LoadDataDonVi(False)
End Sub

' S? KI?N KÍCH ÐÚP Ð? S?A / XÓA
Private Sub lstDonVi_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    Dim selectedIdx As Long
    Dim targetRowOnSheet As Long
    Dim wsDV As Worksheet
    
    selectedIdx = Me.lstDonVi.ListIndex
    If selectedIdx <= 0 Then Exit Sub
    
    On Error Resume Next
    targetRowOnSheet = CLng(Me.lstDonVi.List(selectedIdx, 5))
    On Error GoTo 0
    
    Set wsDV = GetSheetDonViExact()
    
    If targetRowOnSheet >= 2 And Not wsDV Is Nothing Then
        frmMenuXuLyNhanCong.TargetRow = targetRowOnSheet
        frmMenuXuLyNhanCong.TargetSheet = wsDV.name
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
    Call LoadDataDonVi(True)
End Sub

' KH?I T?O TIÊU Ð? CHU?N UNICODE (DÙNG CHRW Ð? KHÔNG L?I PHÔNG)
Private Sub SetupListBoxHeader()
    Dim headerArr(0 To 0, 0 To 4) As Variant
    headerArr(0, 0) = "Ng" & ChrW(224) & "y th" & ChrW(225) & "ng"
    headerArr(0, 1) = " |  H" & ChrW(7841) & "ng m" & ChrW(7909) & "c ch" & ChrW(237) & "nh"
    headerArr(0, 2) = " |  T" & ChrW(7893) & "ng s" & ChrW(7889) & " ti" & ChrW(7873) & "n"
    headerArr(0, 3) = " |  Tr" & ChrW(7841) & "ng th" & ChrW(225) & "i thanh to" & ChrW(225) & "n"
    headerArr(0, 4) = " |  Ghi ch" & ChrW(250)
    
    Me.lstDonVi.Clear
    Me.lstDonVi.List = headerArr
    
    On Error Resume Next
    Me.txtTongTienDonVi.Text = "0 VNÐ"
    On Error GoTo 0
End Sub

' HÀM LOAD D? LI?U T? SHEET ÐON V? LÊN LISTBOX
Public Sub LoadDataDonVi(ByVal isFilter As Boolean)
    Dim wsDV As Worksheet
    Dim lastRow As Long, r As Long, i As Long, j As Long
    Dim tuNgay As Date, denNgay As Date, ngayRow As Date
    Dim valColA As String
    Dim isMatch As Boolean
    Dim countMatch As Long
    Dim tongTienVal As Double
    
    tongTienVal = 0
    Set wsDV = GetSheetDonViExact()
    
    If wsDV Is Nothing Then
        Call SetupListBoxHeader
        Exit Sub
    End If
    
    lastRow = wsDV.Cells(wsDV.Rows.Count, "A").End(xlUp).Row
    
    If isFilter Then
        tuNgay = ParseVNDate(Me.txtTuNgay.Text)
        denNgay = ParseVNDate(Me.txtDenNgay.Text)
    End If
    
    countMatch = 0
    If lastRow >= 2 Then
        For r = 2 To lastRow
            valColA = UCase(Trim(wsDV.Cells(r, 1).Text))
            If valColA <> "" And InStr(valColA, "NGÀY") = 0 And InStr(valColA, "STT") = 0 Then
                isMatch = False
                If IsDate(wsDV.Cells(r, 1).Value) Then ngayRow = ParseVNDate(wsDV.Cells(r, 1).Value) Else ngayRow = ParseVNDate(wsDV.Cells(r, 1).Text)
                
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
        If isFilter Then MsgBox "Khong tim thay du lieu don vi phu hop!", vbExclamation, "Thong Bao"
        Exit Sub
    End If
    
    Dim tempArr() As Variant
    ReDim tempArr(1 To countMatch, 1 To 7)
    
    Dim idx As Long: idx = 0
    For r = 2 To lastRow
        valColA = UCase(Trim(wsDV.Cells(r, 1).Text))
        If valColA <> "" And InStr(valColA, "NGÀY") = 0 And InStr(valColA, "STT") = 0 Then
            isMatch = False
            If IsDate(wsDV.Cells(r, 1).Value) Then ngayRow = ParseVNDate(wsDV.Cells(r, 1).Value) Else ngayRow = ParseVNDate(wsDV.Cells(r, 1).Text)
            
            If isFilter Then
                If ngayRow >= tuNgay And ngayRow <= denNgay Then isMatch = True
            Else
                isMatch = True
            End If
            
            If isMatch Then
                idx = idx + 1
                If IsDate(wsDV.Cells(r, 1).Value) Then tempArr(idx, 1) = Format(wsDV.Cells(r, 1).Value, "dd/mm/yyyy") Else tempArr(idx, 1) = wsDV.Cells(r, 1).Text
                
                tempArr(idx, 2) = " |  " & wsDV.Cells(r, 2).Value
                tempArr(idx, 3) = " |  " & Format(val(wsDV.Cells(r, 3).Value), "#,##0")
                tempArr(idx, 4) = " |  " & wsDV.Cells(r, 4).Value
                tempArr(idx, 5) = " |  " & wsDV.Cells(r, 5).Value
                tempArr(idx, 6) = ngayRow
                tempArr(idx, 7) = r
                
                tongTienVal = tongTienVal + val(wsDV.Cells(r, 3).Value)
            End If
        End If
    Next r
    
    ' S?p x?p ngày gi?m d?n
    Dim tempVal As Variant, colK As Long
    For i = 1 To countMatch - 1
        For j = i + 1 To countMatch
            If CDate(tempArr(i, 6)) < CDate(tempArr(j, 6)) Then
                For colK = 1 To 7
                    tempVal = tempArr(i, colK): tempArr(i, colK) = tempArr(j, colK): tempArr(j, colK) = tempVal
                Next colK
            End If
        Next j
    Next i
    
    Dim dataArr() As Variant
    ReDim dataArr(0 To countMatch, 0 To 5)
    
    dataArr(0, 0) = "Ng" & ChrW(224) & "y th" & ChrW(225) & "ng"
    dataArr(0, 1) = " |  H" & ChrW(7841) & "ng m" & ChrW(7909) & "c ch" & ChrW(237) & "nh"
    dataArr(0, 2) = " |  T" & ChrW(7893) & "ng s" & ChrW(7889) & " ti" & ChrW(7873) & "n"
    dataArr(0, 3) = " |  Tr" & ChrW(7841) & "ng th" & ChrW(225) & "i thanh to" & ChrW(225) & "n"
    dataArr(0, 4) = " |  Ghi ch" & ChrW(250)
    dataArr(0, 5) = ""
    
    For i = 1 To countMatch
        For j = 1 To 5: dataArr(i, j - 1) = tempArr(i, j): Next j
        dataArr(i, 5) = tempArr(i, 7)
    Next i
    
    Me.lstDonVi.List = dataArr
    Me.txtTongTienDonVi.Text = Format(tongTienVal, "#,##0") & " VNÐ"
End Sub

' NÚT THÊM M?I
Private Sub btnThemMoi_Click()
    frmNhapDonVi.EditRowIndex = 0
    frmNhapDonVi.Show
End Sub

' NÚT XU?T FILE EXCEL - ÐÃ S?A PHÔNG UNICODE & ÐU?NG D?N C?U HÌNH
Private Sub btnXuatFile_Click()
    On Error Resume Next
    Dim wbNew As Workbook, wsNew As Worksheet
    Dim r As Long, C As Long
    Dim exportFolder As String, filePath As String
    
    If Me.lstDonVi.ListCount <= 1 Then
        MsgBox "Khong co du lieu don vi de xuat file!", vbExclamation, "Thong Bao"
        Exit Sub
    End If
    
    ' L?y du?ng d?n t? Name Range "PDFExportPath"
    exportFolder = Replace(Replace(ThisWorkbook.Names("PDFExportPath").RefersTo, "=", ""), """", "")
    If exportFolder = "" Then exportFolder = ThisWorkbook.Path
    If Right(exportFolder, 1) <> "\" Then exportFolder = exportFolder & "\"
    
    Application.ScreenUpdating = False
    Set wbNew = Workbooks.Add(xlWBATWorksheet)
    Set wsNew = wbNew.Sheets(1)
    wsNew.name = "BaoCao_DonVi"
    wsNew.Cells.Font.name = "Arial"
    
    ' Tiêu d? báo cáo
    wsNew.Cells(1, 1).Value = "B" & ChrW(193) & "O C" & ChrW(193) & "O C" & ChrW(212) & "NG Ð" & ChrW(417) & "N V" & ChrW(7880)
    wsNew.Cells(1, 1).Font.Bold = True: wsNew.Cells(1, 1).Font.Size = 14
    
    wsNew.Cells(3, 1).Value = "STT"
    wsNew.Cells(3, 2).Value = "Ng" & ChrW(224) & "y th" & ChrW(225) & "ng"
    wsNew.Cells(3, 3).Value = "H" & ChrW(7841) & "ng m" & ChrW(7909) & "c ch" & ChrW(237) & "nh"
    wsNew.Cells(3, 4).Value = "T" & ChrW(7893) & "ng s" & ChrW(7889) & " ti" & ChrW(7873) & "n"
    wsNew.Cells(3, 5).Value = "Tr" & ChrW(7841) & "ng th" & ChrW(225) & "i thanh to" & ChrW(225) & "n"
    wsNew.Cells(3, 6).Value = "Ghi ch" & ChrW(250)
    wsNew.Range("A3:F3").Font.Bold = True: wsNew.Range("A3:F3").Interior.Color = RGB(220, 230, 241)
    
    Dim outR As Long: outR = 4
    For r = 1 To Me.lstDonVi.ListCount - 1
        wsNew.Cells(outR, 1).Value = r
        wsNew.Cells(outR, 2).Value = "'" & Trim(Replace(Me.lstDonVi.List(r, 0), " | ", ""))
        wsNew.Cells(outR, 3).Value = Trim(Replace(Me.lstDonVi.List(r, 1), " | ", ""))
        wsNew.Cells(outR, 4).Value = val(Replace(Replace(Trim(Replace(Me.lstDonVi.List(r, 2), " | ", "")), ".", ""), ",", ""))
        wsNew.Cells(outR, 4).NumberFormat = "#,##0"
        wsNew.Cells(outR, 5).Value = Trim(Replace(Me.lstDonVi.List(r, 3), " | ", ""))
        wsNew.Cells(outR, 6).Value = Trim(Replace(Me.lstDonVi.List(r, 4), " | ", ""))
        outR = outR + 1
    Next r
    
    wsNew.Columns.AutoFit
    filePath = exportFolder & "BaoCao_DonVi_" & Format(Now, "ddmmyy_hhmmss") & ".xlsx"
    wbNew.SaveAs fileName:=filePath, FileFormat:=xlOpenXMLWorkbook
    
    Application.ScreenUpdating = True
    MsgBox "Ðã xu?t file Excel thành công t?i: " & filePath, vbInformation, "Thông Báo"
    Workbooks.Open filePath
    On Error GoTo 0
End Sub

' --- Hàm h? tr? ---
Private Sub btnDong_Click(): Unload Me: End Sub

Private Function GetSheetDonViExact() As Worksheet
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Sheets
        If InStr(UCase(ws.name), "DON VI") > 0 Or InStr(UCase(ws.name), "ÐON V?") > 0 Then Set GetSheetDonViExact = ws: Exit Function
    Next ws
End Function

Private Function ParseVNDate(ByVal varInput As Variant) As Date
    Dim s() As String, txtStr As String
    txtStr = Replace(Replace(CStr(varInput), " | ", ""), " ", "")
    If InStr(txtStr, "/") > 0 Then
        s = Split(txtStr, "/")
        ParseVNDate = DateSerial(val(s(2)), val(s(1)), val(s(0)))
    Else
        ParseVNDate = CDate(varInput)
    End If
End Function
