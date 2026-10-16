Attribute VB_Name = "frmChinhSuaTonKho"
Attribute VB_Base = "0{D5574A43-55C8-47E1-BE80-490F2839E79F}{AB0301E7-231B-43C5-87F4-FE420E3BCB23}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
' =========================================================================
' CODE HOÀN CH?NH FORM CH?NH S?A T?N KHO (frmChinhSuaTonKho)
' ÐÃ TÍCH H?P ÐU?NG D?N XU?T FILE C?U HÌNH T? Ð?NG
' =========================================================================

Private editingRowSheet As Long ' Luu dòng dang ch?n ch?nh s?a trên Sheet TonKho

' -------------------------------------------------------------------------
' 1. KH?I T?O FORM VÀ T? Ð?NG DÃN FULL C?T B?NG LISTBOX
' -------------------------------------------------------------------------
Private Sub UserForm_Initialize()
    Dim lstW As Double
    lstW = Me.lstLichSu.Width - 12
    If lstW < 300 Then lstW = 500
    
    With Me.lstLichSu
        .ColumnCount = 3
        .ColumnWidths = CLng(lstW * 0.12) & ";" & CLng(lstW * 0.58) & ";" & CLng(lstW * 0.3)
    End With
    
    Me.txtNgayThang.Text = Format(Date, "dd/mm/yyyy")
    editingRowSheet = 0
    Me.btnThemMoi.Caption = "Th" & ChrW(234) & "m m" & ChrW(7899) & "i"
    
    Call LoadLichSuTonKho
End Sub

' -------------------------------------------------------------------------
' 2. S? KI?N M? B?NG L?CH CH?N NGÀY CHU?N dd/mm/yyyy
' -------------------------------------------------------------------------
Private Sub txtNgayThang_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    On Error Resume Next
    Set frmCalendar.TargetTextBox = Me.txtNgayThang
    frmCalendar.Show
    On Error GoTo 0
End Sub

' -------------------------------------------------------------------------
' 3. N?P D? LI?U L?CH S? VÀ S?P X?P NGÀY M?I NH?T LÊN Ð?U
' -------------------------------------------------------------------------
Public Sub LoadLichSuTonKho()
    On Error Resume Next
    Dim wsTK As Worksheet
    Dim lastR As Long, r As Long, i As Long, j As Long, k As Long
    Dim sumNhap As Double, valSo As Double
    Dim strHeaderCol2 As String
    
    Set wsTK = GetSheetTonKho()
    lastR = wsTK.Cells(wsTK.Rows.Count, "B").End(xlUp).Row
    
    strHeaderCol2 = "Nh" & ChrW(7853) & "p c" & ChrW(226) & "y gi" & ChrW(7889) & "ng (Thi" & ChrW(234) & "n)"
    
    Dim headerArr(0 To 0, 0 To 2) As Variant
    headerArr(0, 0) = "STT"
    headerArr(0, 1) = strHeaderCol2
    headerArr(0, 2) = "Ng" & ChrW(224) & "y th" & ChrW(225) & "ng"
    
    Me.lstLichSu.Clear
    
    If lastR < 2 Then
        Me.lstLichSu.List = headerArr
        Me.txtTongTonKho.Text = "0"
        Exit Sub
    End If
    
    Dim countData As Long
    countData = lastR - 1
    
    Dim tempArr() As Variant
    ReDim tempArr(1 To countData, 1 To 5)
    
    sumNhap = 0
    Dim idx As Long
    idx = 0
    For r = 2 To lastR
        idx = idx + 1
        valSo = val(wsTK.Cells(r, 2).Value)
        sumNhap = sumNhap + valSo
        
        tempArr(idx, 1) = valSo
        tempArr(idx, 2) = ParseVNDateLocal(wsTK.Cells(r, 3).Value)
        tempArr(idx, 3) = r
        
        If valSo = Int(valSo) Then
            tempArr(idx, 4) = Format(valSo, "0")
        Else
            tempArr(idx, 4) = Format(valSo, "0.##")
        End If
        
        tempArr(idx, 5) = Format(tempArr(idx, 2), "dd/mm/yyyy")
    Next r
    
    ' S?p x?p ngày m?i nh?t lên d?u
    Dim tempVal As Variant
    For i = 1 To countData - 1
        For j = i + 1 To countData
            If CDate(tempArr(i, 2)) < CDate(tempArr(j, 2)) Then
                For k = 1 To 5
                    tempVal = tempArr(i, k)
                    tempArr(i, k) = tempArr(j, k)
                    tempArr(j, k) = tempVal
                Next k
            End If
        Next j
    Next i
    
    Dim listArr() As Variant
    ReDim listArr(0 To countData, 0 To 3)
    
    listArr(0, 0) = "STT"
    listArr(0, 1) = strHeaderCol2
    listArr(0, 2) = "Ng" & ChrW(224) & "y th" & ChrW(225) & "ng"
    
    For i = 1 To countData
        listArr(i, 0) = i
        listArr(i, 1) = tempArr(i, 4)
        listArr(i, 2) = tempArr(i, 5)
        listArr(i, 3) = tempArr(i, 3)
    Next i
    
    Me.lstLichSu.List = listArr
    
    If sumNhap = Int(sumNhap) Then
        Me.txtTongTonKho.Text = Format(sumNhap, "0")
    Else
        Me.txtTongTonKho.Text = Format(sumNhap, "0.##")
    End If
    On Error GoTo 0
End Sub

' -------------------------------------------------------------------------
' 4. NH?P ÐÚP D? LI?U Ð? Ð?Y LÊN Ô NH?P VÀ Ð?I NÚT THÀNH C?P NH?T
' -------------------------------------------------------------------------
Private Sub lstLichSu_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    On Error Resume Next
    Dim selIdx As Long
    selIdx = Me.lstLichSu.ListIndex
    
    If selIdx <= 0 Then Exit Sub
    
    editingRowSheet = CLng(Me.lstLichSu.List(selIdx, 3))
    Me.txtNhapCayMoi.Text = Me.lstLichSu.List(selIdx, 1)
    Me.txtNgayThang.Text = Me.lstLichSu.List(selIdx, 2)
    
    Me.btnThemMoi.Caption = "C" & ChrW(7853) & "p nh" & ChrW(7853) & "t"
    On Error GoTo 0
End Sub

' -------------------------------------------------------------------------
' 5. NÚT THÊM M?I / C?P NH?T / XÓA DÒNG N?U NH?P 0
' -------------------------------------------------------------------------
Private Sub btnThemMoi_Click()
    On Error Resume Next
    Dim wsTK As Worksheet
    Dim valNhap As Double, strNgay As String
    Dim lastR As Long
    
    valNhap = val(Replace(Me.txtNhapCayMoi.Text, ",", "."))
    strNgay = Format(ParseVNDateLocal(Me.txtNgayThang.Text), "dd/mm/yyyy")
    
    Set wsTK = GetSheetTonKho()
    
    If editingRowSheet >= 2 Then
        If valNhap <= 0 Then
            wsTK.Rows(editingRowSheet).Delete Shift:=xlUp
            MsgBox "Da xoa dong du lieu ton kho!", vbInformation, "Thong Bao"
        Else
            wsTK.Cells(editingRowSheet, 2).Value = valNhap
            wsTK.Cells(editingRowSheet, 3).NumberFormat = "@"
            wsTK.Cells(editingRowSheet, 3).Value = "'" & strNgay
            MsgBox "Da cap nhat du lieu ton kho thanh cong!", vbInformation, "Thong Bao"
        End If
        
        editingRowSheet = 0
        Me.btnThemMoi.Caption = "Th" & ChrW(234) & "m m" & ChrW(7899) & "i"
    Else
        If valNhap <= 0 Then
            MsgBox "Vui long nhap so luong cay hop le (> 0)!", vbExclamation, "Thong Bao"
            Exit Sub
        End If
        
        lastR = wsTK.Cells(wsTK.Rows.Count, "B").End(xlUp).Row + 1
        wsTK.Cells(lastR, 1).Value = lastR - 1
        wsTK.Cells(lastR, 2).Value = valNhap
        wsTK.Cells(lastR, 3).NumberFormat = "@"
        wsTK.Cells(lastR, 3).Value = "'" & strNgay
        MsgBox "Da them moi cay ton kho thanh cong!", vbInformation, "Thong Bao"
    End If
    
    Me.txtNhapCayMoi.Text = ""
    Me.txtNgayThang.Text = Format(Date, "dd/mm/yyyy")
    
    Call LoadLichSuTonKho
    On Error GoTo 0
End Sub

' -------------------------------------------------------------------------
' 6. NÚT XU?T FILE EXCEL - T? Ð?NG GHI THEO C?U HÌNH "PDFExportPath"
' -------------------------------------------------------------------------
Private Sub btnXuatFile_Click()
    On Error Resume Next
    Dim wbNew As Workbook, wsNew As Worksheet
    Dim r As Long, C As Long
    Dim startRowExcel As Long, lastRowExcel As Long
    Dim cellVal As String
    Dim exportFolder As String, filePath As String
    
    If Me.lstLichSu.ListCount <= 1 Then
        MsgBox "Khong co du lieu de xuat file!", vbExclamation, "Thong Bao"
        Exit Sub
    End If
    
    ' Ð?c du?ng d?n t? Name Range c?u hình
    On Error Resume Next
    exportFolder = ThisWorkbook.Names("PDFExportPath").RefersTo
    exportFolder = Replace(exportFolder, "=", "")
    exportFolder = Replace(exportFolder, """", "")
    On Error GoTo 0
    
    ' N?u chua c?u hình thì m?c d?nh luu t?i folder file g?c
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    If exportFolder = "" Or Not fso.FolderExists(exportFolder) Then
        exportFolder = ThisWorkbook.Path
    End If
    If Right(exportFolder, 1) <> "\" Then exportFolder = exportFolder & "\"
    
    Application.ScreenUpdating = False
    Set wbNew = Workbooks.Add(xlWBATWorksheet)
    Set wsNew = wbNew.Sheets(1)
    wsNew.name = "LichSu_TonKho"
    wsNew.Cells.Font.name = "Arial"
    
    ' Tiêu d?
    wsNew.Cells(1, 1).Value = "BÁO CÁO L?CH S? NH?P CÂY T?N KHO"
    wsNew.Cells(1, 1).Font.Bold = True: wsNew.Cells(1, 1).Font.Size = 14
    
    wsNew.Cells(3, 1).Value = "STT"
    wsNew.Cells(3, 2).Value = "Nh?p cây gi?ng (Thiên)"
    wsNew.Cells(3, 3).Value = "Ngày tháng"
    wsNew.Range("A3:C3").Font.Bold = True
    wsNew.Range("A3:C3").Interior.Color = RGB(220, 230, 241)
    
    ' Ghi d? li?u
    Dim outR As Long
    outR = 4
    For r = 1 To Me.lstLichSu.ListCount - 1
        wsNew.Cells(outR, 1).Value = r
        wsNew.Cells(outR, 2).Value = val(Replace(Me.lstLichSu.List(r, 1), ",", "."))
        wsNew.Cells(outR, 2).NumberFormat = "0.##"
        wsNew.Cells(outR, 3).NumberFormat = "@"
        wsNew.Cells(outR, 3).Value = "'" & Me.lstLichSu.List(r, 2)
        outR = outR + 1
    Next r
    
    ' Ð?nh d?ng
    With wsNew.Range(wsNew.Cells(3, 1), wsNew.Cells(outR - 1, 3)).Borders
        .LineStyle = xlContinuous: .Weight = xlThin: .Color = RGB(150, 150, 150)
    End With
    wsNew.Columns("A:C").AutoFit
    
    filePath = exportFolder & "LichSuTonKho_" & Format(Now, "ddmmyy_hhmmss") & ".xlsx"
    wbNew.SaveAs fileName:=filePath, FileFormat:=xlOpenXMLWorkbook
    
    Application.ScreenUpdating = True
    MsgBox "Da xuat file Excel thanh cong tai:" & vbCrLf & filePath, vbInformation, "Thong Bao"
    On Error GoTo 0
End Sub

' -------------------------------------------------------------------------
' 7. NÚT THOÁT
' -------------------------------------------------------------------------
Private Sub btnDong_Click()
    Unload Me
End Sub

' -------------------------------------------------------------------------
' 8. HÀM H? TR?
' -------------------------------------------------------------------------
Private Function GetSheetTonKho() As Worksheet
    On Error Resume Next
    Set GetSheetTonKho = ThisWorkbook.Sheets("TonKho")
    If GetSheetTonKho Is Nothing Then
        Set GetSheetTonKho = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
        GetSheetTonKho.name = "TonKho"
        GetSheetTonKho.Range("A1:C1").Value = Array("STT", "SoLuong", "NgayThang")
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
