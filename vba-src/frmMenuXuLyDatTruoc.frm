Attribute VB_Name = "frmMenuXuLyDatTruoc"
Attribute VB_Base = "0{09EAB425-EF69-4D3F-AB37-FB7873A16E88}{8BBCB8F7-E72C-48FB-9684-BF816A659BCD}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
' =========================================================================
' CODE HOÀN CH?NH FORM MENU X? LÝ Ð?T TRU?C (frmMenuXuLyDatTruoc)
' ÐÃ FIX L?I T? Ð?NG DÒ DÒNG TIÊU Ð? Ð? N?P Ð? SÐT, Ð?A CH? VÀ GI?M GIÁ
' =========================================================================

Public TargetRow As Long         ' V? trí dòng g?c trên Sheet dat truoc
Public TiencocGlobal As Double   ' S? ti?n c?c nh?n du?c

' -------------------------------------------------------------------------
' 1. NÚT S?A Ð?T TRU?C: M? FORM GIAO HÀNG Ð? CH?NH S?A
' -------------------------------------------------------------------------
Private Sub btnSua_Click()
    On Error Resume Next
    If TargetRow <= 0 Then Exit Sub
    
    Dim wsDT As Worksheet
    Set wsDT = ThisWorkbook.Sheets("dat truoc")
    
    ' T? Ð?NG DÒ NGU?C LÊN TRÊN Ð? TÌM ÐÚNG DÒNG TIÊU Ð? (HEADER ROW) C?A ÐON HÀNG
    Dim headerRow As Long
    headerRow = TargetRow
    If Not wsDT Is Nothing Then
        Do While headerRow > 1 And Trim(wsDT.Cells(headerRow, 3).Value) = ""
            headerRow = headerRow - 1
        Loop
    End If
    
    frmGiaoHang.Dang_Sua_Dat_Truoc = True
    frmGiaoHang.TargetRowDatTruoc = headerRow
    
    ' Ð?Y GI?M GIÁ T? C?T J (C?T 10) C?A SHEET "dat truoc" VÀO FORM GIAO HÀNG
    If Not wsDT Is Nothing Then
        Dim valGiamGia As String
        valGiamGia = Trim(wsDT.Cells(headerRow, 10).Value)
        If valGiamGia <> "" Then
            frmGiaoHang.txtGiamGia.Text = valGiamGia
        Else
            frmGiaoHang.txtGiamGia.Text = "0"
        End If
    End If
    
    Unload Me
    frmGiaoHang.Show
    On Error GoTo 0
End Sub

' -------------------------------------------------------------------------
' 2. NÚT Ð?T HÀNG: CHUY?N THÀNH ÐON CHÍNH TH?C, XU?T PDF VÀ XÓA Ð?T TRU?C
' -------------------------------------------------------------------------
Private Sub btnDatHang_Click()
    On Error Resume Next
    Dim wsDT As Worksheet, wsDH As Worksheet, wsPGH As Worksheet
    Dim startR As Long, endR As Long, lastR As Long, rDH As Long
    Dim strNgayGiao As String, custName As String, custPhone As String, custAddress As String
    Dim tCoc As Double, tongTienGoc As Double, phanTramGiam As Double, tienGiam As Double, tTienSauGiam As Double, cLai As Double
    Dim itemCount As Long, i As Long, printR As Long
    Dim pdfFolder As String, pdfFile As String
    
    If TargetRow <= 0 Then
        MsgBox "Khong xac dinh duoc vi tri don hang!", vbCritical, "Loi"
        Exit Sub
    End If
    
    Set wsDT = ThisWorkbook.Sheets("dat truoc")
    Set wsDH = ThisWorkbook.Sheets("Chi tiet dat hang")
    If wsDH Is Nothing Then Set wsDH = ThisWorkbook.Sheets("Chi ti?t d?t hàng")
    Set wsPGH = ThisWorkbook.Sheets("Phieu Giao Hang")
    If wsPGH Is Nothing Then Set wsPGH = ThisWorkbook.Sheets("Phi?u Giao Hàng")
    
    If wsDT Is Nothing Or wsDH Is Nothing Then Exit Sub
    
    ' A. XÁC Ð?NH CHÍNH XÁC C?M DÒNG C?A ÐON HÀNG TRÊN SHEET dat truoc (DÒ DÒNG TIÊU Ð? LÊN TRÊN)
    startR = TargetRow
    Do While startR > 1 And Trim(wsDT.Cells(startR, 3).Value) = ""
        startR = startR - 1
    Loop
    
    endR = startR
    lastR = wsDT.Cells(wsDT.Rows.Count, "F").End(xlUp).Row
    
    Do While endR + 1 <= lastR
        If Trim(wsDT.Cells(endR + 1, 1).Value) <> "" Or Trim(wsDT.Cells(endR + 1, 3).Value) <> "" Then Exit Do
        If Trim(wsDT.Cells(endR + 1, 6).Value) = "" Then Exit Do
        endR = endR + 1
    Loop
    
    ' B. Ð?C THÔNG TIN CHUNG C?A ÐON HÀNG T? DÒNG TIÊU Ð?
    strNgayGiao = Format(ParseVNDateLocal(wsDT.Cells(startR, 2).Value), "dd/mm/yyyy")
    custName = Trim(wsDT.Cells(startR, 3).Value)
    custPhone = Trim(wsDT.Cells(startR, 4).Value)
    custAddress = Trim(wsDT.Cells(startR, 5).Value)
    tCoc = GetNumVal(wsDT.Cells(startR, 9).Value)
    
    ' Ð?C GI?M GIÁ T? C?T J (C?T 10) C?A SHEET "dat truoc"
    phanTramGiam = val(Replace(Trim(wsDT.Cells(startR, 10).Value), ",", "."))
    
    ' C. TÍNH T?NG TI?N HÀNG G?C, GI?M GIÁ VÀ CÒN L?I C?A ÐON
    tongTienGoc = 0
    itemCount = 0
    For i = startR To endR
        If Trim(wsDT.Cells(i, 6).Value) <> "" Then
            tongTienGoc = tongTienGoc + (GetNumVal(wsDT.Cells(i, 7).Value) * GetNumVal(wsDT.Cells(i, 8).Value))
            itemCount = itemCount + 1
        End If
    Next i
    
    tienGiam = tongTienGoc * (phanTramGiam / 100)
    tTienSauGiam = tongTienGoc - tienGiam
    cLai = tTienSauGiam - tCoc
    
    ' D. LUU D? LI?U SANG SHEET 'Chi tiet dat hang' (ÐÃ GHI TI?N GI?M VÀO C?T N)
    rDH = wsDH.Cells(wsDH.Rows.Count, "E").End(xlUp).Row + 1
    If rDH < 3 Then rDH = 3
    
    Dim itemIdx As Long
    itemIdx = 1
    For i = startR To endR
        If Trim(wsDT.Cells(i, 6).Value) <> "" Then
            Dim sL As Double, dG As Double, tT As Double
            sL = GetNumVal(wsDT.Cells(i, 7).Value)
            dG = GetNumVal(wsDT.Cells(i, 8).Value)
            tT = sL * dG
            
            Dim dvtDatTruoc As String
            dvtDatTruoc = Trim(wsDT.Cells(i, 10).Value)
            If dvtDatTruoc = "" Then dvtDatTruoc = "Thiên"
            
            wsDH.Cells(rDH, 1).NumberFormat = "@": wsDH.Cells(rDH, 1).Value = "'" & strNgayGiao
            wsDH.Cells(rDH, 2).Value = custName
            wsDH.Cells(rDH, 3).Value = "'" & custPhone
            wsDH.Cells(rDH, 4).Value = custAddress
            wsDH.Cells(rDH, 5).Value = Trim(wsDT.Cells(i, 6).Value)
            wsDH.Cells(rDH, 6).Value = sL
            wsDH.Cells(rDH, 7).Value = dvtDatTruoc
            wsDH.Cells(rDH, 8).Value = dG
            wsDH.Cells(rDH, 9).Value = tT
            
            If itemIdx = 1 Then
                wsDH.Cells(rDH, 10).Value = tongTienGoc   ' C?t J: T?ng ti?n hàng
                wsDH.Cells(rDH, 11).Value = tCoc          ' C?t K: Ðã thanh toán l?n 1
                wsDH.Cells(rDH, 14).Value = tienGiam      ' C?t N: Gi?m giá (ÐÃ LUU CHU?N XÁC)
                wsDH.Cells(rDH, 15).Value = cLai          ' C?t O: Còn l?i
                wsDH.Cells(rDH, 17).NumberFormat = "@": wsDH.Cells(rDH, 17).Value = "'" & strNgayGiao
            End If
            
            itemIdx = itemIdx + 1
            rDH = rDH + 1
        End If
    Next i
    
    ' E. GHI VÀO SHEET 'Phieu Giao Hang' VÀ XU?T FILE PDF
    If Not wsPGH Is Nothing Then
        wsPGH.Range("E6, C7:C9, B13:G17, H19").Value = ""
        
        wsPGH.Range("E6").NumberFormat = "@": wsPGH.Range("E6").Value = "Ngày giao: " & strNgayGiao
        wsPGH.Range("C7").Value = custName
        wsPGH.Range("C8").Value = custPhone
        wsPGH.Range("C9").Value = custAddress
        
        printR = 13
        itemIdx = 1
        For i = startR To endR
            If Trim(wsDT.Cells(i, 6).Value) <> "" Then
                Dim dvtPrint As String: dvtPrint = Trim(wsDT.Cells(i, 10).Value)
                If dvtPrint = "" Then dvtPrint = "Thiên"
                
                wsPGH.Cells(printR, 2).Value = itemIdx
                wsPGH.Cells(printR, 3).Value = Trim(wsDT.Cells(i, 6).Value)
                wsPGH.Cells(printR, 4).Value = GetNumVal(wsDT.Cells(i, 7).Value)
                wsPGH.Cells(printR, 5).Value = dvtPrint
                wsPGH.Cells(printR, 7).Value = GetNumVal(wsDT.Cells(i, 8).Value)
                wsPGH.Cells(printR, 8).Value = GetNumVal(wsDT.Cells(i, 7).Value) * GetNumVal(wsDT.Cells(i, 8).Value)
                
                itemIdx = itemIdx + 1
                printR = printR + 1
                If printR > 17 Then Exit For
            End If
        Next i
        
        wsPGH.Range("H18").Value = tTienSauGiam
        wsPGH.Range("H19").Value = tCoc
        
        ' --- Ð?C ÐU?NG D?N XU?T PDF T? C?U HÌNH ---
        On Error Resume Next
        pdfFolder = Replace(Replace(ThisWorkbook.Names("PDFExportPath").RefersTo, "=", ""), """", "")
        On Error GoTo 0
        
        Dim fso As Object: Set fso = CreateObject("Scripting.FileSystemObject")
        If Not fso.FolderExists(pdfFolder) Then pdfFolder = ThisWorkbook.Path
        If Right(pdfFolder, 1) <> "\" Then pdfFolder = pdfFolder & "\"
        
        pdfFile = pdfFolder & "PhieuGiaoHang_" & Format(Now, "ddmmyy_hhmmss") & ".pdf"
        
        wsPGH.ExportAsFixedFormat Type:=xlTypePDF, fileName:=pdfFile, Quality:=xlQualityStandard, OpenAfterPublish:=True
                                   
        ' D?n d?p
        wsPGH.Range("E6, C7:C9, B13:G17, H19").Value = ""
        wsPGH.Range("H18").Formula = "=SUM(H13:H17)"
    End If
    
    wsDT.Rows(startR & ":" & endR).Delete Shift:=xlUp
    ThisWorkbook.Save
    
    MsgBox "Da chuyen don dat truoc thanh don hang va xuat PDF thanh cong!", vbInformation, "Thong Bao"
    
    Unload Me
    Call ReloadFormTraCuuDatTruoc
    On Error GoTo 0
End Sub

' -------------------------------------------------------------------------
' 3. NÚT XÓA Ð?T TRU?C
' -------------------------------------------------------------------------
Private Sub btnXoa_Click()
    On Error Resume Next
    Dim wsDT As Worksheet
    Dim startR As Long, endR As Long, lastR As Long, confirmDel As Integer
    
    If TargetRow <= 0 Then Exit Sub
    
    confirmDel = MsgBox("Ban co thuc su muon XOA don dat truoc nay khong?", vbYesNo + vbQuestion, "Xac Nhan Xoa")
    If confirmDel = vbNo Then Exit Sub
    
    Set wsDT = ThisWorkbook.Sheets("dat truoc")
    If wsDT Is Nothing Then Exit Sub
    
    ' Dò dòng tiêu d? lên trên d? xóa tr?n v?n c?m don hàng
    startR = TargetRow
    Do While startR > 1 And Trim(wsDT.Cells(startR, 3).Value) = ""
        startR = startR - 1
    Loop
    
    endR = startR
    lastR = wsDT.Cells(wsDT.Rows.Count, "F").End(xlUp).Row
    
    Do While endR + 1 <= lastR
        If Trim(wsDT.Cells(endR + 1, 1).Value) <> "" Or Trim(wsDT.Cells(endR + 1, 3).Value) <> "" Then Exit Do
        If Trim(wsDT.Cells(endR + 1, 6).Value) = "" Then Exit Do
        endR = endR + 1
    Loop
    
    wsDT.Rows(startR & ":" & endR).Delete Shift:=xlUp
    ThisWorkbook.Save
    MsgBox "Da xoa don dat truoc thanh cong!", vbInformation, "Thong Bao"
    Unload Me
    Call ReloadFormTraCuuDatTruoc
    On Error GoTo 0
End Sub

' -------------------------------------------------------------------------
' 4. HÀM PH? TR?
' -------------------------------------------------------------------------
Private Sub btnHuy_Click(): Unload Me: End Sub

Private Sub ReloadFormTraCuuDatTruoc()
    On Error Resume Next
    Call frmTraCuuDatTruoc.CommandButton1_Click
    On Error GoTo 0
End Sub

Private Function GetNumVal(ByVal valInput As Variant) As Double
    Dim strVal As String, cleanStr As String, i As Long, ch As String
    strVal = CStr(valInput): cleanStr = ""
    For i = 1 To Len(strVal)
        ch = Mid(strVal, i, 1)
        If ch >= "0" And ch <= "9" Then cleanStr = cleanStr & ch
    Next i
    If cleanStr = "" Then GetNumVal = 0 Else GetNumVal = CDbl(cleanStr)
End Function

Private Function ParseVNDateLocal(ByVal txtInput As Variant) As Date
    Dim s() As String, txtStr As String
    On Error Resume Next
    If VarType(txtInput) = vbDate Then ParseVNDateLocal = CDate(txtInput): Exit Function
    txtStr = Trim(CStr(txtInput))
    If InStr(txtStr, "/") > 0 Then
        s = Split(txtStr, "/")
        If UBound(s) = 2 Then ParseVNDateLocal = DateSerial(val(s(2)), val(s(1)), val(s(0))): Exit Function
    End If
    ParseVNDateLocal = Date
    On Error GoTo 0
End Function

Private Sub UserForm_Click()

End Sub
