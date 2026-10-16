Attribute VB_Name = "frmSuahoadon"
Attribute VB_Base = "0{B9755C3F-AACE-4AEF-A57D-667F714218AD}{AA69E86C-CC48-401B-8877-216EEEFA65AC}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
' =========================================================================
' CODE HOÀN CH?NH FORM S?A HÓA ÐON (frmSuahoadon) - CHU?N XÁC THEO C?T ÐVT M?I
' =========================================================================

Public TargetRow As Long ' V? trí dòng g?c trên Sheet Chi tiet dat hang
Private isFormatting As Boolean
Private isInitializing As Boolean
Private editingRowIdx As Long ' Bi?n ghi nh? v? trí dòng dang s?a trong ListBox

' -------------------------------------------------------------------------
' 1. S? KI?N KHI M? FORM: N?P CÔNG N?, GI?M GIÁ VÀ B?NG S?N PH?M
' -------------------------------------------------------------------------
Private Sub UserForm_Activate()
    On Error Resume Next
    Dim wsDH As Worksheet
    Dim lastR As Long, r As Long, writeIdx As Long
    Dim sLuong As Double, dGia As Double, tTien As Double
    Dim datePaid1 As String, datePaid2 As String, datePaid3 As String
    Dim custName As String, custPhone As String, tongNoCu As Double
    Dim rowName As String, rowPhone As String
    Dim tongGoc As Double, tienGiam As Double, phanTramGiam As Double
    
    isInitializing = True
    editingRowIdx = 0
    
    Set wsDH = ThisWorkbook.Sheets("Chi tiet dat hang")
    If wsDH Is Nothing Then Set wsDH = ThisWorkbook.Sheets("Chi ti?t d?t hàng")
    If wsDH Is Nothing Or TargetRow <= 0 Then
        isInitializing = False
        Exit Sub
    End If
    
    lastR = wsDH.Cells(wsDH.Rows.Count, "E").End(xlUp).Row
    custName = Trim(wsDH.Cells(TargetRow, 2).Value)
    custPhone = CleanPhone(wsDH.Cells(TargetRow, 3).Value)
    
    ' N?p thông tin chung
    Me.txtNgayGiao.Text = wsDH.Cells(TargetRow, 1).Text
    Me.cboKhachHang.Text = custName
    Me.txtSDT.Text = wsDH.Cells(TargetRow, 3).Value
    Me.txtDiaChi.Text = wsDH.Cells(TargetRow, 4).Value
    
    ' --- A. TÍNH CÔNG N? CU (Kh?p Tên + S? di?n tho?i, C?t O là Còn l?i ? c?t 15) ---
    tongNoCu = 0
    For r = 3 To lastR
        If Trim(wsDH.Cells(r, 2).Value) <> "" Then
            If r <> TargetRow Then
                rowName = Trim(wsDH.Cells(r, 2).Value)
                rowPhone = CleanPhone(wsDH.Cells(r, 3).Value)
                
                If UCase(rowName) = UCase(custName) And rowPhone = custPhone Then
                    tongNoCu = tongNoCu + GetNum(wsDH.Cells(r, 15).Value) ' C?t O: Còn l?i
                End If
            End If
        End If
    Next r
    Me.txtCongNo.Text = Format(tongNoCu, "#,##0")
    
    ' --- B. TÍNH VÀ LÀM S?CH GI?M GIÁ (%) (C?t J là T?ng ti?n hàng, C?t N là Gi?m giá) ---
    tongGoc = GetNum(wsDH.Cells(TargetRow, 10).Value)  ' C?t J: T?ng ti?n hàng
    tienGiam = GetNum(wsDH.Cells(TargetRow, 14).Value) ' C?t N: Gi?m giá
    
    If tongGoc > 0 And tienGiam > 0 Then
        phanTramGiam = Round((tienGiam / tongGoc) * 100, 2)
        If phanTramGiam > 100 Then phanTramGiam = Round((tienGiam / (tongGoc + tienGiam)) * 100, 2)
        
        Dim strGiam As String
        strGiam = Replace(CStr(phanTramGiam), ",", ".")
        
        Do While (Right(strGiam, 1) = "." Or Right(strGiam, 1) = "0") And InStr(strGiam, ".") > 0
            strGiam = Left(strGiam, Len(strGiam) - 1)
        Loop
        
        Me.txtGiamGia.Text = strGiam
    Else
        Me.txtGiamGia.Text = "0"
    End If
    
    ' --- C. N?P DANH SÁCH M?T HÀNG (Lo?i gi?ng E, S.Lu?ng F, ÐVT G, Ðon giá H, Thành ti?n I) ---
    Call ResetBangChiTiet
    
    writeIdx = 1
    r = TargetRow
    Do While r <= lastR
        If r > TargetRow And (Trim(wsDH.Cells(r, 1).Value) <> "" Or Trim(wsDH.Cells(r, 2).Value) <> "") Then Exit Do
        
        If Trim(wsDH.Cells(r, 5).Value) <> "" Then
            sLuong = GetNum(wsDH.Cells(r, 6).Value)  ' C?t F: S? lu?ng
            Dim dvtVal As String
            dvtVal = Trim(wsDH.Cells(r, 7).Value)    ' C?t G: ÐVT
            If dvtVal = "" Then dvtVal = "Thiên"
            
            dGia = GetNum(wsDH.Cells(r, 8).Value)   ' C?t H: Ðon giá
            tTien = GetNum(wsDH.Cells(r, 9).Value)  ' C?t I: Thành ti?n
            
            Me.lstChiTiet.AddItem writeIdx
            Me.lstChiTiet.List(writeIdx, 1) = wsDH.Cells(r, 5).Value
            Me.lstChiTiet.List(writeIdx, 2) = Format(sLuong, "#,##0")
            Me.lstChiTiet.List(writeIdx, 3) = dvtVal
            Me.lstChiTiet.List(writeIdx, 4) = Format(dGia, "#,##0")
            Me.lstChiTiet.List(writeIdx, 5) = Format(tTien, "#,##0")
            
            writeIdx = writeIdx + 1
        End If
        r = r + 1
    Loop
    
    ' --- D. N?P 3 L?N THANH TOÁN (K, L, M) VÀ 3 NGÀY THANH TOÁN (Q, R, S) ---
    Me.txtThanhToan1.Text = Format(GetNum(wsDH.Cells(TargetRow, 11).Value), "#,##0") ' C?t K: L?n 1
    Me.txtThanhToan2.Text = Format(GetNum(wsDH.Cells(TargetRow, 12).Value), "#,##0") ' C?t L: L?n 2
    Me.txtThanhToan3.Text = Format(GetNum(wsDH.Cells(TargetRow, 13).Value), "#,##0") ' C?t M: L?n 3
    
    datePaid1 = Trim(wsDH.Cells(TargetRow, 17).Text) ' C?t Q: Ngày TT l?n 1
    datePaid2 = Trim(wsDH.Cells(TargetRow, 18).Text) ' C?t R: Ngày TT l?n 2
    datePaid3 = Trim(wsDH.Cells(TargetRow, 19).Text) ' C?t S: Ngày TT l?n 3
    
    If datePaid1 <> "" Then Me.txtNgayTT1.Text = datePaid1 Else Me.txtNgayTT1.Text = Me.txtNgayGiao.Text
    If datePaid2 <> "" Then Me.txtNgayTT2.Text = datePaid2 Else Me.txtNgayTT2.Text = Format(Date, "dd/mm/yyyy")
    If datePaid3 <> "" Then Me.txtNgayTT3.Text = datePaid3 Else Me.txtNgayTT3.Text = Format(Date, "dd/mm/yyyy")
    
    Me.txtNgayTT1.Visible = (GetNum(Me.txtThanhToan1.Text) > 0)
    Me.txtNgayTT2.Visible = (GetNum(Me.txtThanhToan2.Text) > 0)
    Me.txtNgayTT3.Visible = (GetNum(Me.txtThanhToan3.Text) > 0)
    
    Call TinhTongTien
    
    isInitializing = False
    On Error GoTo 0
End Sub

' -------------------------------------------------------------------------
' 2. S? KI?N NH?P ÐÚP CHU?T VÀO HÀNG Ð? S?A (lstChiTiet_DblClick)
' -------------------------------------------------------------------------
Private Sub lstChiTiet_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    On Error Resume Next
    Dim selIdx As Long
    selIdx = Me.lstChiTiet.ListIndex
    
    If selIdx <= 0 Then Exit Sub
    
    editingRowIdx = selIdx
    Me.cboLoaiGiong.Text = Me.lstChiTiet.List(selIdx, 1)
    Me.txtSoLuong.Text = Me.lstChiTiet.List(selIdx, 2)
    Me.txtDVT.Text = Me.lstChiTiet.List(selIdx, 3)
    Me.txtDonGia.Text = Me.lstChiTiet.List(selIdx, 4)
    
    Me.btnThemMon.Caption = "C" & ChrW(7853) & "p nh" & ChrW(7853) & "t"
    On Error GoTo 0
End Sub

' -------------------------------------------------------------------------
' 3. NÚT THÊM / C?P NH?T S?N PH?M (T? xóa hàng n?u S? lu?ng ho?c Ðon giá = 0)
' -------------------------------------------------------------------------
Private Sub btnThemMon_Click()
    On Error Resume Next
    Dim loaiGiong As String, dvtVal As String
    Dim soLuong As Double, donGia As Double, thanhTien As Double
    Dim newIdx As Long, k As Long
    
    loaiGiong = Trim(Me.cboLoaiGiong.Text)
    soLuong = GetNum(Me.txtSoLuong.Text)
    donGia = GetNum(Me.txtDonGia.Text)
    dvtVal = Trim(Me.txtDVT.Text)
    If dvtVal = "" Then dvtVal = "Thiên"
    
    If editingRowIdx > 0 Then
        If soLuong <= 0 Or donGia <= 0 Then
            Me.lstChiTiet.RemoveItem editingRowIdx
            
            For k = 1 To Me.lstChiTiet.ListCount - 1
                Me.lstChiTiet.List(k, 0) = k
            Next k
            
            editingRowIdx = 0
            Me.btnThemMon.Caption = "Th" & ChrW(234) & "m s" & ChrW(7843) & "n ph" & ChrW(7849) & "m"
            
            Me.cboLoaiGiong.Text = "Makoto"
            Me.txtSoLuong.Text = ""
            Me.txtDonGia.Text = ""
            Me.txtDVT.Text = "Thiên"
            
            Call TinhTongTien
            Exit Sub
        End If
        
        thanhTien = soLuong * donGia
        Me.lstChiTiet.List(editingRowIdx, 1) = loaiGiong
        Me.lstChiTiet.List(editingRowIdx, 2) = Format(soLuong, "#,##0")
        Me.lstChiTiet.List(editingRowIdx, 3) = dvtVal
        Me.lstChiTiet.List(editingRowIdx, 4) = Format(donGia, "#,##0")
        Me.lstChiTiet.List(editingRowIdx, 5) = Format(thanhTien, "#,##0")
        
        editingRowIdx = 0
        Me.btnThemMon.Caption = "Th" & ChrW(234) & "m s" & ChrW(7843) & "n ph" & ChrW(7849) & "m"
    Else
        If loaiGiong = "" Or soLuong <= 0 Or donGia <= 0 Then
            MsgBox "Vui long nhap Loai giong, So luong va Don gia hop le!", vbExclamation, "Thong Bao"
            Exit Sub
        End If
        
        thanhTien = soLuong * donGia
        newIdx = Me.lstChiTiet.ListCount
        Me.lstChiTiet.AddItem newIdx
        Me.lstChiTiet.List(newIdx, 1) = loaiGiong
        Me.lstChiTiet.List(newIdx, 2) = Format(soLuong, "#,##0")
        Me.lstChiTiet.List(newIdx, 3) = dvtVal
        Me.lstChiTiet.List(newIdx, 4) = Format(donGia, "#,##0")
        Me.lstChiTiet.List(newIdx, 5) = Format(thanhTien, "#,##0")
    End If
    
    Call TinhTongTien
    
    Me.cboLoaiGiong.Text = "Makoto"
    Me.txtSoLuong.Text = ""
    Me.txtDonGia.Text = ""
    Me.txtDVT.Text = "Thiên"
    On Error GoTo 0
End Sub

' -------------------------------------------------------------------------
' 4. NÚT LUU VÀ IN / LUU (LUU CHU?N D? LI?U ÐÚNG C?U TRÚC M?I)
' -------------------------------------------------------------------------
Private Sub btnLuuVaIn_Click()
    Call ThucHienLuuHoaDon(True)
    ThisWorkbook.Save
End Sub

Private Sub btnLuu_Click()
    Call ThucHienLuuHoaDon(False)
    ThisWorkbook.Save
End Sub

Private Sub ThucHienLuuHoaDon(ByVal isInPDF As Boolean)
    On Error Resume Next
    Dim wsDH As Worksheet, wsPGH As Worksheet
    Dim startR As Long, endR As Long, i As Long, currR As Long, lastR As Long
    Dim p1 As Double, p2 As Double, p3 As Double
    Dim tongGoc As Double, phanTramGiam As Double, tienGiam As Double, tongSauGiam As Double
    Dim strNgayGiao As String, pdfFolder As String, pdfFile As String
    
    If TargetRow <= 0 Then Exit Sub
    If Me.lstChiTiet.ListCount <= 1 Then
        MsgBox "Hoa don phai co it nhat 1 san pham!", vbExclamation, "Thong Bao"
        Exit Sub
    End If
    
    Set wsDH = ThisWorkbook.Sheets("Chi tiet dat hang")
    If wsDH Is Nothing Then Set wsDH = ThisWorkbook.Sheets("Chi ti?t d?t hàng")
    Set wsPGH = ThisWorkbook.Sheets("Phieu Giao Hang")
    If wsPGH Is Nothing Then Set wsPGH = ThisWorkbook.Sheets("Phi?u Giao Hàng")
    
    ' 1. Xóa hóa don cu tri?t d?
    startR = TargetRow
    endR = startR
    lastR = wsDH.Cells(wsDH.Rows.Count, "E").End(xlUp).Row
    
    Do While endR + 1 <= lastR
        If Trim(wsDH.Cells(endR + 1, 1).Value) <> "" Or Trim(wsDH.Cells(endR + 1, 2).Value) <> "" Then Exit Do
        If Trim(wsDH.Cells(endR + 1, 5).Value) = "" Then Exit Do
        endR = endR + 1
    Loop
    
    wsDH.Rows(startR & ":" & endR).Delete Shift:=xlUp
    
    ' 2. Chu?n b? s? li?u
    strNgayGiao = Trim(Me.txtNgayGiao.Text)
    p1 = GetNum(Me.txtThanhToan1.Text)
    p2 = GetNum(Me.txtThanhToan2.Text)
    p3 = GetNum(Me.txtThanhToan3.Text)
    
    tongGoc = 0
    For i = 1 To Me.lstChiTiet.ListCount - 1
        tongGoc = tongGoc + GetNum(Me.lstChiTiet.List(i, 5))
    Next i
    
    phanTramGiam = val(Replace(Me.txtGiamGia.Text, ",", "."))
    tienGiam = tongGoc * (phanTramGiam / 100)
    tongSauGiam = tongGoc - tienGiam
    
    ' 3. Ghi d? li?u m?i vào dúng các c?t m?i (J=10 t?ng ti?n, K,L,M=11,12,13 thanh toán, N=14 gi?m giá, O=15 còn l?i, Q,R,S=17,18,19 ngày TT)
    For i = 1 To Me.lstChiTiet.ListCount - 1
        currR = startR + i - 1
        wsDH.Rows(currR).Insert Shift:=xlDown
        
        If i = 1 Then
            wsDH.Cells(currR, 1).NumberFormat = "@": wsDH.Cells(currR, 1).Value = "'" & strNgayGiao
            wsDH.Cells(currR, 2).Value = Me.cboKhachHang.Text
            wsDH.Cells(currR, 3).Value = "'" & Me.txtSDT.Text
            wsDH.Cells(currR, 4).Value = Me.txtDiaChi.Text
            
            wsDH.Cells(currR, 10).Value = tongGoc  ' C?t J: T?ng ti?n hàng
            wsDH.Cells(currR, 11).Value = p1       ' C?t K: L?n 1
            wsDH.Cells(currR, 12).Value = p2       ' C?t L: L?n 2
            wsDH.Cells(currR, 13).Value = p3       ' C?t M: L?n 3
            wsDH.Cells(currR, 14).Value = tienGiam ' C?t N: Gi?m giá
            wsDH.Cells(currR, 15).Value = GetNum(Me.txtConLai.Text) ' C?t O: Còn l?i
            
            If p1 > 0 Then wsDH.Cells(currR, 17).NumberFormat = "@": wsDH.Cells(currR, 17).Value = "'" & Me.txtNgayTT1.Text ' C?t Q
            If p2 > 0 Then wsDH.Cells(currR, 18).NumberFormat = "@": wsDH.Cells(currR, 18).Value = "'" & Me.txtNgayTT2.Text ' C?t R
            If p3 > 0 Then wsDH.Cells(currR, 19).NumberFormat = "@": wsDH.Cells(currR, 19).Value = "'" & Me.txtNgayTT3.Text ' C?t S
        Else
            wsDH.Cells(currR, 1).Value = ""
            wsDH.Cells(currR, 2).Value = ""
            wsDH.Cells(currR, 3).Value = ""
            wsDH.Cells(currR, 4).Value = ""
        End If
        
        ' Chi ti?t s?n ph?m: Lo?i gi?ng (E), S? lu?ng (F), ÐVT (G), Ðon giá (H), Thành ti?n (I)
        wsDH.Cells(currR, 5).Value = Trim(Me.lstChiTiet.List(i, 1))
        wsDH.Cells(currR, 6).Value = GetNum(Me.lstChiTiet.List(i, 2))
        wsDH.Cells(currR, 7).Value = Trim(Me.lstChiTiet.List(i, 3))
        wsDH.Cells(currR, 8).Value = GetNum(Me.lstChiTiet.List(i, 4))
        wsDH.Cells(currR, 9).Value = GetNum(Me.lstChiTiet.List(i, 5))
    Next i
    
    ' 4. Xu?t file PDF giao hàng n?u g?i Luu và In
    If isInPDF And Not wsPGH Is Nothing Then
        wsPGH.Range("E6").Value = ""
        wsPGH.Range("C7").Value = ""
        wsPGH.Range("C8").Value = ""
        wsPGH.Range("C9").Value = ""
        wsPGH.Range("H19").Value = ""
        
        Dim clrR As Long
        For clrR = 13 To 17
            wsPGH.Range("B" & clrR).Value = ""
            wsPGH.Range("C" & clrR).Value = ""
            wsPGH.Range("D" & clrR).Value = ""
            wsPGH.Range("E" & clrR).Value = ""
            wsPGH.Range("G" & clrR).Value = ""
            wsPGH.Range("H" & clrR).Value = ""
        Next clrR
        
        wsPGH.Range("E6").NumberFormat = "@"
        wsPGH.Range("E6").Value = "Ngày giao: " & strNgayGiao
        wsPGH.Range("C7").Value = Me.cboKhachHang.Text
        wsPGH.Range("C8").Value = Me.txtSDT.Text
        wsPGH.Range("C9").Value = Me.txtDiaChi.Text
        
        Dim printR As Long
        printR = 13
        For i = 1 To Me.lstChiTiet.ListCount - 1
            wsPGH.Cells(printR, 2).Value = i
            wsPGH.Cells(printR, 3).Value = Trim(Me.lstChiTiet.List(i, 1))
            wsPGH.Cells(printR, 4).Value = GetNum(Me.lstChiTiet.List(i, 2))
            wsPGH.Cells(printR, 5).Value = Trim(Me.lstChiTiet.List(i, 3))
            wsPGH.Cells(printR, 7).Value = GetNum(Me.lstChiTiet.List(i, 4))
            wsPGH.Cells(printR, 8).Value = GetNum(Me.lstChiTiet.List(i, 5))
            
            printR = printR + 1
            If printR > 17 Then Exit For
        Next i
        
        wsPGH.Range("H18").Value = tongSauGiam
        wsPGH.Range("H19").Value = (p1 + p2 + p3)
        
        ' Ð?c du?ng d?n xu?t PDF t? cài d?t Name Range
        On Error Resume Next
        pdfFolder = ThisWorkbook.Names("PDFExportPath").RefersTo
        pdfFolder = Replace(pdfFolder, "=", "")
        pdfFolder = Replace(pdfFolder, """", "")
        On Error GoTo 0
        
        Dim fsoPDF As Object
        Set fsoPDF = CreateObject("Scripting.FileSystemObject")
        If pdfFolder = "" Or Not fsoPDF.FolderExists(pdfFolder) Then
            pdfFolder = ThisWorkbook.Path & "\"
        End If
        If Right(pdfFolder, 1) <> "\" Then pdfFolder = pdfFolder & "\"
        If Not fsoPDF.FolderExists(pdfFolder) Then fsoPDF.CreateFolder pdfFolder
        
        pdfFile = pdfFolder & "PhieuGiaoHang_" & Format(Now, "ddmmyy_hhmmss") & ".pdf"
        
        wsPGH.ExportAsFixedFormat Type:=xlTypePDF, _
                                  fileName:=pdfFile, _
                                  Quality:=xlQualityStandard, _
                                  IncludeDocProperties:=True, _
                                  IgnorePrintAreas:=False, _
                                  OpenAfterPublish:=True
                                  
        wsPGH.Range("E6").Value = ""
        wsPGH.Range("C7").Value = ""
        wsPGH.Range("C8").Value = ""
        wsPGH.Range("C9").Value = ""
        wsPGH.Range("H19").Value = ""
        For clrR = 13 To 17
            wsPGH.Range("B" & clrR).Value = ""
            wsPGH.Range("C" & clrR).Value = ""
            wsPGH.Range("D" & clrR).Value = ""
            wsPGH.Range("E" & clrR).Value = ""
            wsPGH.Range("G" & clrR).Value = ""
            wsPGH.Range("H" & clrR).Value = ""
        Next clrR
        wsPGH.Range("H18").Formula = "=SUM(H13:H17)"
    End If
    
    MsgBox "Da cap nhat hoa don thanh cong!", vbInformation, "Thong Bao"
    Unload Me
    
    Call UserForm1.ThucHienTraCuu(False)
    On Error GoTo 0
End Sub

' -------------------------------------------------------------------------
' 5. T? Ð?NG DÃN C?T B?NG LISTBOX FULL CHI?U R?NG
' -------------------------------------------------------------------------
Private Sub ResetBangChiTiet()
    On Error Resume Next
    Dim lstW As Double
    lstW = Me.lstChiTiet.Width - 18
    If lstW < 400 Then lstW = 650
    
    Dim w1 As Long, w2 As Long, w3 As Long, w4 As Long, w5 As Long, w6 As Long
    w1 = CLng(lstW * 0.07)
    w2 = CLng(lstW * 0.35)
    w3 = CLng(lstW * 0.14)
    w4 = CLng(lstW * 0.09)
    w5 = CLng(lstW * 0.17)
    w6 = CLng(lstW - (w1 + w2 + w3 + w4 + w5))
    
    With Me.lstChiTiet
        .Clear
        .ColumnCount = 6
        .ColumnWidths = w1 & ";" & w2 & ";" & w3 & ";" & w4 & ";" & w5 & ";" & w6
        
        .AddItem "STT"
        .List(0, 1) = "Lo" & ChrW(7841) & "i gi" & ChrW(7889) & "ng"
        .List(0, 2) = "S" & ChrW(7889) & " l" & ChrW(432) & ChrW(7907) & "ng"
        .List(0, 3) = "ÐVT"
        .List(0, 4) = "Ð" & ChrW(417) & "n gi" & ChrW(225)
        .List(0, 5) = "Th" & ChrW(224) & "nh ti" & ChrW(7873) & "n"
    End With
    On Error GoTo 0
End Sub

' -------------------------------------------------------------------------
' 6. TÍNH TOÁN TI?N VÀ Ð?NH D?NG H?P THO?I
' -------------------------------------------------------------------------
Private Sub txtDonGia_Change()
    If isFormatting Or isInitializing Then Exit Sub
    On Error Resume Next
    
    isFormatting = True
    Dim nVal As Double, rawText As String
    rawText = Me.txtDonGia.Text
    nVal = GetNum(rawText)
    
    If rawText <> "" Then
        If nVal = 0 Then
            Me.txtDonGia.Text = ""
        Else
            Me.txtDonGia.Text = Format(nVal, "#,##0")
        End If
    End If
    
    isFormatting = False
    On Error GoTo 0
End Sub

Private Sub txtGiamGia_Change()
    If isFormatting Or isInitializing Then Exit Sub
    Call TinhTongTien
End Sub

Private Sub txtThanhToan1_Change()
    Call XuLyThayDoiSoTien(Me.txtThanhToan1, Me.txtNgayTT1)
End Sub

Private Sub txtThanhToan2_Change()
    Call XuLyThayDoiSoTien(Me.txtThanhToan2, Me.txtNgayTT2)
End Sub

Private Sub txtThanhToan3_Change()
    Call XuLyThayDoiSoTien(Me.txtThanhToan3, Me.txtNgayTT3)
End Sub

Private Sub XuLyThayDoiSoTien(ByRef txtMoney As MSForms.TextBox, ByRef txtDate As MSForms.TextBox)
    If isFormatting Or isInitializing Then Exit Sub
    On Error Resume Next
    
    isFormatting = True
    Dim nVal As Double
    nVal = GetNum(txtMoney.Text)
    
    If nVal > 0 Then
        txtMoney.Text = Format(nVal, "#,##0")
        txtDate.Visible = True
    Else
        txtMoney.Text = "0"
        txtDate.Visible = False
    End If
    
    Call TinhTongTien
    isFormatting = False
    On Error GoTo 0
End Sub

Private Sub TinhTongTien()
    On Error Resume Next
    Dim i As Long, tongGoc As Double, phanTramGiam As Double, tienGiam As Double
    Dim tongSauGiam As Double, p1 As Double, p2 As Double, p3 As Double, conLai As Double
    
    tongGoc = 0
    For i = 1 To Me.lstChiTiet.ListCount - 1
        tongGoc = tongGoc + GetNum(Me.lstChiTiet.List(i, 5))
    Next i
    
    phanTramGiam = val(Replace(Me.txtGiamGia.Text, ",", "."))
    If phanTramGiam < 0 Then phanTramGiam = 0
    
    tienGiam = tongGoc * (phanTramGiam / 100)
    tongSauGiam = tongGoc - tienGiam
    
    p1 = GetNum(Me.txtThanhToan1.Text)
    p2 = GetNum(Me.txtThanhToan2.Text)
    p3 = GetNum(Me.txtThanhToan3.Text)
    
    conLai = tongSauGiam - (p1 + p2 + p3)
    
    Me.txtTongTien.Text = Format(tongSauGiam, "#,##0")
    Me.txtConLai.Text = Format(conLai, "#,##0")
    On Error GoTo 0
End Sub

Private Sub cboKhachHang_Change()
    Call CapNhatCongNoTheoKhachVaSDT
End Sub

Private Sub txtSDT_Change()
    Call CapNhatCongNoTheoKhachVaSDT
End Sub

Private Sub CapNhatCongNoTheoKhachVaSDT()
    If isInitializing Then Exit Sub
    On Error Resume Next
    Dim custName As String, custPhone As String
    Dim wsDH As Worksheet, lastR As Long, r As Long, tongNoCu As Double
    Dim rowName As String, rowPhone As String
    
    custName = Trim(Me.cboKhachHang.Text)
    custPhone = CleanPhone(Me.txtSDT.Text)
    
    Set wsDH = ThisWorkbook.Sheets("Chi tiet dat hang")
    If wsDH Is Nothing Then Set wsDH = ThisWorkbook.Sheets("Chi ti?t d?t hàng")
    
    If Not wsDH Is Nothing Then
        lastR = wsDH.Cells(wsDH.Rows.Count, "B").End(xlUp).Row
        tongNoCu = 0
        For r = 3 To lastR
            If r <> TargetRow And Trim(wsDH.Cells(r, 2).Value) <> "" Then
                rowName = Trim(wsDH.Cells(r, 2).Value)
                rowPhone = CleanPhone(wsDH.Cells(r, 3).Value)
                
                If UCase(rowName) = UCase(custName) And rowPhone = custPhone Then
                    tongNoCu = tongNoCu + GetNum(wsDH.Cells(r, 15).Value) ' C?t O: Còn l?i
                End If
            End If
        Next r
        Me.txtCongNo.Text = Format(tongNoCu, "#,##0")
    End If
    On Error GoTo 0
End Sub

' -------------------------------------------------------------------------
' 7. S? KI?N M? L?CH CH?N NGÀY (MOUSE DOWN)
' -------------------------------------------------------------------------
Private Sub txtNgayTT1_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    On Error Resume Next
    Set frmCalendar.TargetTextBox = Me.txtNgayTT1
    frmCalendar.Show
    On Error GoTo 0
End Sub

Private Sub txtNgayTT2_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    On Error Resume Next
    Set frmCalendar.TargetTextBox = Me.txtNgayTT2
    frmCalendar.Show
    On Error GoTo 0
End Sub

Private Sub txtNgayTT3_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    On Error Resume Next
    Set frmCalendar.TargetTextBox = Me.txtNgayTT3
    frmCalendar.Show
    On Error GoTo 0
End Sub

' -------------------------------------------------------------------------
' 8. HÀM PH? L?C S?CH S? ÐI?N THO?I VÀ CHU?I S?
' -------------------------------------------------------------------------
Private Function CleanPhone(ByVal valInput As Variant) As String
    Dim strVal As String, cleanStr As String, i As Long, ch As String
    strVal = CStr(valInput): cleanStr = ""
    For i = 1 To Len(strVal)
        ch = Mid(strVal, i, 1)
        If ch >= "0" And ch <= "9" Then cleanStr = cleanStr & ch
    Next i
    CleanPhone = cleanStr
End Function

Private Function GetNum(ByVal valInput As Variant) As Double
    Dim strVal As String, cleanStr As String, i As Long, ch As String
    strVal = CStr(valInput): cleanStr = ""
    For i = 1 To Len(strVal)
        ch = Mid(strVal, i, 1)
        If ch >= "0" And ch <= "9" Then cleanStr = cleanStr & ch
    Next i
    If cleanStr = "" Then GetNum = 0 Else GetNum = CDbl(cleanStr)
End Function

Private Sub btnQuayLai_Click()
    Unload Me
End Sub

