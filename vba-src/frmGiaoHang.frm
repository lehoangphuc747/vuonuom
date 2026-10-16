Attribute VB_Name = "frmGiaoHang"
Attribute VB_Base = "0{7A6131E9-B322-40C5-8C69-8589B14A0B8E}{470B7413-B519-437F-A2DE-0FBB65BB8A20}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
' =========================================================================
' CODE HOÀN CH?NH FORM GIAO HÀNG (frmGiaoHang) - TÍCH H?P ÐVT, ÂM L?CH & GI?M GIÁ
' Ð? Ð?NG B? 100% THU?T TOÁN ÂM L?CH T? frmCalendar & KHÔNG S?A G? KHÁC
' =========================================================================

Private Const TIME_ZONE As Double = 7#

Public Dang_Sua_Dat_Truoc As Boolean
Public TargetRowDatTruoc As Long

Private isFormatting As Boolean
Private isInitializing As Boolean
Private editingRowIdx As Long

Private Sub Label18_Click()

End Sub

Private Sub txtAmLich_Change()

End Sub

Private Sub UserForm_Activate()
    On Error Resume Next
    Dim wsDT As Worksheet
    Dim lastR As Long, r As Long, writeIdx As Long
    Dim sLuong As Double, dGia As Double, tTien As Double
    Dim custName As String, custPhone As String
    Dim dvtVal As String
    
    isInitializing = True
    editingRowIdx = 0
    
    Call NapDanhSachKhachHangVaLoaiGiong
    
    If Dang_Sua_Dat_Truoc And TargetRowDatTruoc > 0 Then
        Set wsDT = GetSheetByName("dat truoc")
        If Not wsDT Is Nothing Then
            Dim rHead As Long
            rHead = TargetRowDatTruoc
            Do While rHead > 1 And Trim(wsDT.Cells(rHead, 3).Value) = ""
                rHead = rHead - 1
            Loop
            
            lastR = wsDT.Cells(wsDT.Rows.Count, "F").End(xlUp).Row
            
            custName = Trim(wsDT.Cells(rHead, 3).Value)
            custPhone = CleanPhone(wsDT.Cells(rHead, 4).Value)
            
            Me.txtNgayGiao.Text = Format(ParseVNDateLocal(wsDT.Cells(rHead, 2).Value), "dd/mm/yyyy")
            Me.cboKhachHang.Text = custName
            Me.txtSDT.Text = wsDT.Cells(rHead, 4).Value
            Me.txtDiaChi.Text = wsDT.Cells(rHead, 5).Value
            
            Dim valGG As String
            valGG = Trim(wsDT.Cells(rHead, 10).Value)
            If valGG <> "" Then Me.txtGiamGia.Text = valGG Else Me.txtGiamGia.Text = "0"
            
            Call ResetBangChiTiet
            writeIdx = 1
            r = rHead
            Do While r <= lastR
                If r > rHead And (Trim(wsDT.Cells(r, 1).Value) <> "" Or Trim(wsDT.Cells(r, 3).Value) <> "") Then Exit Do
                
                If Trim(wsDT.Cells(r, 6).Value) <> "" Then
                    sLuong = GetNum(wsDT.Cells(r, 7).Value)
                    dGia = GetNum(wsDT.Cells(r, 8).Value)
                    tTien = sLuong * dGia
                    
                    dvtVal = "Thiên"
                    
                    Me.lstChiTiet.AddItem writeIdx
                    Me.lstChiTiet.List(writeIdx, 1) = wsDT.Cells(r, 6).Value
                    Me.lstChiTiet.List(writeIdx, 2) = Format(sLuong, "#,##0")
                    Me.lstChiTiet.List(writeIdx, 3) = dvtVal
                    Me.lstChiTiet.List(writeIdx, 4) = Format(dGia, "#,##0")
                    Me.lstChiTiet.List(writeIdx, 5) = Format(tTien, "#,##0")
                    writeIdx = writeIdx + 1
                End If
                r = r + 1
            Loop
            
            Me.txtTienCoc.Text = Format(GetNum(wsDT.Cells(rHead, 9).Value), "#,##0")
        End If
        
        Me.btnDatTruoc.Caption = "C" & ChrW(7853) & "p nh" & ChrW(7853) & "t"
        Me.btnLuuVaIn.Caption = "Giao h" & ChrW(224) & "ng"
        Me.btnXoa.Enabled = False
        Me.btnXoa.ForeColor = RGB(160, 160, 160)
    Else
        Me.txtNgayGiao.Text = Format(Date, "dd/mm/yyyy")
        Me.cboKhachHang.Text = "Kh" & ChrW(225) & "ch l" & ChrW(7867)
        Me.cboLoaiGiong.Text = "Makoto"
        Me.txtSDT.Text = ""
        Me.txtDiaChi.Text = ""
        Me.txtGhiChu.Text = ""
        Me.txtGiamGia.Text = "0"
        Me.txtTienCoc.Text = "0"
        Me.txtCongNo.Text = "0"
        Me.txtSoLuong.Text = ""
        Me.txtDonGia.Text = ""
        Me.txtDVT.Text = "Thiên"
        
        Call ResetBangChiTiet
        
        Me.btnDatTruoc.Caption = ChrW(272) & ChrW(7863) & "t tr" & ChrW(432) & ChrW(7899) & "c"
        Me.btnLuuVaIn.Caption = "L" & ChrW(432) & "u v" & ChrW(224) & " in"
        Me.btnXoa.Enabled = True
        Me.btnXoa.ForeColor = RGB(0, 0, 0)
    End If
    
    isInitializing = False
    Call CapNhatAmLich
    Call CapNhatCongNoVaGiamGia
    Call TinhTongTien
    On Error GoTo 0
End Sub

' Ð? S?A L?I SYNTAX ERROR ? ÐÂY B?NG CÁCH XU?NG D?NG
Private Sub txtNgayGiao_Change()
    If isInitializing Then Exit Sub
    Call CapNhatAmLich
End Sub

' Ð? S?A L?I HÀM NÀY Ð? G?I TR?C TI?P T? THU?T TOÁN frmCalendar
Private Sub CapNhatAmLich()
    On Error Resume Next
    Dim d As Date
    d = ParseVNDateLocal(Me.txtNgayGiao.Text)
    
    Dim aDay As Integer, aMonth As Integer, aYear As Integer, isLeap As Boolean
    Call ConvertSolarToLunarVN(Day(d), Month(d), Year(d), aDay, aMonth, aYear, isLeap)
    
    Dim sDay As String, sMonth As String
    If aDay < 10 Then sDay = "0" & aDay Else sDay = CStr(aDay)
    If aMonth < 10 Then sMonth = "0" & aMonth Else sMonth = CStr(aMonth)
    
    Me.txtAmLich.Text = sDay & "/" & sMonth & "/" & ChrW(194) & "m l" & ChrW(7883) & "ch"
    On Error GoTo 0
End Sub

Private Sub NapDanhSachKhachHangVaLoaiGiong()
    On Error Resume Next
    Dim wsDH As Worksheet, wsDT As Worksheet
    Dim lastR As Long, i As Long
    Dim dictCust As Object, dictGiong As Object
    Dim key As Variant
    Dim cName As String, gName As String
    
    Set dictCust = CreateObject("Scripting.Dictionary")
    Set dictGiong = CreateObject("Scripting.Dictionary")
    
    Me.cboKhachHang.Clear
    Me.cboLoaiGiong.Clear
    
    Set wsDH = GetSheetByName("Chi tiet dat hang")
    Set wsDT = GetSheetByName("dat truoc")
    
    If Not wsDH Is Nothing Then
        lastR = wsDH.Cells(wsDH.Rows.Count, "B").End(xlUp).Row
        For i = 3 To lastR
            cName = Trim(wsDH.Cells(i, 2).Value)
            gName = Trim(wsDH.Cells(i, 5).Value)
            If HopLeTenKhachHang(cName) Then
                If Not dictCust.exists(cName) Then dictCust.Add cName, 1
            End If
            If gName <> "" And UCase(gName) <> "LO?I GI?NG" And UCase(gName) <> "MAKOTO" Then
                If Not dictGiong.exists(gName) Then dictGiong.Add gName, 1
            End If
        Next i
    End If
    
    If Not wsDT Is Nothing Then
        lastR = wsDT.Cells(wsDT.Rows.Count, "C").End(xlUp).Row
        For i = 2 To lastR
            cName = Trim(wsDT.Cells(i, 3).Value)
            gName = Trim(wsDT.Cells(i, 6).Value)
            If HopLeTenKhachHang(cName) Then
                If Not dictCust.exists(cName) Then dictCust.Add cName, 1
            End If
            If gName <> "" And UCase(gName) <> "LO?I GI?NG" And UCase(gName) <> "MAKOTO" Then
                If Not dictGiong.exists(gName) Then dictGiong.Add gName, 1
            End If
        Next i
    End If
    
    Me.cboKhachHang.AddItem "Kh" & ChrW(225) & "ch l" & ChrW(7867)
    Me.cboLoaiGiong.AddItem "Makoto"
    
    For Each key In dictCust.Keys
        Me.cboKhachHang.AddItem key
    Next key
    
    For Each key In dictGiong.Keys
        Me.cboLoaiGiong.AddItem key
    Next key
    On Error GoTo 0
End Sub

Private Function HopLeTenKhachHang(ByVal txt As String) As Boolean
    txt = Trim(txt)
    If txt = "" Then HopLeTenKhachHang = False: Exit Function
    Dim uTxt As String: uTxt = UCase(txt)
    If uTxt = "KHÁCH HÀNG:" Or uTxt = "KHÁCH HÀNG" Or uTxt = "KHÁCH L?" Or uTxt = "KHACH LE" Or _
       uTxt = "S? ÐI?N THO?I:" Or uTxt = "Ð?A CH? GIÁO :" Or uTxt = "Ð?A CH?:" Or _
       uTxt = "NGU?I GIAO HÀNG" Or uTxt = "(KÝ, GHI RÕ H? TÊN)" Or _
       InStr(1, uTxt, "THÔNG TIN TÀI KHO?N", vbTextCompare) > 0 Or _
       InStr(1, uTxt, "NGÀY GIAO", vbTextCompare) > 0 Then
        HopLeTenKhachHang = False
    Else
        HopLeTenKhachHang = True
    End If
End Function

Private Sub cboKhachHang_Change()
    If isInitializing Or isFormatting Then Exit Sub
    Call CapNhatCongNoVaGiamGia
End Sub

Private Sub CapNhatCongNoVaGiamGia()
    If isInitializing Then Exit Sub
    On Error Resume Next
    Dim wsDH As Worksheet
    Dim lastR As Long, r As Long
    Dim custName As String, rowName As String
    Dim tongNoCu As Double, tongGoc As Double, tienGiam As Double, phanTramGiam As Double
    Dim lastFoundRow As Long
    Dim foundSDT As String, foundDiaChi As String
    
    custName = Trim(Me.cboKhachHang.Text)
    
    If custName = "" Or UCase(custName) = "KHÁCH L?" Or UCase(custName) = "Kh" & ChrW(225) & "ch l" & ChrW(7867) Or UCase(custName) = "KHACH LE" Then
        isFormatting = True
        Me.txtSDT.Text = ""
        Me.txtDiaChi.Text = ""
        Me.txtCongNo.Text = "0"
        Me.txtGiamGia.Text = "0"
        isFormatting = False
        Me.btnDatTruoc.Enabled = False
        Me.btnDatTruoc.ForeColor = RGB(160, 160, 160)
        Exit Sub
    Else
        Me.btnDatTruoc.Enabled = True
        Me.btnDatTruoc.ForeColor = RGB(0, 0, 0)
    End If
    
    Set wsDH = GetSheetByName("Chi tiet dat hang")
    If Not wsDH Is Nothing And custName <> "" Then
        lastR = wsDH.Cells(wsDH.Rows.Count, "B").End(xlUp).Row
        tongNoCu = 0: lastFoundRow = 0
        
        For r = 3 To lastR
            If Trim(wsDH.Cells(r, 2).Value) <> "" Then
                rowName = Trim(wsDH.Cells(r, 2).Value)
                If UCase(rowName) = UCase(custName) Then
                    tongNoCu = tongNoCu + GetNum(wsDH.Cells(r, 15).Value)
                    lastFoundRow = r
                End If
            End If
        Next r
        
        If lastFoundRow > 0 Then
            foundSDT = Trim(wsDH.Cells(lastFoundRow, 3).Value)
            foundDiaChi = Trim(wsDH.Cells(lastFoundRow, 4).Value)
            
            If Not Dang_Sua_Dat_Truoc Then
                isFormatting = True
                Me.txtSDT.Text = foundSDT
                Me.txtDiaChi.Text = foundDiaChi
                isFormatting = False
            End If
            
            tongGoc = GetNum(wsDH.Cells(lastFoundRow, 10).Value)
            tienGiam = GetNum(wsDH.Cells(lastFoundRow, 14).Value)
            If tongGoc > 0 And tienGiam > 0 Then
                phanTramGiam = Round((tienGiam / tongGoc) * 100, 2)
                Dim strGiam As String: strGiam = Replace(CStr(phanTramGiam), ",", ".")
                Do While (Right(strGiam, 1) = "." Or Right(strGiam, 1) = "0") And InStr(strGiam, ".") > 0
                    strGiam = Left(strGiam, Len(strGiam) - 1)
                Loop
                If Not Dang_Sua_Dat_Truoc Then Me.txtGiamGia.Text = strGiam
            Else
                If Not Dang_Sua_Dat_Truoc Then Me.txtGiamGia.Text = "0"
            End If
        Else
            If Not Dang_Sua_Dat_Truoc Then
                isFormatting = True
                Me.txtSDT.Text = ""
                Me.txtDiaChi.Text = ""
                Me.txtGiamGia.Text = "0"
                isFormatting = False
            End If
            Me.txtCongNo.Text = "0"
        End If
        Me.txtCongNo.Text = Format(tongNoCu, "#,##0")
    End If
    On Error GoTo 0
End Sub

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

Private Sub btnDatTruoc_Click()
    On Error Resume Next
    Dim wsDT As Worksheet, wsPGH As Worksheet
    Dim startR As Long, endR As Long, lastR As Long, i As Long, currR As Long
    Dim strNgayDatClean As String, strNgayGiaoClean As String
    Dim custName As String
    
    custName = Trim(Me.cboKhachHang.Text)
    If custName = "" Or UCase(custName) = "KHÁCH L?" Or UCase(custName) = "Kh" & ChrW(225) & "ch l" & ChrW(7867) Then
        MsgBox "Khach le khong the dat truoc!", vbExclamation, "Thong Bao"
        Exit Sub
    End If
    
    If Me.lstChiTiet.ListCount <= 1 Then
        MsgBox "Phieu khong co san pham nao de dat truoc!", vbExclamation, "Thong Bao"
        Exit Sub
    End If
    
    If Dang_Sua_Dat_Truoc And TargetRowDatTruoc > 0 Then
        Set wsDT = GetSheetByName("dat truoc")
        If wsDT Is Nothing Then Exit Sub
        
        startR = TargetRowDatTruoc: endR = startR
        lastR = wsDT.Cells(wsDT.Rows.Count, "F").End(xlUp).Row
        
        Do While endR + 1 <= lastR
            If Trim(wsDT.Cells(endR + 1, 1).Value) <> "" Or Trim(wsDT.Cells(endR + 1, 3).Value) <> "" Then Exit Do
            If Trim(wsDT.Cells(endR + 1, 6).Value) = "" Then Exit Do
            endR = endR + 1
        Loop
        
        wsDT.Rows(startR & ":" & endR).Delete Shift:=xlUp
        
        strNgayDatClean = Format(Date, "dd/mm/yyyy")
        strNgayGiaoClean = Format(ParseVNDateLocal(Me.txtNgayGiao.Text), "dd/mm/yyyy")
        
        For i = 1 To Me.lstChiTiet.ListCount - 1
            currR = startR + i - 1
            wsDT.Rows(currR).Insert Shift:=xlDown
            
            If i = 1 Then
                wsDT.Cells(currR, 1).NumberFormat = "@": wsDT.Cells(currR, 1).Value = "'" & strNgayDatClean
                wsDT.Cells(currR, 2).NumberFormat = "@": wsDT.Cells(currR, 2).Value = "'" & strNgayGiaoClean
                wsDT.Cells(currR, 3).Value = Me.cboKhachHang.Text
                wsDT.Cells(currR, 4).Value = "'" & Me.txtSDT.Text
                wsDT.Cells(currR, 5).Value = Me.txtDiaChi.Text
                wsDT.Cells(currR, 9).Value = GetNum(Me.txtTienCoc.Text)
                wsDT.Cells(currR, 10).Value = val(Replace(Me.txtGiamGia.Text, ",", ".")) ' GI? NGUYÊN GI?M GIÁ C?T J
            Else
                wsDT.Cells(currR, 1).Value = ""
                wsDT.Cells(currR, 2).Value = ""
                wsDT.Cells(currR, 3).Value = ""
                wsDT.Cells(currR, 4).Value = ""
                wsDT.Cells(currR, 5).Value = ""
                wsDT.Cells(currR, 9).Value = ""
                wsDT.Cells(currR, 10).Value = ""
            End If
            
            wsDT.Cells(currR, 6).Value = Trim(Me.lstChiTiet.List(i, 1)) ' Lo?i gi?ng
            wsDT.Cells(currR, 7).Value = GetNum(Me.lstChiTiet.List(i, 2)) ' S? lý?ng
            wsDT.Cells(currR, 8).Value = GetNum(Me.lstChiTiet.List(i, 4)) ' Ðõn giá
            wsDT.Cells(currR, 11).Value = Trim(Me.lstChiTiet.List(i, 3))  ' Ð? S?A: LÝU ÐVT VÀO C?T K (C?T 11) Ð? KHÔNG ÐÈ LÊN C?T J
        Next i
        
        MsgBox "Da cap nhat don hang dat truoc thanh cong!", vbInformation, "Thong Bao"
        Dang_Sua_Dat_Truoc = False
        TargetRowDatTruoc = 0
        Unload Me
        frmTraCuuDatTruoc.Show
        Exit Sub
    End If
    
    Set wsPGH = GetSheetPhieuGiaoHang()
    If Not wsPGH Is Nothing Then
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
        wsPGH.Range("E6").Value = "Ngày giao: " & Format(ParseVNDateLocal(Me.txtNgayGiao.Text), "dd/mm/yyyy")
        wsPGH.Range("C7").Value = Trim(Me.cboKhachHang.Text)
        wsPGH.Range("C8").Value = Trim(Me.txtSDT.Text)
        wsPGH.Range("C9").Value = Trim(Me.txtDiaChi.Text)
        wsPGH.Range("H19").Value = GetNum(Me.txtTienCoc.Text)
        
        startR = 13
        For i = 1 To Me.lstChiTiet.ListCount - 1
            wsPGH.Cells(startR, "B").Value = i
            wsPGH.Cells(startR, "C").Value = Trim(Me.lstChiTiet.List(i, 1))
            wsPGH.Cells(startR, "D").Value = GetNum(Me.lstChiTiet.List(i, 2))
            wsPGH.Cells(startR, "E").Value = Trim(Me.lstChiTiet.List(i, 3))
            wsPGH.Cells(startR, "G").Value = GetNum(Me.lstChiTiet.List(i, 4))
            wsPGH.Cells(startR, "H").Value = GetNum(Me.lstChiTiet.List(i, 5))
            
            startR = startR + 1
            If startR > 17 Then Exit For
        Next i
    End If
    
    frmDatTruoc.Show
    On Error GoTo 0
End Sub

Private Sub btnLuuVaIn_Click()
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    On Error Resume Next
    Dim wsDH As Worksheet, wsPGH As Worksheet, wsDT As Worksheet
    Dim rDH As Long, startR As Long, i As Long
    Dim sLuong As Double, dGia As Double, tTien As Double
    Dim tongTienGoc As Double, phanTramGiam As Double, tienGiam As Double
    Dim tTienSauGiam As Double, tCoc As Double, cLai As Double
    Dim custName As String, strNgayGiao As String
    Dim pdfFolder As String, pdfFile As String
    
    If Me.lstChiTiet.ListCount <= 1 Then
        MsgBox "Vui long nhap it nhat 1 san pham!", vbExclamation, "Thong Bao"
        Exit Sub
    End If
    
    custName = Trim(Me.cboKhachHang.Text)
    
    tongTienGoc = 0
    For i = 1 To Me.lstChiTiet.ListCount - 1
        tongTienGoc = tongTienGoc + GetNum(Me.lstChiTiet.List(i, 5))
    Next i
    
    phanTramGiam = val(Replace(Me.txtGiamGia.Text, ",", "."))
    tienGiam = tongTienGoc * (phanTramGiam / 100)
    tTienSauGiam = tongTienGoc - tienGiam
    tCoc = GetNum(Me.txtTienCoc.Text)
    cLai = GetNum(Me.txtConLai.Text)
    
    If custName = "" Or custName = "Kh" & ChrW(225) & "ch l" & ChrW(7867) Or custName = "Khách l?" Then
        If cLai <> 0 Then
            MsgBox "Khach le bat buoc phai thanh toan du 100%!", vbExclamation, "Thong Bao"
            Me.txtTienCoc.SetFocus
            Exit Sub
        End If
    End If
    
    strNgayGiao = Format(ParseVNDateLocal(Me.txtNgayGiao.Text), "dd/mm/yyyy")
    
    Set wsDH = GetSheetByName("Chi tiet dat hang")
    Set wsPGH = GetSheetPhieuGiaoHang()
    
    If Not wsDH Is Nothing Then
        rDH = wsDH.Cells(wsDH.Rows.Count, "E").End(xlUp).Row + 1
        If rDH < 3 Then rDH = 3
        
        For i = 1 To Me.lstChiTiet.ListCount - 1
            sLuong = GetNum(Me.lstChiTiet.List(i, 2))
            dGia = GetNum(Me.lstChiTiet.List(i, 4))
            tTien = GetNum(Me.lstChiTiet.List(i, 5))
            
            wsDH.Cells(rDH, 1).NumberFormat = "@": wsDH.Cells(rDH, 1).Value = "'" & strNgayGiao
            wsDH.Cells(rDH, 2).Value = custName
            wsDH.Cells(rDH, 3).Value = "'" & Me.txtSDT.Text
            wsDH.Cells(rDH, 4).Value = Me.txtDiaChi.Text
            wsDH.Cells(rDH, 5).Value = Trim(Me.lstChiTiet.List(i, 1))
            wsDH.Cells(rDH, 6).Value = sLuong
            wsDH.Cells(rDH, 7).Value = Trim(Me.lstChiTiet.List(i, 3))
            wsDH.Cells(rDH, 8).Value = dGia
            wsDH.Cells(rDH, 9).Value = tTien
            
            If i = 1 Then
                wsDH.Cells(rDH, 10).Value = tongTienGoc
                wsDH.Cells(rDH, 11).Value = tCoc
                wsDH.Cells(rDH, 14).Value = tienGiam
                wsDH.Cells(rDH, 15).Value = cLai
                wsDH.Cells(rDH, 17).NumberFormat = "@": wsDH.Cells(rDH, 17).Value = "'" & strNgayGiao
            End If
            rDH = rDH + 1
        Next i
    End If
    
    If Not wsPGH Is Nothing Then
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
        
        wsPGH.Range("E6").NumberFormat = "@": wsPGH.Range("E6").Value = "Ngày giao: " & strNgayGiao
        wsPGH.Range("C7").Value = custName
        wsPGH.Range("C8").Value = Me.txtSDT.Text
        wsPGH.Range("C9").Value = Me.txtDiaChi.Text
        
        startR = 13
        For i = 1 To Me.lstChiTiet.ListCount - 1
            wsPGH.Cells(startR, "B").Value = i
            wsPGH.Cells(startR, "C").Value = Trim(Me.lstChiTiet.List(i, 1))
            wsPGH.Cells(startR, "D").Value = GetNum(Me.lstChiTiet.List(i, 2))
            wsPGH.Cells(startR, "E").Value = Trim(Me.lstChiTiet.List(i, 3))
            wsPGH.Cells(startR, "G").Value = GetNum(Me.lstChiTiet.List(i, 4))
            wsPGH.Cells(startR, "H").Value = GetNum(Me.lstChiTiet.List(i, 5))
            
            startR = startR + 1
            If startR > 17 Then Exit For
        Next i
        
        wsPGH.Range("H18").Value = tTienSauGiam
        wsPGH.Range("H19").Value = tCoc
        
        On Error Resume Next
        pdfFolder = Replace(Replace(ThisWorkbook.Names("PDFExportPath").RefersTo, "=", ""), """", "")
        On Error GoTo 0
        
        Dim fsoPDF As Object
        Set fsoPDF = CreateObject("Scripting.FileSystemObject")
        If pdfFolder = "" Or Not fsoPDF.FolderExists(pdfFolder) Then
            pdfFolder = ThisWorkbook.Path & "\"
        End If
        
        If Right(pdfFolder, 1) <> "\" Then pdfFolder = pdfFolder & "\"
        If Not fsoPDF.FolderExists(pdfFolder) Then
            fsoPDF.CreateFolder pdfFolder
        End If
        
        pdfFile = pdfFolder & "PhieuGiaoHang_" & Format(Now, "ddmmyy_hhmmss") & ".pdf"
        
        wsPGH.ExportAsFixedFormat Type:=xlTypePDF, fileName:=pdfFile, Quality:=xlQualityStandard, OpenAfterPublish:=True
                    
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
    
    If Dang_Sua_Dat_Truoc And TargetRowDatTruoc > 0 Then
        Set wsDT = GetSheetByName("dat truoc")
        If Not wsDT Is Nothing Then
            Dim sR As Long, eR As Long
            sR = TargetRowDatTruoc: eR = sR
            lastR = wsDT.Cells(wsDT.Rows.Count, "F").End(xlUp).Row
            
            Do While eR + 1 <= lastR
                If Trim(wsDT.Cells(eR + 1, 1).Value) <> "" Or Trim(wsDT.Cells(eR + 1, 3).Value) <> "" Then Exit Do
                If Trim(wsDT.Cells(eR + 1, 6).Value) <> "" Then Exit Do
                eR = eR + 1
            Loop
            
            wsDT.Rows(sR & ":" & eR).Delete Shift:=xlUp
        End If
        
        MsgBox "Da giao hang va chuyen don dat truoc thanh don hang thanh cong!", vbInformation, "Thong Bao"
        Dang_Sua_Dat_Truoc = False
        TargetRowDatTruoc = 0
        Unload Me
        On Error Resume Next
        Unload frmTraCuuDatTruoc
        On Error GoTo 0
        frmTraCuuDatTruoc.Show
        Exit Sub
    End If
    
    ThisWorkbook.Save
    MsgBox "Da luu don hang va xuat PDF thanh cong!", vbInformation, "Thong Bao"
    Call btnXoa_Click
    On Error GoTo 0
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
End Sub

Private Sub btnQuayLai_Click()
    If Dang_Sua_Dat_Truoc Then
        Dang_Sua_Dat_Truoc = False
        TargetRowDatTruoc = 0
        Unload Me
        On Error Resume Next
        Unload frmTraCuuDatTruoc
        On Error GoTo 0
        frmTraCuuDatTruoc.Show
    Else
        Unload Me
    End If
End Sub

Private Sub btnXoa_Click()
    On Error Resume Next
    Me.cboKhachHang.Text = "Kh" & ChrW(225) & "ch l" & ChrW(7867)
    Me.cboLoaiGiong.Text = "Makoto"
    Me.txtSDT.Text = ""
    Me.txtDiaChi.Text = ""
    Me.txtGhiChu.Text = ""
    Me.txtGiamGia.Text = "0"
    Me.txtTienCoc.Text = "0"
    Me.txtSoLuong.Text = ""
    Me.txtDonGia.Text = ""
    Me.txtDVT.Text = "Thiên"
    Call ResetBangChiTiet
    Call TinhTongTien
    On Error GoTo 0
End Sub

Private Function GetSheetByName(ByVal sheetNameKeyword As String) As Worksheet
    Dim ws As Worksheet
    On Error Resume Next
    For Each ws In ThisWorkbook.Worksheets
        If InStr(1, ws.name, sheetNameKeyword, vbTextCompare) > 0 Then
            Set GetSheetByName = ws
            Exit Function
        End If
    Next ws
    On Error GoTo 0
End Function

Private Function GetSheetPhieuGiaoHang() As Worksheet
    Dim ws As Worksheet
    On Error Resume Next
    Set GetSheetPhieuGiaoHang = ThisWorkbook.Sheets("Phieu Giao Hang")
    If GetSheetPhieuGiaoHang Is Nothing Then Set GetSheetPhieuGiaoHang = ThisWorkbook.Sheets("Phi?u Giao Hàng")
    If GetSheetPhieuGiaoHang Is Nothing Then
        For Each ws In ThisWorkbook.Worksheets
            If InStr(1, ws.name, "Phieu", vbTextCompare) > 0 Or InStr(1, ws.name, "Phi", vbTextCompare) > 0 Then
                Set GetSheetPhieuGiaoHang = ws
                Exit Function
            End If
        Next ws
    End If
    On Error GoTo 0
End Function

Private Sub ResetBangChiTiet()
    On Error Resume Next
    Dim lstW As Double
    lstW = Me.lstChiTiet.Width - 18
    If lstW < 400 Then lstW = 650
    
    With Me.lstChiTiet
        .Clear
        .ColumnCount = 6
        .ColumnWidths = CLng(lstW * 0.07) & ";" & CLng(lstW * 0.35) & ";" & CLng(lstW * 0.14) & ";" & CLng(lstW * 0.09) & ";" & CLng(lstW * 0.17) & ";" & CLng(lstW * 0.18)
        .AddItem "STT"
        .List(0, 1) = "Lo" & ChrW(7841) & "i gi" & ChrW(7889) & "ng"
        .List(0, 2) = "S" & ChrW(7889) & " l" & ChrW(432) & ChrW(7907) & "ng"
        .List(0, 3) = "ÐVT"
        .List(0, 4) = "Ð" & ChrW(417) & "n gi" & ChrW(225)
        .List(0, 5) = "Th" & ChrW(224) & "nh ti" & ChrW(7873) & "n"
    End With
    On Error GoTo 0
End Sub

Private Sub TinhTongTien()
    On Error Resume Next
    Dim i As Long, tongGoc As Double, phanTramGiam As Double, tienGiam As Double
    Dim tongSauGiam As Double, tCoc As Double, conLai As Double
    
    tongGoc = 0
    For i = 1 To Me.lstChiTiet.ListCount - 1
        tongGoc = tongGoc + GetNum(Me.lstChiTiet.List(i, 5))
    Next i
    
    phanTramGiam = val(Replace(Me.txtGiamGia.Text, ",", "."))
    If phanTramGiam < 0 Then phanTramGiam = 0
    
    tienGiam = tongGoc * (phanTramGiam / 100)
    tongSauGiam = tongGoc - tienGiam
    tCoc = GetNum(Me.txtTienCoc.Text)
    conLai = tongSauGiam - tCoc
    
    Me.txtTongTien.Text = Format(tongSauGiam, "#,##0")
    Me.txtConLai.Text = Format(conLai, "#,##0")
    On Error GoTo 0
End Sub

Private Sub txtDonGia_Change()
    If isFormatting Or isInitializing Then Exit Sub
    On Error Resume Next
    isFormatting = True
    Dim nVal As Double, rawText As String
    rawText = Me.txtDonGia.Text
    nVal = GetNum(rawText)
    If rawText <> "" Then
        If nVal = 0 Then Me.txtDonGia.Text = "" Else Me.txtDonGia.Text = Format(nVal, "#,##0")
    End If
    isFormatting = False
    On Error GoTo 0
End Sub

Private Sub txtGiamGia_Change()
    If isFormatting Or isInitializing Then Exit Sub
    Call TinhTongTien
End Sub

Private Sub txtTienCoc_Change()
    If isFormatting Or isInitializing Then Exit Sub
    On Error Resume Next
    isFormatting = True
    Dim nVal As Double
    nVal = GetNum(Me.txtTienCoc.Text)
    If nVal > 0 Then Me.txtTienCoc.Text = Format(nVal, "#,##0") Else Me.txtTienCoc.Text = "0"
    Call TinhTongTien
    isFormatting = False
    On Error GoTo 0
End Sub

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

Private Function ParseVNDateLocal(ByVal txtInput As String) As Date
    Dim s() As String
    Dim d As Integer, M As Integer, Y As Integer
    On Error Resume Next
    txtInput = Trim(txtInput)
    If InStr(txtInput, "/") > 0 Then
        s = Split(txtInput, "/")
        If UBound(s) = 2 Then
            d = val(s(0)): M = val(s(1)): Y = val(s(2))
            If d > 0 And M > 0 And Y > 0 Then
                ParseVNDateLocal = DateSerial(Y, M, d)
                Exit Function
            End If
        End If
    End If
    If IsDate(txtInput) Then ParseVNDateLocal = CDate(txtInput) Else ParseVNDateLocal = Date
    On Error GoTo 0
End Function

Private Sub txtNgayGiao_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    On Error Resume Next
    Set frmCalendar.TargetTextBox = Me.txtNgayGiao
    frmCalendar.Show
    On Error GoTo 0
End Sub


' =========================================================================
' KH?I THU?T TOÁN ÂM L?CH SAO CHÉP Y H?T T? frmCalendar Ð? Ð?NG B? 100%
' =========================================================================

Private Function GetJulianDay(ByVal d As Long, ByVal M As Long, ByVal Y As Long) As Long
    If M <= 2 Then
        Y = Y - 1
        M = M + 12
    End If
    Dim a As Long, b As Long
    a = Fix(Y / 100)
    b = 2 - a + Fix(a / 4)
    GetJulianDay = Fix(365.25 * (Y + 4716)) + Fix(30.6001 * (M + 1)) + d + b - 1524
End Function

Private Function GetNewMoonDay(ByVal k As Long, ByVal timeZone As Double) As Long
    Dim T As Double, T2 As Double, T3 As Double, dr As Double
    Dim Jd1 As Double, M As Double, Mpr As Double, F As Double, C As Double, jdn As Double
    dr = 3.14159265358979 / 180#
    T = k / 1236.85
    T2 = T * T: T3 = T2 * T
    Jd1 = 2415020.75933 + 29.53058868 * k + 0.0001178 * T2 - 0.000000155 * T3
    M = 359.2242 + 29.10535608 * k - 0.0000333 * T2
    Mpr = 306.0253 + 385.81691806 * k + 0.0107306 * T2
    F = 21.2964 + 390.67050646 * k - 0.0016528 * T2
    C = (0.1734 - 0.000393 * T) * Sin(M * dr) + 0.0021 * Sin(2 * M * dr) _
        - 0.4068 * Sin(Mpr * dr) + 0.0161 * Sin(2 * Mpr * dr) _
        - 0.0004 * Sin(3 * Mpr * dr) + 0.0104 * Sin(2 * F * dr)
    jdn = Jd1 + C + 0.5 + timeZone / 24#
    GetNewMoonDay = Fix(jdn)
End Function

Private Function GetSunLongitude(ByVal jdn As Long, ByVal timeZone As Double) As Long
    Dim T As Double, T2 As Double, dr As Double, L0 As Double, DL As Double, L As Double
    dr = 3.14159265358979 / 180#
    T = (jdn - 0.5 - timeZone / 24# - 2451545#) / 36525#
    T2 = T * T
    L0 = 280.46645 + 36000.76983 * T + 0.0003032 * T2
    DL = (1.9146 - 0.004817 * T - 0.000014 * T2) * Sin((357.5291 + 35999.0503 * T) * dr) _
       + (0.019993 - 0.000101 * T) * Sin((2 * (357.5291 + 35999.0503 * T)) * dr) + 0.000289 * Sin((3 * (357.5291 + 35999.0503 * T)) * dr)
    L = L0 + DL
    L = L - 360# * Fix(L / 360#)
    GetSunLongitude = Fix(L / 30#)
End Function

Private Function getLunarMonth11(ByVal yy As Long, ByVal timeZone As Double) As Long
    Dim k As Long, nm As Long, sunLong As Long
    Dim jdn As Long
    jdn = GetJulianDay(31, 12, yy)
    k = Fix((jdn - 2415021#) / 29.530588853)
    nm = GetNewMoonDay(k, timeZone)
    sunLong = GetSunLongitude(nm, timeZone)
    If sunLong >= 9 Then
        nm = GetNewMoonDay(k - 1, timeZone)
    End If
    getLunarMonth11 = nm
End Function

Private Sub ConvertSolarToLunarVN(ByVal dd As Long, ByVal mm As Long, ByVal yy As Long, _
                                  ByRef lDay As Integer, ByRef lMonth As Integer, ByRef lYear As Integer, ByRef isLeap As Boolean)
    On Error Resume Next
    Dim timeZone As Double: timeZone = 7#
    Dim dayNumber As Long, k As Long
    Dim monthStart As Long, a11 As Long, b11 As Long
    Dim lYear1 As Long
    
    dayNumber = GetJulianDay(dd, mm, yy)
    k = Fix((dayNumber - 2415021#) / 29.530588853)
    monthStart = GetNewMoonDay(k, timeZone)
    If monthStart > dayNumber Then
        monthStart = GetNewMoonDay(k - 1, timeZone)
        k = k - 1
    End If
    
    lDay = dayNumber - monthStart + 1
    
    a11 = getLunarMonth11(yy, timeZone)
    If monthStart >= a11 Then
        lYear1 = yy
        b11 = getLunarMonth11(yy + 1, timeZone)
    Else
        lYear1 = yy - 1
        b11 = a11
        a11 = getLunarMonth11(yy - 1, timeZone)
    End If
    
    lYear = lYear1
    
    Dim k11 As Long, k11_next As Long, off As Long
    k11 = Fix((a11 - 2415021#) / 29.530588853 + 0.5)
    off = k - k11
    
    k11_next = Fix((b11 - 2415021#) / 29.530588853 + 0.5)
    
    Dim isLeapYear As Boolean
    If (k11_next - k11) = 13 Then isLeapYear = True Else isLeapYear = False
    
    Dim leapOff As Long: leapOff = 0
    If isLeapYear Then
        Dim i As Long, nm1 As Long, nm2 As Long, sl1 As Long, sl2 As Long
        For i = 1 To 13
            nm1 = GetNewMoonDay(k11 + i - 1, timeZone)
            nm2 = GetNewMoonDay(k11 + i, timeZone)
            sl1 = GetSunLongitude(nm1, timeZone)
            sl2 = GetSunLongitude(nm2, timeZone)
            If sl1 = sl2 Then
                leapOff = i
                Exit For
            End If
        Next i
    End If
    
    If isLeapYear And leapOff > 0 And off >= leapOff Then
        If off = leapOff Then
            isLeap = True
            lMonth = off - 1
        Else
            isLeap = False
            lMonth = off - 1
        End If
    Else
        isLeap = False
        lMonth = off
    End If
    
    lMonth = lMonth + 11
    If lMonth > 12 Then lMonth = lMonth - 12
    If lMonth > 12 Then lMonth = lMonth - 12
    On Error GoTo 0
End Sub

