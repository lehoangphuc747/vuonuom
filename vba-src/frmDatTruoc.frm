Attribute VB_Name = "frmDatTruoc"
Attribute VB_Base = "0{A469EF9A-3622-4AB5-A8D8-EAB7FF20B1E3}{9B6E929F-F501-44A6-AC49-FE7011476D24}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
' =========================================================================
' CODE HOÀN CH?NH FORM Ð?T TRU?C (frmDatTruoc) - ÐÃ THÊM GI?M GIÁ VÀO C?T J
' =========================================================================

Private Sub lblDienThoai_Click()

End Sub

' SU KIEN KHI NGUOI DUNG NHAN CHUOT VAO O NGAY GIAO DE CHON LICH
Private Sub txtNgayGiao_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    On Error Resume Next
    
    ' 1. Dinh tuyen cho lich biet phai tra ngay ve dung o txtNgayGiao cua Form nay
    Set frmCalendar.TargetTextBox = Me.txtNgayGiao
    
    ' 2. Bat form lich len
    frmCalendar.Show
    
    On Error GoTo 0
End Sub

Private Sub UserForm_Initialize()
    Dim wsP As Worksheet
    Dim ngayPhieu As String, chuGoc As String
    
    Set wsP = ThisWorkbook.Sheets("Phieu Giao Hang")
    
    ' =========================================================================
    ' 1. GAN THONG TIN MA HOA UNICODE CHO CAC LABEL TRANH LOI FONT
    ' =========================================================================
    On Error Resume Next
    Me.lblKhachHang.Caption = "Kh" & ChrW(225) & "ch h" & ChrW(224) & "ng: " & wsP.Range("C7").Value
    Me.lblDienThoai.Caption = "S" & ChrW(7889) & " " & ChrW(273) & "i" & ChrW(7879) & "n tho" & ChrW(7841) & "i: " & wsP.Range("C8").Value
    Me.lblDiaChi.Caption = "Ð" & ChrW(7883) & "a ch" & ChrW(7881) & " giao: " & wsP.Range("C9").Value
    On Error GoTo 0
    
    ' =========================================================================
    ' 2. KIEM TRA BO NHO TAM O5 / NEU TRONG THI LAY NGAY HOM NAY TAI E6
    ' =========================================================================
    ngayPhieu = ""
    
    ' Neu o nho tam O5 co du lieu (Dang trong che do sua don)
    If Trim(wsP.Range("O5").Value) <> "" Then
        ngayPhieu = Trim(wsP.Range("O5").Text)
    Else
        ' Tao don moi tinh, boc ngay tu o E6 va thiet lap chuoi ngay thuan tuy
        chuGoc = Trim(wsP.Range("E6").Text)
        If InStr(chuGoc, ":") > 0 Then
            ngayPhieu = Trim(Mid(chuGoc, InStr(chuGoc, ":") + 1))
        Else
            ngayPhieu = chuGoc
        End If
    End If
    
    ' Dua gia tri ngay loc sach vao o nhap lieu tren Form
    If ngayPhieu <> "" Then
        Me.txtNgayGiao.Text = ngayPhieu
    Else
        Me.txtNgayGiao.Text = Format(Date, "dd/mm/yyyy")
    End If
End Sub

' NUT HUY BO
Private Sub btnHuy_Click()
    Unload Me
End Sub

' NUT XAC NHAN DAT TRUOC VA LUU DU LIEU (LUU GI?M GIÁ VÀO C?T J)
Private Sub btnXacNhan_Click()
    Dim wsPhieu As Worksheet, wsDatTruoc As Worksheet
    Dim r As Long, lastRow As Long, emptyRow As Long
    Dim isFirst As Boolean
    Dim sR As Long, eR As Long, delR As Long, countNewRows As Long
    Dim strNgayDatClean As String, strNgayGiaoClean As String
    
    Application.ScreenUpdating = False
    Set wsPhieu = ThisWorkbook.Sheets("Phieu Giao Hang")
    
    On Error Resume Next
    Set wsDatTruoc = ThisWorkbook.Sheets("dat truoc")
    On Error GoTo 0
    
    If wsDatTruoc Is Nothing Then
        Set wsDatTruoc = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
        wsDatTruoc.name = "dat truoc"
        ' M? r?ng m?ng tiêu d? c?t d?n J d? ch?a Gi?m giá
        wsDatTruoc.Range("A1:J1").Value = Array("Ngay dat truoc", "Ngay giao hang", "Khach hang", "So dien thoai", "Dia chi giao", "Loai giong", "So luong", "Don gia", "Tien coc / Da thanh toan", "Giam gia")
        wsDatTruoc.Rows(1).Font.Bold = True
    End If
    
    ' --- BUOC 1: DEM SO DONG MOI SE DUOC THEM VAO ---
    countNewRows = 0
    For r = 13 To 17
        If Trim(wsPhieu.Cells(r, "C").Value) <> "" And InStr(UCase(Trim(wsPhieu.Cells(r, "C").Value)), "LOAI") = 0 Then
            countNewRows = countNewRows + 1
        End If
    Next r
    
    If countNewRows = 0 Then
        MsgBox "Phieu khong co san pham nao de luu!", vbExclamation, "Thong Bao"
        Application.ScreenUpdating = True
        Exit Sub
    End If
    
    ' --- BUOC 2: DINH VI VA XU LY XOA/CHEN DONG NEU DANG SUA DON CU ---
    If Dang_Sua_Dat_Truoc And Dong_Dat_Truoc_Dang_Xu_Ly > 0 Then
        sR = Dong_Dat_Truoc_Dang_Xu_Ly
        eR = sR
        Do While eR < wsDatTruoc.Cells(wsDatTruoc.Rows.Count, "F").End(xlUp).Row And wsDatTruoc.Cells(eR + 1, 1).Value = "" And wsDatTruoc.Cells(eR + 1, 6).Value <> ""
            eR = eR + 1
        Loop
        
        ' Xoa cum dong cu truoc de lam trong dung vi tri do
        For delR = eR To sR Step -1
            wsDatTruoc.Rows(delR).Delete
        Next delR
        
        ' Chen dung so hang trong moi vao dung vi tri vua xoa de don nguoi khac xuong
        For i = 1 To countNewRows
            wsDatTruoc.Rows(sR).Insert Shift:=xlDown
        Next i
        
        ' Gan diem bat dau viet du lieu chinh la vi tri sR vua don trong
        emptyRow = sR
    Else
        ' Neu la don tao moi tinh, ghi xuong cuoi sheet nhu binh thuong
        lastRow = wsDatTruoc.Cells(wsDatTruoc.Rows.Count, "F").End(xlUp).Row
        If lastRow < 1 Then lastRow = 1
        emptyRow = lastRow + 1
    End If
    
    ' --- CHU?N HÓA CHU?I NGÀY Ð?T VÀ NGÀY GIAO THEO D?NG dd/mm/yyyy ---
    strNgayDatClean = Format(Date, "dd/mm/yyyy")
    strNgayGiaoClean = Format(ParseVNDateLocal(Me.txtNgayGiao.Text), "dd/mm/yyyy")
    
    ' --- BUOC 3: TIEN HANH GHI DU LIEU VAO SHEET DAT TRUOC ---
    isFirst = True
    For r = 13 To 17
        Dim cellVal As String
        cellVal = Trim(wsPhieu.Cells(r, "C").Value)
        
        If cellVal <> "" And InStr(UCase(cellVal), "LOAI") = 0 Then
            If isFirst Then
                wsDatTruoc.Cells(emptyRow, 1).NumberFormat = "@"
                wsDatTruoc.Cells(emptyRow, 1).Value = "'" & strNgayDatClean
                
                wsDatTruoc.Cells(emptyRow, 2).NumberFormat = "@"
                wsDatTruoc.Cells(emptyRow, 2).Value = "'" & strNgayGiaoClean
                
                wsDatTruoc.Cells(emptyRow, 3).Value = wsPhieu.Range("C7").Value
                wsDatTruoc.Cells(emptyRow, 4).Value = "'" & wsPhieu.Range("C8").Value
                wsDatTruoc.Cells(emptyRow, 5).Value = wsPhieu.Range("C9").Value
                wsDatTruoc.Cells(emptyRow, 9).Value = wsPhieu.Range("H19").Value
                
                ' L?Y GIÁ TR? GI?M GIÁ T? FORM GIAO HÀNG LUU VÀO C?T J
                On Error Resume Next
                wsDatTruoc.Cells(emptyRow, 10).Value = val(Replace(frmGiaoHang.txtGiamGia.Text, ",", "."))
                On Error GoTo 0
                
                isFirst = False
            Else
                wsDatTruoc.Cells(emptyRow, 1).Value = ""
                wsDatTruoc.Cells(emptyRow, 2).Value = ""
                wsDatTruoc.Cells(emptyRow, 3).Value = ""
                wsDatTruoc.Cells(emptyRow, 4).Value = ""
                wsDatTruoc.Cells(emptyRow, 5).Value = ""
                wsDatTruoc.Cells(emptyRow, 9).Value = ""
                wsDatTruoc.Cells(emptyRow, 10).Value = "" ' Tr?ng các dòng s?n ph?m ph? phía du?i
            End If
            
            wsDatTruoc.Cells(emptyRow, 6).Value = wsPhieu.Cells(r, "C").Value
            wsDatTruoc.Cells(emptyRow, 7).Value = wsPhieu.Cells(r, "D").Value
            wsDatTruoc.Cells(emptyRow, 8).Value = wsPhieu.Cells(r, "G").Value
            
            emptyRow = emptyRow + 1
        End If
    Next r
    
    ' --- BUOC 4: DON DEP BO NHO VA RESET BIEN ---
    wsPhieu.Range("O5").ClearContents
    
    If Dang_Sua_Dat_Truoc Then
        Dong_Dat_Truoc_Dang_Xu_Ly = 0
        Dang_Sua_Dat_Truoc = False
        On Error Resume Next
        Unload frmMenuXuLyDatTruoc
        Unload frmTraCuuDatTruoc
        On Error GoTo 0
    End If
    
    wsPhieu.Activate
    Application.ScreenUpdating = True
    
    MsgBox "Da luu don hang dat truoc thanh cong!", vbInformation, "Thong Bao"
    Unload Me
    
    ' Tu dong lam sach phieu de don don tiep theo
    On Error Resume Next
    wsPhieu.Range("C7").MergeArea.ClearContents
    wsPhieu.Range("C8").MergeArea.ClearContents
    wsPhieu.Range("C9").MergeArea.ClearContents
    wsPhieu.Range("H19").MergeArea.ClearContents
    
    Dim rClear As Long
    For rClear = 13 To 17
        wsPhieu.Cells(rClear, 2).MergeArea.ClearContents
        wsPhieu.Cells(rClear, 3).MergeArea.ClearContents
        wsPhieu.Cells(rClear, 4).MergeArea.ClearContents
        wsPhieu.Cells(rClear, 5).MergeArea.ClearContents
        wsPhieu.Cells(rClear, 7).MergeArea.ClearContents
    Next rClear
    On Error GoTo 0
End Sub

' --- HÀM PH? BÓC TÁCH NGÀY CHU?N VI?T NAM ---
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
    If IsDate(txtInput) Then
        ParseVNDateLocal = CDate(txtInput)
    Else
        ParseVNDateLocal = Date
    End If
    On Error GoTo 0
End Function
