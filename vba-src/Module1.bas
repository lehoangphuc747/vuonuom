Attribute VB_Name = "Module1"
Public Dong_Dat_Truoc_Dang_Xu_Ly As Long
Public Dang_Sua_Dat_Truoc As Boolean ' Bien ghi nho ban dang trong che do sua don

Sub LuuPhieuGiaoHang()
    Dim wsPhieu As Worksheet
    Dim wsData As Worksheet
    Dim r As Long, lastRow As Long, emptyRow As Long
    Dim col As Integer
    Dim ngayGiaoRaw As String, ngayGiao As String
    Dim safeCustName As String
    Dim folderPath As String, pdfPath As String, fileName As String
    Dim i As Integer
    Dim isFirstItemOfInvoice As Boolean
    Dim checkRow As Long
    Dim daLuu As Boolean
    Dim ans As VbMsgBoxResult
    
    Dim sheetDate As String
    Dim sheetName As String
    Dim sheetPhone As String
    Dim phieuPhone As String
    
    ' 1. Khai bao cac Sheet (Sheet luu tru du lieu goc: Chi tiet dat hang)
    Set wsPhieu = ThisWorkbook.Sheets("Phieu Giao Hang")
    On Error Resume Next
    Set wsData = ThisWorkbook.Sheets("Chi tiet dat hang")
    On Error GoTo 0
    
    ' Neu chua co Sheet "Chi tiet dat hang", tu dong tao cau truc moi
    If wsData Is Nothing Then
        Set wsData = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
        wsData.name = "Chi tiet dat hang"
        
        ' Tao dong TONG CONG co dinh chua cong thuc tinh tong (HANG 1)
        wsData.Range("A1").Value = "T" & ChrW(7893) & "NG C" & ChrW(7896) & "NG"
        wsData.Range("A1:E1").Merge
        wsData.Range("A1").Font.Bold = True
        wsData.Range("A1").HorizontalAlignment = xlLeft
        
        ' Dat cong thuc SUM tu hang 3 cho cac cot can tong ket
        wsData.Range("F1").Formula = "=SUM(F3:F1048576)"  ' Tong So luong
        wsData.Range("I1").Formula = "=SUM(I3:I1048576)"  ' Tong Tien hang
        wsData.Range("J1").Formula = "=SUM(J3:J1048576)"  ' Tong Da thanh toan lan 1
        wsData.Range("K1").Formula = "=SUM(K3:K1048576)"  ' Tong Da thanh toan lan 2
        wsData.Range("L1").Formula = "=SUM(L3:L1048576)"  ' Tong Da thanh toan lan 3
        wsData.Range("M1").Formula = "=SUM(M3:M1048576)"  ' Tong Giam gia
        wsData.Range("N1").Formula = "=SUM(N3:N1048576)"  ' Tong Con lai
        wsData.Range("F1,I1,J1,K1,L1,M1,N1").Font.Bold = True
        
        ' Dinh dang mau nen xanh nhat cho dong Tong Cong (Hang 1)
        wsData.Range("A1:R1").Interior.Color = RGB(220, 230, 241)
        
        ' Tao dong tieu de chuan Unicode (HANG 2)
        wsData.Range("A2").Value = "Ng" & ChrW(224) & "y th" & ChrW(225) & "ng"
        wsData.Range("B2").Value = "Kh" & ChrW(225) & "ch h" & ChrW(224) & "ng"
        wsData.Range("C2").Value = "S" & ChrW(7889) & " " & ChrW(273) & "i" & ChrW(7879) & "n tho" & ChrW(7841) & "i"
        wsData.Range("D2").Value = ChrW(272) & ChrW(7883) & "a ch" & ChrW(7881)
        wsData.Range("E2").Value = "Lo" & ChrW(7841) & "i gi" & ChrW(7889) & "ng"
        wsData.Range("F2").Value = "S" & ChrW(7889) & " l" & ChrW(432) & ChrW(7907) & "ng"
        wsData.Range("G2").Value = ChrW(272) & ChrW(417) & "n gi" & ChrW(225)
        wsData.Range("H2").Value = "Th" & ChrW(224) & "n ti" & ChrW(7873) & "n"
        wsData.Range("I2").Value = "T" & ChrW(7893) & "ng ti" & ChrW(7873) & "n h" & ChrW(224) & "ng"
        wsData.Range("J2").Value = "Ð" & ChrW(227) & " thanh to" & ChrW(225) & "n l" & ChrW(7847) & "n 1"
        wsData.Range("K2").Value = "Ð" & ChrW(227) & " thanh to" & ChrW(225) & "n l" & ChrW(7847) & "n 2"
        wsData.Range("L2").Value = "Ð" & ChrW(227) & " thanh to" & ChrW(225) & "n l" & ChrW(7847) & "n 3"
        wsData.Range("M2").Value = "Gi" & ChrW(7843) & "m gi" & ChrW(225)
        wsData.Range("N2").Value = "C" & ChrW(242) & "n l" & ChrW(7841) & "i"
        wsData.Range("O2").Value = "Ghi ch" & ChrW(250)
        
        wsData.Range("P2").Value = "Ng" & ChrW(224) & "y thanh to" & ChrW(225) & "n l" & ChrW(7847) & "n 1"
        wsData.Range("Q2").Value = "Ng" & ChrW(224) & "y thanh to" & ChrW(225) & "n l" & ChrW(7847) & "n 2"
        wsData.Range("R2").Value = "Ng" & ChrW(224) & "y thanh to" & ChrW(225) & "n l" & ChrW(7847) & "n 3"
        
        wsData.Rows(2).Font.Bold = True
    End If
    
    ' 2. Tu dong quet tim ngay giao o hang 6
    ngayGiao = ""
    For col = 5 To 11
        ngayGiaoRaw = Trim(wsPhieu.Cells(6, col).Value)
        If ngayGiaoRaw <> "" Then
            If InStr(ngayGiaoRaw, ":") > 0 Then
                ngayGiao = Trim(Mid(ngayGiaoRaw, InStr(ngayGiaoRaw, ":") + 1))
            Else
                ngayGiao = ngayGiaoRaw
            End If
            Exit For
        End If
    Next col
    If ngayGiao = "" Then ngayGiao = Format(Date, "dd/mm/yyyy")
    
    ' Kiem tra neu ten Khach hang trong thi dung lai bao loi
    If Trim(wsPhieu.Range("C7").Value) = "" Then
        MsgBox "Vui long nhap ten Khach hang truoc khi luu!", vbExclamation, "Canh Bao"
        Exit Sub
    End If
    
    ' 3. BO KIEM TRA TRUNG LAP
    lastRow = wsData.Cells(wsData.Rows.Count, "E").End(xlUp).Row
    daLuu = False
    
    phieuPhone = Trim(wsPhieu.Range("C8").Value)
    If Left(phieuPhone, 1) = "'" Then phieuPhone = Mid(phieuPhone, 2)
    
    If lastRow >= 3 Then
        For checkRow = 3 To lastRow
            sheetDate = Trim(wsData.Cells(checkRow, 1).Text)
            If sheetDate = "" Then sheetDate = Trim(CStr(wsData.Cells(checkRow, 1).Value))
            
            sheetName = Trim(wsData.Cells(checkRow, 2).Value)
            sheetPhone = Trim(wsData.Cells(checkRow, 3).Value)
            If Left(sheetPhone, 1) = "'" Then sheetPhone = Mid(sheetPhone, 2)
            
            If (sheetDate = Trim(ngayGiao) Or InStr(sheetDate, Trim(ngayGiao)) > 0) And _
               sheetName = Trim(wsPhieu.Range("C7").Value) And _
               sheetPhone = phieuPhone Then
                daLuu = True
                Exit For
            End If
        Next checkRow
    End If
    
    ' Neu phat hien trung lap, hien popup canh bao nguoi dung
    If daLuu Then
        ans = MsgBox("Hoa don nay duoc luu truoc do!" & vbNewLine & _
                     "Ban co muon tiep tuc luu them mot ban nua khong?", _
                     vbQuestion + vbYesNo + vbDefaultButton2, "Canh Bao Trung Lap")
        If ans = vbNo Then Exit Sub
    End If
    
    ' 4. Xac dinh dong trong de bat dau chen du lieu moi vao sheet goc
    If lastRow < 2 Then lastRow = 2
    emptyRow = lastRow + 1
    
    ' Lay noi dung ghi chu o hang 9
    Dim ghiChu As String
    ghiChu = wsPhieu.Range("F9").Value
    If InStr(ghiChu, "Ghi ch" & ChrW(250)) > 0 Then
        ghiChu = wsPhieu.Range("G9").Value
    End If
    
    isFirstItemOfInvoice = True
    
    ' Kiem tra xem o tien coc (H19) co gia tri hay khong
    Dim checkPaidVal As Double
    checkPaidVal = val(wsPhieu.Range("H19").Value)
    
    ' 5. Duyet qua 5 dong san pham thuc te tren Phieu giao hang (Dong 13 den 17)
    For r = 13 To 17
        Dim cellVal As String
        cellVal = UCase(Trim(wsPhieu.Cells(r, "C").Value))
        
        ' Bo loc dong trong khong co ten loai giong
        If cellVal <> "" And InStr(cellVal, "LO") = 0 And InStr(cellVal, "GI") = 0 And InStr(cellVal, "STT") = 0 Then
            
            ' Neu la san pham dau tien cua don hang: Ghi nhan thong tin chung + cac cot tien tong cong
            If isFirstItemOfInvoice Then
                wsData.Cells(emptyRow, 1).Value = ngayGiao                       ' Ngay thang (A)
                wsData.Cells(emptyRow, 2).Value = wsPhieu.Range("C7").Value      ' Khach hang (B)
                wsData.Cells(emptyRow, 3).Value = "'" & wsPhieu.Range("C8").Value ' So dien thoai (C)
                wsData.Cells(emptyRow, 4).Value = wsPhieu.Range("C9").Value      ' Dia chi (D)
                
                ' Phan tien tong cong sang cac cot tuong ung
                wsData.Cells(emptyRow, 9).Value = wsPhieu.Range("H18").Value     ' Tong tien hang (I)
                wsData.Cells(emptyRow, 10).Value = wsPhieu.Range("H19").Value    ' Ða thanh toan lan 1 (J)
                wsData.Cells(emptyRow, 11).Value = ""                            ' Ða thanh toan lan 2 (K)
                wsData.Cells(emptyRow, 12).Value = ""                            ' Ða thanh toan lan 3 (L)
                wsData.Cells(emptyRow, 13).Value = ""                            ' Giam gia (M)
                
                ' TU ÐONG THEM NGÀY HÔM NAY VÀO COT P NEU Ô TIEN COC CÓ GIÁ TRÍ
                If checkPaidVal > 0 Then
                    wsData.Cells(emptyRow, 16).Value = Format(Date, "dd/mm/yyyy") ' Ghi ngay hom nay vao cot P
                Else
                    wsData.Cells(emptyRow, 16).Value = ""
                End If
                
                wsData.Cells(emptyRow, 17).Value = ""
                wsData.Cells(emptyRow, 18).Value = ""
                
                ' Cong thuc Con lai (Cot N) = Tong tien - Lan 1 - Lan 2 - Lan 3 - Giam gia
                wsData.Cells(emptyRow, 14).Formula = "=IF(I" & emptyRow & "="" "","""",I" & emptyRow & "-SUM(J" & emptyRow & ":M" & emptyRow & "))"
                
                isFirstItemOfInvoice = False
            Else
                ' Cac dong san pham tiep theo se de trong cac thong tin lap lai
                wsData.Cells(emptyRow, 1).Value = ""
                wsData.Cells(emptyRow, 2).Value = ""
                wsData.Cells(emptyRow, 3).Value = ""
                wsData.Cells(emptyRow, 4).Value = ""
                wsData.Cells(emptyRow, 9).Value = ""
                wsData.Cells(emptyRow, 10).Value = ""
                wsData.Cells(emptyRow, 11).Value = ""
                wsData.Cells(emptyRow, 12).Value = ""
                wsData.Cells(emptyRow, 13).Value = ""
                wsData.Cells(emptyRow, 14).Value = ""
                wsData.Cells(emptyRow, 16).Value = ""
                wsData.Cells(emptyRow, 17).Value = ""
                wsData.Cells(emptyRow, 18).Value = ""
            End If
            
            ' Ghi chi tiet vat tu cua tung mat hang sang sheet goc
            wsData.Cells(emptyRow, 5).Value = wsPhieu.Cells(r, "C").Value    ' Loai giong (E)
            wsData.Cells(emptyRow, 6).Value = wsPhieu.Cells(r, "D").Value    ' So luong (F)
            wsData.Cells(emptyRow, 7).Value = wsPhieu.Cells(r, "G").Value    ' Ðon gia (G)
            wsData.Cells(emptyRow, 8).Value = wsPhieu.Cells(r, "H").Value    ' Thanh tien (H)
            
            ' Ghi chu o cot cuoi cung (Cot O)
            wsData.Cells(emptyRow, 15).Value = ghiChu
            
            emptyRow = emptyRow + 1
        End If
    Next r
    
    ' 6. TU ÐONG XUAT FILE PDF
    If ThisWorkbook.Path = "" Then
        MsgBox "Vui long luu file Excel nay truoc khi xuat PDF!", vbCritical, "Loi"
        Exit Sub
    End If
    
    folderPath = ThisWorkbook.Path & "\PhieuGiaoHang_PDF"
    If Dir(folderPath, vbDirectory) = "" Then
        MkDir folderPath
    End If
    
    safeCustName = wsPhieu.Range("C7").Value
    For i = 1 To Len(safeCustName)
        If InStr("/\:*?""<>|", Mid(safeCustName, i, 1)) > 0 Then
            Mid(safeCustName, i, 1) = "_"
        End If
    Next i
    
    fileName = Replace(ngayGiao, "/", "-") & "_" & safeCustName & ".pdf"
    pdfPath = folderPath & "\" & fileName
    
    On Error Resume Next
    wsPhieu.ExportAsFixedFormat Type:=xlTypePDF, fileName:=pdfPath, Quality:=xlQualityStandard, _
        IncludeDocProperties:=True, IgnorePrintAreas:=False, OpenAfterPublish:=False
    
    If Err.Number <> 0 Then
        MsgBox "Loi khong xuat duoc file PDF. Hay kiem tra xem file PDF co dang mo khong!", vbCritical, "Loi"
    Else
        MsgBox "Da luu thong tin va xuat file PDF thanh cong!" & vbNewLine & "File PDF luu tai: " & pdfPath, vbInformation, "Thong Bao"
        
        ' =========================================================================
        ' CHUAN XAC: DOAN QUET XOA DON DAT TRUOC SAU KHI LUU PHIEU THANH CONG
        ' =========================================================================
        If Dong_Dat_Truoc_Dang_Xu_Ly > 0 Then
            Dim wsDT As Worksheet
            Dim sR As Long, eR As Long, delR As Long
            Set wsDT = ThisWorkbook.Sheets("dat truoc")
            
            sR = Dong_Dat_Truoc_Dang_Xu_Ly
            eR = sR
            ' Tim doan hang gop cua don hang dat truoc do
            Do While wsDT.Cells(eR + 1, 1).Value = "" And wsDT.Cells(eR + 1, 6).Value <> ""
                eR = eR + 1
            Loop
            
            ' Xoa cac dong tu duoi len de khong lech chi muc
            For delR = eR To sR Step -1
                wsDT.Rows(delR).Delete
            Next delR
            
            ' Reset bien ve 0 va Giai phong Form hoan toan khoi bo nho an
            Dong_Dat_Truoc_Dang_Xu_Ly = 0
            Dang_Sua_Dat_Truoc = False
            Unload frmMenuXuLyDatTruoc
            Unload frmTraCuuDatTruoc
        End If
        ' =========================================================================
        
        ' =========================================================
        ' TU ÐONG XÓA SACH DU LIEU TRÊN PHI?U Ð? ÐÓN ÐON M?I
        ' =========================================================
        wsPhieu.Range("C7").MergeArea.ClearContents   ' Xóa Khách hàng
        wsPhieu.Range("C8").MergeArea.ClearContents   ' Xóa So dien thoai
        wsPhieu.Range("C9").MergeArea.ClearContents   ' Xóa Ðia chi giao
        wsPhieu.Range("O5").ClearContents             ' Xoa sach o bo nho tam ngay giao
        
        Dim rClear As Long
        For rClear = 13 To 17
            wsPhieu.Cells(rClear, 2).MergeArea.ClearContents ' Xóa STT
            wsPhieu.Cells(rClear, 3).MergeArea.ClearContents ' Xóa Loai giong
            wsPhieu.Cells(rClear, 4).MergeArea.ClearContents ' Xóa So luong
            wsPhieu.Cells(rClear, 6).MergeArea.ClearContents ' Xóa ÐVT
            wsPhieu.Cells(rClear, 7).MergeArea.ClearContents ' Xóa Ðon gia
        Next rClear
        
        wsPhieu.Range("H19").MergeArea.ClearContents  ' Xóa tien coc
    End If
    On Error GoTo 0
    ' Làm m?i l?i d? li?u ngay l?p t?c sau khi luu don thành công
    On Error Resume Next
    If UserForm1.Visible Then Call UserForm1.ThucHienTraCuu(False)
    If frmNhanCong.Visible Then Call frmNhanCong.LoadDataNhanCong(False)
    On Error GoTo 0
End Sub

Sub HienThiBangTimKiem()
    frmMenuSearch.Show
End Sub

Sub Click_NutDatTruoc()
    Dim ans As VbMsgBoxResult
    
    ' 1. Kiem tra neu chua nhap ten khach hang thi chan lai luon
    If Trim(ThisWorkbook.Sheets("Phieu Giao Hang").Range("C7").Value) = "" Then
        MsgBox "Vui long nhap thong tin Khach hang truoc khi bam dat truoc!", vbExclamation, "Canh Bao"
        Exit Sub
    End If
    
    ' =========================================================================
    ' 2. CHE DO SUA DAT TRUOC: KHONG XOA SOM NUA, DE FORM TU DONG LAY DU LIEU CU
    ' =========================================================================
    If Dang_Sua_Dat_Truoc And Dong_Dat_Truoc_Dang_Xu_Ly > 0 Then
        ' Chi don thuan la bat Form len de hien thi thong tin, khong xoa hang tai day
        frmDatTruoc.Show
        Exit Sub
    End If
    ' =========================================================================
    
    ' 3. BAY CANH BAO CHO TRUONG HOP DAT HANG (Giu nguyen nhu cu)
    If Dong_Dat_Truoc_Dang_Xu_Ly > 0 Then
        ans = MsgBox("Cai nay hien dang o trong dat truoc roi!" & vbNewLine & _
                     "Ban co muon luu file moi khong?", _
                     vbQuestion + vbYesNo + vbDefaultButton2, "Thong Bao")
        If ans = vbNo Then Exit Sub
        Dong_Dat_Truoc_Dang_Xu_Ly = 0
    End If
    
    frmDatTruoc.Show
End Sub

' =========================================================================
' NÚT GIAO HÀNG (TRÊN SHEET BÁO CÁO): CH? DI CHUY?N TAB, GI? NGUYÊN DU LI?U CU
' =========================================================================
Sub Click_NutGiaoHang()
    ' Chi don thuan la active sheet Phieu Giao Hang de giu nguyen du lieu cu dang nhap do
    ThisWorkbook.Sheets("Phieu Giao Hang").Activate
End Sub
' =========================================================================
' NUT XOA (TREN SHEET PHIEU GIAO HANG): LAM MOI TOAN BO PHIEU VE TRANG TINH
' =========================================================================
Sub Click_NutXoaPhieu()
    Dim wsPhieu As Worksheet
    Dim rClear As Long
    Dim ans As VbMsgBoxResult
    
    ' Hoi xac nhan truoc khi xoa de tranh truong hop lo tay an nham
    ans = MsgBox("Ban co chac chan muon xoa toan bo du lieu dang nhap tren phieu de lam moi khong?", _
                 vbQuestion + vbYesNo + vbDefaultButton2, "Xac Nhan Lam Moi")
    If ans = vbNo Then Exit Sub
    
    Set wsPhieu = ThisWorkbook.Sheets("Phieu Giao Hang")
    
    ' Khoa man hinh de thao tac xoa muot ma khong bi giat
    Application.ScreenUpdating = False
    
    On Error Resume Next
    ' 1. Xoa thong tin khach hang va o nho tam
    wsPhieu.Range("C7").MergeArea.ClearContents   ' Xoa Khach hang
    wsPhieu.Range("C8").MergeArea.ClearContents   ' Xoa So dien thoai
    wsPhieu.Range("C9").MergeArea.ClearContents   ' Xoa Dia chi giao
    wsPhieu.Range("O5").ClearContents             ' Xoa o nho tam ngay giao
    
    ' 2. Quet don dep 5 hang chi tiet san pham tu hang 13 den hang 17
    For rClear = 13 To 17
        wsPhieu.Cells(rClear, 2).MergeArea.ClearContents ' Xoa STT
        wsPhieu.Cells(rClear, 3).MergeArea.ClearContents ' Xoa Loai giong
        wsPhieu.Cells(rClear, 4).MergeArea.ClearContents ' Xoa So luong
        wsPhieu.Cells(rClear, 5).MergeArea.ClearContents ' Xoa DVT (Thien)
        wsPhieu.Cells(rClear, 7).MergeArea.ClearContents ' Xoa Don gia
        ' Luu y: Khong xoa cot 6 (Thanh tien) vi chua cong thuc tinh tu dong cua ban
    Next rClear
    
    ' 3. Xoa o Tien coc / Da thanh toan
    wsPhieu.Range("H19").MergeArea.ClearContents  ' Xoa Tien coc
    
    ' Reset luon cac bien nho trang thai sua don neu co
    Dong_Dat_Truoc_Dang_Xu_Ly = 0
    Dang_Sua_Dat_Truoc = False
    
    On Error GoTo 0
    Application.ScreenUpdating = True
    
    MsgBox "Da lam moi phieu giao hang ve trang tinh!", vbInformation, "Thong Bao"
End Sub




' =========================================================================
' MACRO NÚT TRANG CH? TRÊN SHEET BÁO CÁO
' =========================================================================
' =========================================================================
Sub VeTrangChu()
    On Error Resume Next
    Application.Visible = False
    
    Unload frmMenuChinh
    
    ' T?o m?i form và gán quy?n tru?c khi Show
    Load frmMenuChinh
    frmMenuChinh.IsAdmin = IsAdminGlobal ' Gán l?i quy?n dã luu
    frmMenuChinh.Show
    
    On Error GoTo 0
End Sub
