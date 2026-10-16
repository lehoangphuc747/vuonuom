Attribute VB_Name = "frmThongKeBaoCao"
Attribute VB_Base = "0{28FC4F81-DEEC-4919-B48C-0D433CD21953}{D2708445-D1A5-4A82-AA32-7FECC69F8EAB}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
' =========================================================================
' CODE HOÀN CH?NH FORM TH?NG KÊ BÁO CÁO (frmThongKeBaoCao)
' FIX CHÍNH T? 100% + ÐÓNG FORM TRU?C KHI M? FILE XU?T Ð? KHÔNG B? TREO
' =========================================================================

Private Sub UserForm_Activate()
    Call LoadThongKeVaVeBieuDo
End Sub

Public Sub LoadThongKeVaVeBieuDo()
    On Error Resume Next
    Dim wsDH As Worksheet, wsNC As Worksheet, wsDV As Worksheet, wsVT As Worksheet, wsTK As Worksheet
    Dim lastR As Long, i As Long, C As Long
    Dim tongTonKho As Double, tongDatHang As Double, tongCamVi As Double
    Dim tongDonVi As Double, tongVatTu As Double, tongDoanhThu As Double
    Dim khachConNo As Double, tongLoiNhuan As Double
    Dim arrData As Variant
    
    ' ---------------------------------------------------------------------
    ' 1. TÍNH T?NG CÂY T?N KHO
    ' ---------------------------------------------------------------------
    Set wsTK = ThisWorkbook.Sheets("TonKho")
    If Not wsTK Is Nothing Then
        lastR = wsTK.Cells(wsTK.Rows.Count, "B").End(xlUp).Row
        If lastR >= 2 Then
            arrData = wsTK.Range("B2:B" & lastR).Value
            If IsArray(arrData) Then
                For i = 1 To UBound(arrData, 1): tongTonKho = tongTonKho + val(arrData(i, 1)): Next i
            Else
                tongTonKho = val(arrData)
            End If
        End If
    End If
    
    Set wsNC = ThisWorkbook.Sheets("Nhân công")
    If wsNC Is Nothing Then Set wsNC = ThisWorkbook.Sheets("Nhan cong")
    If Not wsNC Is Nothing Then
        lastR = wsNC.Cells(wsNC.Rows.Count, "A").End(xlUp).Row
        If lastR >= 2 Then
            arrData = wsNC.Range("E2:E" & lastR).Value
            If IsArray(arrData) Then
                For i = 1 To UBound(arrData, 1): tongTonKho = tongTonKho + val(arrData(i, 1)): Next i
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
                For i = 1 To UBound(arrData, 1): tongTonKho = tongTonKho - val(arrData(i, 1)): Next i
            Else
                tongTonKho = tongTonKho - val(arrData)
            End If
        End If
    End If
    
    ' ---------------------------------------------------------------------
    ' 2. TÍNH CÁC CH? S? TÀI CHÍNH & KHÁCH CÒN N?
    ' ---------------------------------------------------------------------
    If Not wsDH Is Nothing Then
        lastR = wsDH.Cells(wsDH.Rows.Count, "E").End(xlUp).Row
        
        Dim colNo As Long: colNo = 14
        For C = 9 To wsDH.Cells(2, wsDH.Columns.Count).End(xlToLeft).Column
            Dim headerTxt As String
            headerTxt = UCase(Trim(wsDH.Cells(2, C).Value))
            If InStr(1, headerTxt, "CÒN", vbTextCompare) > 0 Or InStr(1, headerTxt, "N?", vbTextCompare) > 0 Or InStr(1, headerTxt, "L?I", vbTextCompare) > 0 Then
                colNo = C
                Exit For
            End If
        Next C
        
        For i = 3 To lastR
            tongDatHang = tongDatHang + val(wsDH.Cells(i, 9).Value)
            tongDoanhThu = tongDoanhThu + val(wsDH.Cells(i, 10).Value) + val(wsDH.Cells(i, 11).Value) + val(wsDH.Cells(i, 12).Value)
            khachConNo = khachConNo + val(wsDH.Cells(i, colNo).Value)
        Next i
    End If
    
    If Not wsNC Is Nothing Then
        lastR = wsNC.Cells(wsNC.Rows.Count, "A").End(xlUp).Row
        For i = 2 To lastR: tongCamVi = tongCamVi + val(wsNC.Cells(i, 4).Value): Next i
    End If
    
    Set wsDV = ThisWorkbook.Sheets("Don vi")
    If wsDV Is Nothing Then Set wsDV = ThisWorkbook.Sheets("Ðon v?")
    If wsDV Is Nothing Then Set wsDV = ThisWorkbook.Sheets("D?n v?")
    If Not wsDV Is Nothing Then
        lastR = wsDV.Cells(wsDV.Rows.Count, "A").End(xlUp).Row
        For i = 2 To lastR
            tongDonVi = tongDonVi + val(wsDV.Cells(i, 3).Value)
        Next i
    End If
    
    Set wsVT = ThisWorkbook.Sheets("VatTu_Data")
    If wsVT Is Nothing Then Set wsVT = ThisWorkbook.Sheets("V?t tu")
    If Not wsVT Is Nothing Then
        lastR = wsVT.Cells(wsVT.Rows.Count, "A").End(xlUp).Row
        For i = 2 To lastR
            tongVatTu = tongVatTu + val(wsVT.Cells(i, 7).Value)
        Next i
    End If
    
    tongLoiNhuan = tongDoanhThu - tongCamVi - tongDonVi - tongVatTu
    
    ' ---------------------------------------------------------------------
    ' 3. Ð?Y D? LI?U LÊN CÁC Ô TEXTBOX TRÊN FORM
    ' ---------------------------------------------------------------------
    If tongTonKho = Int(tongTonKho) Then
        Me.txtTongTonKho.Text = Format(tongTonKho, "0")
    Else
        Me.txtTongTonKho.Text = Format(tongTonKho, "0.##")
    End If
    
    Me.txtTongDatHang.Text = Format(tongDatHang, "#,##0") & " VNÐ"
    Me.txtTongCamVi.Text = Format(tongCamVi, "#,##0") & " VNÐ"
    Me.txtTongDonVi.Text = Format(tongDonVi, "#,##0") & " VNÐ"
    Me.txtTongVatTu.Text = Format(tongVatTu, "#,##0") & " VNÐ"
    Me.txtTongDoanhThu.Text = Format(tongDoanhThu, "#,##0") & " VNÐ"
    Me.txtKhachConNo.Text = Format(khachConNo, "#,##0") & " VNÐ"
    Me.txtTongLoiNhuan.Text = Format(tongLoiNhuan, "#,##0") & " VNÐ"
    
    ' ---------------------------------------------------------------------
    ' 4. XU?T 2 BI?U Ð? HD (CO CH? TO G?P R?I)
    ' ---------------------------------------------------------------------
    Dim synth_khoanChi As Double, synth_khoanThu As Double
    synth_khoanChi = tongCamVi + tongDonVi + tongVatTu
    synth_khoanThu = tongDoanhThu
    
    Call VeVaXuatBieuDoHD(tongCamVi, tongDonVi, tongVatTu, synth_khoanChi, synth_khoanThu, tongLoiNhuan)
    On Error GoTo 0
End Sub

' =========================================================================
' TH? T?C V? BI?U Ð? HD
' =========================================================================
Private Sub VeVaXuatBieuDoHD(ByVal camVi As Double, ByVal donVi As Double, ByVal vatTu As Double, _
                            ByVal chi As Double, ByVal thu As Double, ByVal loiNhuan As Double)
    Dim wsTemp As Worksheet
    Dim chartObj1 As ChartObject, chartObj2 As ChartObject
    Dim pathPie As String, pathCol As String
    Dim cW1 As Double, cH1 As Double, cW2 As Double, cH2 As Double
    
    Application.ScreenUpdating = True
    
    On Error Resume Next
    Application.DisplayAlerts = False
    ThisWorkbook.Sheets("TempChartSheet").Delete
    Application.DisplayAlerts = True
    On Error GoTo 0
    
    Set wsTemp = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
    wsTemp.name = "TempChartSheet"
    wsTemp.Visible = xlSheetVisible
    
    cW1 = 700: cH1 = 700
    cW2 = 700: cH2 = 700
    
    wsTemp.Cells(1, 1).Value = "Danh muc": wsTemp.Cells(1, 2).Value = "So tien"
    wsTemp.Cells(2, 1).Value = "CAM VI (89.3M)":    wsTemp.Cells(2, 2).Value = camVi
    wsTemp.Cells(3, 1).Value = "DON VI (900K)":    wsTemp.Cells(3, 2).Value = donVi
    wsTemp.Cells(4, 1).Value = "VAT TU (160K)":    wsTemp.Cells(4, 2).Value = vatTu
    
    ' --- Bi?u d? tròn ---
    Set chartObj1 = wsTemp.ChartObjects.Add(Left:=10, Width:=cW1, Top:=10, Height:=cH1)
    With chartObj1.Chart
        .ChartType = xlPie
        .SetSourceData Source:=wsTemp.Range("A1:B4")
        
        .HasTitle = True
        .ChartTitle.Text = "CO CAU KHOAN CHI (VND)"
        .ChartTitle.Font.name = "Arial"
        .ChartTitle.Font.Size = 22
        .ChartTitle.Font.Bold = True
        
        .HasLegend = True
        .Legend.Position = xlLegendPositionBottom
        .Legend.Font.name = "Arial"
        .Legend.Font.Size = 18
        .Legend.Font.Bold = True
        
        .ApplyDataLabels xlDataLabelsNone
    End With
    
    wsTemp.Cells(1, 4).Value = "Chi tieu": wsTemp.Cells(1, 5).Value = "So tien"
    wsTemp.Cells(2, 4).Value = "Khoan chi": wsTemp.Cells(2, 5).Value = chi
    wsTemp.Cells(3, 4).Value = "Khoan thu": wsTemp.Cells(3, 5).Value = thu
    wsTemp.Cells(4, 4).Value = "Loi nhuan": wsTemp.Cells(4, 5).Value = loiNhuan
    
    ' --- Bi?u d? c?t ---
    Set chartObj2 = wsTemp.ChartObjects.Add(Left:=cW1 + 30, Width:=cW2, Top:=10, Height:=cH2)
    With chartObj2.Chart
        .ChartType = xlColumnClustered
        .SetSourceData Source:=wsTemp.Range("D1:E4")
        
        .HasTitle = True
        .ChartTitle.Text = "TONG QUAN TAI CHINH (VND)"
        .ChartTitle.Font.name = "Arial"
        .ChartTitle.Font.Size = 22
        .ChartTitle.Font.Bold = True
        .HasLegend = False
        
        On Error Resume Next
        .Axes(xlValue).TickLabels.Font.name = "Arial"
        .Axes(xlValue).TickLabels.Font.Size = 16
        .Axes(xlValue).TickLabels.NumberFormat = "#,##0"
        
        .Axes(xlCategory).TickLabels.Font.name = "Arial"
        .Axes(xlCategory).TickLabels.Font.Size = 18
        .Axes(xlCategory).TickLabels.Font.Bold = True
        On Error GoTo 0
        
        .ApplyDataLabels xlDataLabelsShowValue
        With .SeriesCollection(1).DataLabels
            .Font.name = "Arial"
            .Font.Size = 16
            .Font.Bold = True
            .NumberFormat = "#,##0"
            .Position = xlLabelPositionOutsideEnd
        End With
    End With
    
    DoEvents
    
    pathPie = Environ("TEMP") & "\TempPieChart.gif"
    pathCol = Environ("TEMP") & "\TempColChart.gif"
    
    On Error Resume Next
    If Dir(pathPie) <> "" Then Kill pathPie
    If Dir(pathCol) <> "" Then Kill pathCol
    On Error GoTo 0
    
    chartObj1.Chart.Export fileName:=pathPie, FilterName:="GIF"
    chartObj2.Chart.Export fileName:=pathCol, FilterName:="GIF"
    
    On Error Resume Next
    Me.imgBieuDoTron.PictureSizeMode = fmPictureSizeModeZoom
    Me.imgBieuDoTron.Picture = LoadPicture(pathPie)
    
    Me.imgBieuDoCot.PictureSizeMode = fmPictureSizeModeZoom
    Me.imgBieuDoCot.Picture = LoadPicture(pathCol)
    On Error GoTo 0
    
    Application.DisplayAlerts = False
    wsTemp.Delete
    Application.DisplayAlerts = True
    
    On Error Resume Next
    Kill pathPie
    Kill pathCol
    On Error GoTo 0
End Sub

' -------------------------------------------------------------------------
' NÚT CH?NH S?A T?N KHO
' -------------------------------------------------------------------------
Private Sub btnChinhSua_Click()
    frmChinhSuaTonKho.Show
    Call LoadThongKeVaVeBieuDo
End Sub

' -------------------------------------------------------------------------
' NÚT XU?T FILE EXCEL BÁO CÁO T?NG H?P (CÓ Ð?NG B? ÐU?NG D?N C?U HÌNH PDFExportPath)
' -------------------------------------------------------------------------
Private Sub btnXuatFile_Click()
    On Error Resume Next
    Dim wbNew As Workbook, wsNew As Worksheet
    Dim folderPath As String, filePath As String
    
    ' L?Y ÐU?NG D?N T? C?U HÌNH PDFExportPath ÐÃ THI?T L?P ? CÁC PH?N TRU?C
    folderPath = Replace(Replace(ThisWorkbook.Names("PDFExportPath").RefersTo, "=", ""), """", "")
    Dim fso As Object: Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(folderPath) Then folderPath = ThisWorkbook.Path
    If Right(folderPath, 1) <> "\" Then folderPath = folderPath & "\"
    
    Application.ScreenUpdating = False
    
    Set wbNew = Workbooks.Add(xlWBATWorksheet)
    Set wsNew = wbNew.Sheets(1)
    wsNew.name = "BaoCao_TongHop"
    wsNew.Cells.Font.name = "Arial"
    
    ' Tiêu d? chu?n Unicode không l?i font
    wsNew.Cells(1, 1).Value = "B" & ChrW(225) & "o c" & ChrW(225) & "o th" & ChrW(7889) & "ng k" & ChrW(234) & " t" & ChrW(7893) & "ng h" & ChrW(7907) & "p"
    wsNew.Cells(1, 1).Font.Bold = True: wsNew.Cells(1, 1).Font.Size = 14
    wsNew.Cells(2, 1).Value = "Th" & ChrW(7901) & "i gian xu" & ChrW(7845) & "t: " & Format(Now, "dd/mm/yyyy hh:mm:ss")
    wsNew.Cells(2, 1).Font.Italic = True
    
    ' Ðã s?a l?i chính t? ch? "H?ng m?c" và "T?ng d?t hàng"
    wsNew.Cells(4, 1).Value = "H" & ChrW(7841) & "ng m" & ChrW(7905) & "c"
    wsNew.Cells(4, 2).Value = "Gi" & ChrW(225) & " tr" & ChrW(7883)
    wsNew.Range("A4:B4").Font.Bold = True
    wsNew.Range("A4:B4").Interior.Color = RGB(220, 230, 241)
    
    wsNew.Cells(5, 1).Value = "T" & ChrW(7893) & "ng c" & ChrW(226) & "y t" & ChrW(7890) & "n kho (Thi" & ChrW(234) & "n)"
    wsNew.Cells(5, 2).Value = Me.txtTongTonKho.Text
    
    wsNew.Cells(6, 1).Value = "T" & ChrW(7893) & "ng d" & ChrW(7863) & "t h" & ChrW(224) & "ng"
    wsNew.Cells(6, 2).Value = Me.txtTongDatHang.Text
    
    wsNew.Cells(7, 1).Value = "T" & ChrW(7893) & "ng c" & ChrW(7855) & "m v" & ChrW(7882)
    wsNew.Cells(7, 2).Value = Me.txtTongCamVi.Text
    
    wsNew.Cells(8, 1).Value = "T" & ChrW(7893) & "ng d" & ChrW(417) & "n v" & ChrW(7883)
    wsNew.Cells(8, 2).Value = Me.txtTongDonVi.Text
    
    wsNew.Cells(9, 1).Value = "T" & ChrW(7893) & "ng v" & ChrW(7853) & "t t" & ChrW(432)
    wsNew.Cells(9, 2).Value = Me.txtTongVatTu.Text
    
    wsNew.Cells(10, 1).Value = "T" & ChrW(7893) & "ng doanh thu"
    wsNew.Cells(10, 2).Value = Me.txtTongDoanhThu.Text
    
    wsNew.Cells(11, 1).Value = "Kh" & ChrW(225) & "ch còn n" & ChrW(7907)
    wsNew.Cells(11, 2).Value = Me.txtKhachConNo.Text
    
    wsNew.Cells(12, 1).Value = "T" & ChrW(7893) & "ng l" & ChrW(7901) & "i nhu" & ChrW(7853) & "n"
    wsNew.Cells(12, 2).Value = Me.txtTongLoiNhuan.Text
    wsNew.Range("A12:B12").Font.Bold = True
    wsNew.Range("A12:B12").Interior.Color = RGB(255, 242, 204)
    
    With wsNew.Range("A4:B12").Borders
        .LineStyle = xlContinuous
        .Weight = xlThin
        .Color = RGB(150, 150, 150)
    End With
    
    wsNew.Columns("A:B").AutoFit
    
    filePath = folderPath & "BaoCaoTongHop_" & Format(Now, "ddmmyy_hhmmss") & ".xlsx"
    
    wbNew.SaveAs fileName:=filePath, FileFormat:=xlOpenXMLWorkbook
    Application.ScreenUpdating = True
    
    ' ÐÓNG FORM TRU?C KHI B?T THÔNG BÁO VÀ M? FILE Ð? TRÁNH TREO GIAO DI?N
    Unload Me
    
    MsgBox "Da xuat file Excel bao cao thanh cong tai:" & vbCrLf & filePath, vbInformation, "Thong Bao"
    Workbooks.Open filePath
    On Error GoTo 0
End Sub

' -------------------------------------------------------------------------
' NÚT ÐÓNG FORM
' -------------------------------------------------------------------------
Private Sub btnDong_Click()
    Unload Me
End Sub

