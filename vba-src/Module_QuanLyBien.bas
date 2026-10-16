Attribute VB_Name = "Module_QuanLyBien"
' =========================================================================
' MODULE QU?N LÝ T?T C? BI?N TOÀN C?C C?A H? TH?NG (ÐON V?: THIÊN)
' =========================================================================

' 1. Các bi?n c? d?nh toàn h? th?ng (Không b? ?nh hu?ng b?i b? l?c/tìm ki?m)
Public caytonkhobandau As Double       ' M?c d?nh 1000 Thiên
Public tongsoluongcaydacam As Double   ' T?ng c?ng t?t c? cây c?m trên Sheet Nhân công
Public tongsoluongcaydadat As Double   ' T?ng c?ng t?t c? cây d?t trên Sheet Chi ti?t d?t hàng
Public tongcaytonkho As Double         ' T?ng cây t?n kho công th?c = Ban d?u + C?m - Ð?t

' 2. Các bi?n linh ho?t theo b? l?c tìm ki?m trên Form
Public soluongcaydacam As Double       ' S? lu?ng cây c?m hi?n th? theo tìm ki?m ? Form C?m v?
Public soluongcaydadat As Double       ' S? lu?ng cây d?t hi?n th? theo tìm ki?m ? Form Tra c?u

' -------------------------------------------------------------------------
' HÀM C?P NH?T T?T C? BI?N D? LI?U T? Ð?NG (G?I ÐU?C T? B?T K? FORM NÀO)
' -------------------------------------------------------------------------
Public Sub CapNhatTatCaBienToanCuc()
    ' A. M?c d?nh t?n kho ban d?u = 1000 Thiên
    caytonkhobandau = 1000
    
    ' B. Quét l?y tongsoluongcaydacam t? Sheet Nhân công (Ðon v?: Thiên)
    Dim wsNC As Worksheet
    Dim lastRNC As Long, rNC As Long
    tongsoluongcaydacam = 0
    
    On Error Resume Next
    Set wsNC = ThisWorkbook.Sheets("Nhân công")
    If wsNC Is Nothing Then Set wsNC = ThisWorkbook.Sheets("Nhan cong")
    
    If Not wsNC Is Nothing Then
        lastRNC = wsNC.Cells(wsNC.Rows.Count, "A").End(xlUp).Row
        For rNC = 2 To lastRNC
            If IsNumeric(wsNC.Cells(rNC, 5).Value) Then
                tongsoluongcaydacam = tongsoluongcaydacam + val(wsNC.Cells(rNC, 5).Value)
            End If
        Next rNC
    End If
    On Error GoTo 0
    
    ' C. Quét l?y tongsoluongcaydadat t? Sheet Chi ti?t d?t hàng (Quy d?i ra Thiên = Cây / 1000)
    Dim wsDH As Worksheet
    Dim lastRDH As Long, rDH As Long
    Dim sumSoCay As Double
    sumSoCay = 0
    
    On Error Resume Next
    Set wsDH = ThisWorkbook.Sheets("Chi tiet dat hang")
    If wsDH Is Nothing Then Set wsDH = ThisWorkbook.Sheets("Chi ti?t d?t hàng")
    
    If Not wsDH Is Nothing Then
        lastRDH = wsDH.Cells(wsDH.Rows.Count, "E").End(xlUp).Row
        For rDH = 3 To lastRDH
            If IsNumeric(wsDH.Cells(rDH, 6).Value) Then
                sumSoCay = sumSoCay + val(wsDH.Cells(rDH, 6).Value)
            End If
        Next rDH
    End If
    
    ' Ð?i don v? sang Thiên (n?u d? li?u trên Sheet là con s? cây th?c t?)
    If sumSoCay >= 1000 Then
        tongsoluongcaydadat = sumSoCay / 1000
    Else
        tongsoluongcaydadat = sumSoCay
    End If
    On Error GoTo 0
    
    ' D. TÍNH CÔNG TH?C T?NG T?N KHO THEO YÊU C?U
    tongcaytonkho = caytonkhobandau + tongsoluongcaydacam - tongsoluongcaydadat
End Sub
