Attribute VB_Name = "Sheet2"
Attribute VB_Base = "0{00020820-0000-0000-C000-000000000046}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = True


Sub ButtonHoanThanh_Click()
    Dim wsData As Worksheet, wsSua As Worksheet
    Dim targetRowOnSheet As Long
    Dim r As Long, writeRow As Long, lastRowData As Long
    Dim numItemsSua As Long, numItemsGoc As Long
    Dim nextGocRow As Long
    
    Set wsSua = ThisWorkbook.Sheets("Sua hoa don")
    Set wsData = ThisWorkbook.Sheets("Chi tiet dat hang")
    
    ' 1. L?y s? dòng g?c t? ô t?m M10
    targetRowOnSheet = val(wsSua.Range("M10").Value)
    If targetRowOnSheet = 0 Then
        MsgBox "Kh" & ChrW(244) & "ng t" & ChrW(236) & "m th" & ChrW(7845) & "y d" & ChrW(242) & "ng g?c d? ghi dè!", vbCritical, "L?i"
        Exit Sub
    End If
    
    ' 2. Ð?m dòng s?n ph?m m?i trên form s?a
    numItemsSua = 0
    For r = 13 To 17
        If Trim(wsSua.Cells(r, 3).Value) <> "" Then numItemsSua = numItemsSua + 1
    Next r
    
    If numItemsSua = 0 Then
        MsgBox "Hóa don không có s?n ph?m nào d? luu!", vbExclamation, "Thông Báo"
        Exit Sub
    End If
    
    ' 3. Ð?m dòng s?n ph?m g?c
    lastRowData = wsData.Cells(wsData.Rows.Count, "E").End(xlUp).Row
    numItemsGoc = 0
    nextGocRow = targetRowOnSheet + 1
    Do While nextGocRow <= lastRowData
        If Trim(wsData.Cells(nextGocRow, 1).Value) <> "" Or Trim(wsData.Cells(nextGocRow, 2).Value) <> "" Then Exit Do
        If Trim(wsData.Cells(nextGocRow, 5).Value) <> "" Then numItemsGoc = numItemsGoc + 1
        nextGocRow = nextGocRow + 1
    Loop
    numItemsGoc = numItemsGoc + 1
    
    ' 4. G?i Form l?a ch?n d? h?a
    Dim frmLuu As New frmLuaChonLuu
    frmLuu.Show
    
    Dim userAction As String
    userAction = frmLuu.LuaChon
    Unload frmLuu
    
    If userAction = "Huy" Or userAction = "" Then Exit Sub
    
    ' --- TI?N HÀNH GHI ÐÈ VÀ X? LÝ NGÀY T? Ð?NG ---
    Application.ScreenUpdating = False
    
    ' L?y giá tr? ti?n và ngày t? b?ng ph?
    Dim p1 As Double, p2 As Double, p3 As Double
    Dim d1 As String, d2 As String, d3 As String
    
    p1 = val(wsSua.Range("M18").Value)
    p2 = val(wsSua.Range("M19").Value)
    p3 = val(wsSua.Range("M20").Value)
    
    d1 = Trim(wsSua.Range("N18").Value)
    d2 = Trim(wsSua.Range("N19").Value)
    d3 = Trim(wsSua.Range("N20").Value)
    
    ' LOGIC: N?u có s? ti?n mà c?t ngày tr?ng -> T? d?ng di?n ngày hôm nay
    Dim currentDay As String
    currentDay = Format(Date, "dd/mm/yyyy")
    
    If p1 > 0 And d1 = "" Then d1 = currentDay: wsSua.Range("N18").Value = currentDay
    If p2 > 0 And d2 = "" Then d2 = currentDay: wsSua.Range("N19").Value = currentDay
    If p3 > 0 And d3 = "" Then d3 = currentDay: wsSua.Range("N20").Value = currentDay
    
    ' Ð?ng b? dòng tr?ng trên sheet g?c
    Dim diff As Long
    diff = numItemsSua - numItemsGoc
    If diff > 0 Then
        wsData.Rows((targetRowOnSheet + numItemsGoc) & ":" & (targetRowOnSheet + numItemsGoc + diff - 1)).Insert Shift:=xlDown
    ElseIf diff < 0 Then
        wsData.Rows((targetRowOnSheet + numItemsSua) & ":" & (targetRowOnSheet + numItemsGoc - 1)).Delete Shift:=xlUp
    End If
    
    ' Ghi dè thông tin chung
    wsData.Cells(targetRowOnSheet, 2).Value = wsSua.Range("C7").Value
    wsData.Cells(targetRowOnSheet, 3).Value = "'" & Trim(wsSua.Range("C8").Value)
    wsData.Cells(targetRowOnSheet, 4).Value = wsSua.Range("C9").Value
    wsData.Cells(targetRowOnSheet, 9).Value = wsSua.Range("H18").Value
    
    ' Luu s? ti?n (C?t J, K, L)
    wsData.Cells(targetRowOnSheet, 10).Value = p1
    wsData.Cells(targetRowOnSheet, 11).Value = p2
    wsData.Cells(targetRowOnSheet, 12).Value = p3
    
    ' Luu ngày thanh toán tuong ?ng (C?t P=16, Q=17, R=18)
    wsData.Cells(targetRowOnSheet, 16).Value = d1
    wsData.Cells(targetRowOnSheet, 17).Value = d2
    wsData.Cells(targetRowOnSheet, 18).Value = d3
    
    ' Ghi dè chi ti?t các dòng s?n ph?m
    writeRow = targetRowOnSheet
    Dim sRow As Long
    For sRow = 13 To 17
        If Trim(wsSua.Cells(sRow, 3).Value) <> "" Then
            If writeRow > targetRowOnSheet Then
                wsData.Cells(writeRow, 1).Value = ""
                wsData.Cells(writeRow, 2).Value = ""
                wsData.Cells(writeRow, 3).Value = ""
                wsData.Cells(writeRow, 4).Value = ""
                wsData.Cells(writeRow, 10).Value = ""
                wsData.Cells(writeRow, 11).Value = ""
                wsData.Cells(writeRow, 12).Value = ""
                wsData.Cells(writeRow, 16).Value = ""
                wsData.Cells(writeRow, 17).Value = ""
                wsData.Cells(writeRow, 18).Value = ""
            End If
            
            wsData.Cells(writeRow, 5).Value = wsSua.Cells(sRow, 3).Value
            wsData.Cells(writeRow, 6).Value = wsSua.Cells(sRow, 4).Value
            wsData.Cells(writeRow, 7).Value = wsSua.Cells(sRow, 7).Value
            wsData.Cells(writeRow, 8).Formula = "=F" & writeRow & "*G" & writeRow
            
            writeRow = writeRow + 1
        End If
    Next sRow
    
    Application.ScreenUpdating = True
    
    ' Phân lo?i thông báo
    If userAction = "Luu" Then
        MsgBox "Da luu va cap nhat thay doi thanh cong!", vbInformation, "Hoan Thanh"
    ElseIf userAction = "LuuVaIn" Then
        MsgBox "Da luu thanh cong! Dang tien hanh xuat file PDF...", vbInformation, "Luu & Xuat PDF"
    End If
    
    ' Reset ô t?m M10 c?a sheet S?a hóa don
    wsSua.Range("M10").Value = ""
    
    ' --- CHUY?N MÀN HÌNH V? L?I SHEET BÁO CÁO C?A B?N ---
    On Error Resume Next
    ThisWorkbook.Sheets("Báo cáo").Activate
    On Error GoTo 0
    
    ' --- T? Ð?NG B?T L?I KHUNG TÌM KI?M TRA C?U ÐON HÀNG ---
    On Error Resume Next
    UserForm1.Show
    On Error GoTo 0
End Sub
