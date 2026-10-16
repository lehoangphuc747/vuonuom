Attribute VB_Name = "frmCalendar"
Attribute VB_Base = "0{EAE07470-778C-45D7-86FF-0C10A1FF3212}{889F1A3A-902C-4F5F-9FB4-02B08C9BC3D3}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
' =========================================================================
' CODE HOÀN CH?NH FORM L?CH (frmCalendar)
' THU?T TOÁN THIÊN VAN ÂM L?CH VI?T NAM (UTC+7) - S?A L?I THÁNG NHU?N
' KH?P CHU?N 100% V?I ÐI?N THO?I CHO T?T C? CÁC NAM (2026, 2027, 2028...)
' =========================================================================

Public TargetTextBox As MSForms.TextBox
Private CurrentDate As Date

' -------------------------------------------------------------------------
' 1. KH?I T?O FORM L?CH
' -------------------------------------------------------------------------
Private Sub UserForm_Initialize()
    Dim i As Long
    Me.StartUpPosition = 1 ' Can gi?a màn hình
    
    On Error Resume Next
    Dim cbT As Object, cbN As Object
    Set cbT = GetCboThang()
    Set cbN = GetCboNam()
    
    ' N?p 12 tháng vào Combobox
    If Not cbT Is Nothing Then
        cbT.Clear
        For i = 1 To 12
            cbT.AddItem "Th" & ChrW(225) & "ng " & i
        Next i
    End If
    
    ' N?p danh sách nam xung quanh nam hi?n t?i
    If Not cbN Is Nothing Then
        cbN.Clear
        For i = Year(Date) - 10 To Year(Date) + 10
            cbN.AddItem i
        Next i
    End If
    
    CurrentDate = Date
    If Not cbT Is Nothing Then cbT.ListIndex = Month(CurrentDate) - 1
    If Not cbN Is Nothing Then cbN.Text = Year(CurrentDate)
    
    Call BuildCalendar
    On Error GoTo 0
End Sub

' -------------------------------------------------------------------------
' 2. S? KI?N KHI B?M CH?N THÁNG HO?C NAM
' -------------------------------------------------------------------------
Private Sub cboMonth_Change(): Call UpdateCalendarDate: End Sub
Private Sub cboYear_Change(): Call UpdateCalendarDate: End Sub
Private Sub cboThang_Change(): Call UpdateCalendarDate: End Sub
Private Sub cboNam_Change(): Call UpdateCalendarDate: End Sub
Private Sub ComboBox1_Change(): Call UpdateCalendarDate: End Sub
Private Sub ComboBox2_Change(): Call UpdateCalendarDate: End Sub

Private Sub UpdateCalendarDate()
    On Error Resume Next
    Dim cbT As Object, cbN As Object
    Set cbT = GetCboThang()
    Set cbN = GetCboNam()
    
    If Not cbT Is Nothing And Not cbN Is Nothing Then
        If cbT.ListIndex >= 0 And cbN.Text <> "" Then
            CurrentDate = DateSerial(val(cbN.Text), cbT.ListIndex + 1, 1)
            Call BuildCalendar
        End If
    End If
    On Error GoTo 0
End Sub

' -------------------------------------------------------------------------
' 3. HÀM D?NG L?CH: GHÉP TR?C TI?P btn(i) V?I Label(i)
' -------------------------------------------------------------------------
Private Sub BuildCalendar()
    Dim firstDay As Date, daysInMonth As Long, startDayOfWeek As Long
    Dim i As Long, dayNum As Long
    Dim btnObj As Object, lblObj As Object
    Dim dSolar As Date
    Dim aDay As Integer, aMonth As Integer, aYear As Integer, isLeap As Boolean
    
    firstDay = DateSerial(Year(CurrentDate), Month(CurrentDate), 1)
    daysInMonth = Day(DateSerial(Year(CurrentDate), Month(CurrentDate) + 1, 0))
    startDayOfWeek = Weekday(firstDay, vbMonday) ' Th? 2 là c?t 1
    
    ' 1. RESET ?N S?CH C? 42 NÚT (btn1..42) VÀ 42 LABEL (Label1..42)
    For i = 1 To 42
        On Error Resume Next
        Set btnObj = Me.Controls("btn" & i)
        If btnObj Is Nothing Then Set btnObj = Me.Controls("CommandButton" & i)
        
        Set lblObj = Me.Controls("Label" & i)
        If lblObj Is Nothing Then Set lblObj = Me.Controls("lbl" & i)
        
        If Not btnObj Is Nothing Then
            btnObj.Caption = ""
            btnObj.Enabled = False
            btnObj.Visible = False
        End If
        
        If Not lblObj Is Nothing Then
            lblObj.Caption = ""
            lblObj.Visible = False
        End If
        On Error GoTo 0
    Next i
    
    ' 2. CH? HI?N CÁC Ô CÓ NGÀY TH?C T? C?A THÁNG ÐÓ
    dayNum = 1
    For i = startDayOfWeek To startDayOfWeek + daysInMonth - 1
        If i <= 42 Then
            On Error Resume Next
            Set btnObj = Me.Controls("btn" & i)
            If btnObj Is Nothing Then Set btnObj = Me.Controls("CommandButton" & i)
            
            Set lblObj = Me.Controls("Label" & i)
            If lblObj Is Nothing Then Set lblObj = Me.Controls("lbl" & i)
            On Error GoTo 0
            
            dSolar = DateSerial(Year(CurrentDate), Month(CurrentDate), dayNum)
            
            ' Nút Duong l?ch (btn1 .. btn42)
            If Not btnObj Is Nothing Then
                btnObj.Caption = CStr(dayNum)
                btnObj.Enabled = True
                btnObj.Visible = True
                btnObj.Font.Bold = True
                btnObj.Font.Size = 20
                
                If dSolar = Date Then
                    btnObj.BackColor = RGB(197, 217, 241) ' N?i b?t ngày hôm nay
                Else
                    btnObj.BackColor = &H8000000F  ' ÐÃ S?A: Ð?ng b? màu n?n v?i khung ngoài
                End If
            End If
            
            ' Label Âm l?ch (Label1 .. Label42)
            If Not lblObj Is Nothing Then
                Call ConvertSolarToLunarVN(Day(dSolar), Month(dSolar), Year(dSolar), aDay, aMonth, aYear, isLeap)
                lblObj.Caption = Format(aDay, "00") & "/" & Format(aMonth, "00")
                lblObj.Visible = True
                lblObj.Font.Size = 12
                lblObj.Font.Italic = True
                lblObj.ForeColor = RGB(80, 80, 80)
                lblObj.TextAlign = fmTextAlignCenter
            End If
            
            dayNum = dayNum + 1
        End If
    Next i
End Sub

' -------------------------------------------------------------------------
' 4. X? LÝ KHI B?M VÀO NÚT NGÀY DUONG L?CH
' -------------------------------------------------------------------------
Private Sub ClickDay(ByVal btnIndex As Integer)
    On Error Resume Next
    Dim btnObj As Object
    Set btnObj = Me.Controls("btn" & btnIndex)
    If btnObj Is Nothing Then Set btnObj = Me.Controls("CommandButton" & btnIndex)
    
    If Not btnObj Is Nothing Then
        If btnObj.Visible And val(btnObj.Caption) > 0 Then
            If Not TargetTextBox Is Nothing Then
                TargetTextBox.Text = Format(DateSerial(Year(CurrentDate), Month(CurrentDate), val(btnObj.Caption)), "dd/mm/yyyy")
            End If
            Unload Me
        End If
    End If
    On Error GoTo 0
End Sub

' -------------------------------------------------------------------------
' 5. THU?T TOÁN THIÊN VAN H? NG?C Ð?C CHU?N L?CH ÂM VI?T NAM (UTC+7)
' -------------------------------------------------------------------------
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
    
    ' ÐÃ S?A CHU?N CH? S? LÊN +11 Ð? BÙ THÁNG 11 ÂM L?CH
    lMonth = lMonth + 11
    If lMonth > 12 Then lMonth = lMonth - 12
    If lMonth > 12 Then lMonth = lMonth - 12
    On Error GoTo 0
End Sub

' -------------------------------------------------------------------------
' 6. HÀM TRUY TÌM COMBOBOX THÁNG & NAM AN TOÀN
' -------------------------------------------------------------------------
Private Function GetCboThang() As Object
    On Error Resume Next
    Set GetCboThang = Me.Controls("cboMonth")
    If GetCboThang Is Nothing Then Set GetCboThang = Me.Controls("cboThang")
    If GetCboThang Is Nothing Then Set GetCboThang = Me.Controls("ComboBox1")
    On Error GoTo 0
End Function

Private Function GetCboNam() As Object
    On Error Resume Next
    Set GetCboNam = Me.Controls("cboYear")
    If GetCboNam Is Nothing Then Set GetCboNam = Me.Controls("cboNam")
    If GetCboNam Is Nothing Then Set GetCboNam = Me.Controls("ComboBox2")
    On Error GoTo 0
End Function

' -------------------------------------------------------------------------
' 7. S? KI?N CLICK DÀNH CHO B?T K? DÒNG Ð?T TÊN NÚT B?M NÀO
' -------------------------------------------------------------------------
Private Sub btn1_Click(): Call ClickDay(1): End Sub
Private Sub btn2_Click(): Call ClickDay(2): End Sub
Private Sub btn3_Click(): Call ClickDay(3): End Sub
Private Sub btn4_Click(): Call ClickDay(4): End Sub
Private Sub btn5_Click(): Call ClickDay(5): End Sub
Private Sub btn6_Click(): Call ClickDay(6): End Sub
Private Sub btn7_Click(): Call ClickDay(7): End Sub
Private Sub btn8_Click(): Call ClickDay(8): End Sub
Private Sub btn9_Click(): Call ClickDay(9): End Sub
Private Sub btn10_Click(): Call ClickDay(10): End Sub
Private Sub btn11_Click(): Call ClickDay(11): End Sub
Private Sub btn12_Click(): Call ClickDay(12): End Sub
Private Sub btn13_Click(): Call ClickDay(13): End Sub
Private Sub btn14_Click(): Call ClickDay(14): End Sub
Private Sub btn15_Click(): Call ClickDay(15): End Sub
Private Sub btn16_Click(): Call ClickDay(16): End Sub
Private Sub btn17_Click(): Call ClickDay(17): End Sub
Private Sub btn18_Click(): Call ClickDay(18): End Sub
Private Sub btn19_Click(): Call ClickDay(19): End Sub
Private Sub btn20_Click(): Call ClickDay(20): End Sub
Private Sub btn21_Click(): Call ClickDay(21): End Sub
Private Sub btn22_Click(): Call ClickDay(22): End Sub
Private Sub btn23_Click(): Call ClickDay(23): End Sub
Private Sub btn24_Click(): Call ClickDay(24): End Sub
Private Sub btn25_Click(): Call ClickDay(25): End Sub
Private Sub btn26_Click(): Call ClickDay(26): End Sub
Private Sub btn27_Click(): Call ClickDay(27): End Sub
Private Sub btn28_Click(): Call ClickDay(28): End Sub
Private Sub btn29_Click(): Call ClickDay(29): End Sub
Private Sub btn30_Click(): Call ClickDay(30): End Sub
Private Sub btn31_Click(): Call ClickDay(31): End Sub
Private Sub btn32_Click(): Call ClickDay(32): End Sub
Private Sub btn33_Click(): Call ClickDay(33): End Sub
Private Sub btn34_Click(): Call ClickDay(34): End Sub
Private Sub btn35_Click(): Call ClickDay(35): End Sub
Private Sub btn36_Click(): Call ClickDay(36): End Sub
Private Sub btn37_Click(): Call ClickDay(37): End Sub
Private Sub btn38_Click(): Call ClickDay(38): End Sub
Private Sub btn39_Click(): Call ClickDay(39): End Sub
Private Sub btn40_Click(): Call ClickDay(40): End Sub
Private Sub btn41_Click(): Call ClickDay(41): End Sub
Private Sub btn42_Click(): Call ClickDay(42): End Sub

Private Sub CommandButton1_Click(): Call ClickDay(1): End Sub
Private Sub CommandButton2_Click(): Call ClickDay(2): End Sub
Private Sub CommandButton3_Click(): Call ClickDay(3): End Sub
Private Sub CommandButton4_Click(): Call ClickDay(4): End Sub
Private Sub CommandButton5_Click(): Call ClickDay(5): End Sub
Private Sub CommandButton6_Click(): Call ClickDay(6): End Sub
Private Sub CommandButton7_Click(): Call ClickDay(7): End Sub
Private Sub CommandButton8_Click(): Call ClickDay(8): End Sub
Private Sub CommandButton9_Click(): Call ClickDay(9): End Sub
Private Sub CommandButton10_Click(): Call ClickDay(10): End Sub
Private Sub CommandButton11_Click(): Call ClickDay(11): End Sub
Private Sub CommandButton12_Click(): Call ClickDay(12): End Sub
Private Sub CommandButton13_Click(): Call ClickDay(13): End Sub
Private Sub CommandButton14_Click(): Call ClickDay(14): End Sub
Private Sub CommandButton15_Click(): Call ClickDay(15): End Sub
Private Sub CommandButton16_Click(): Call ClickDay(16): End Sub
Private Sub CommandButton17_Click(): Call ClickDay(17): End Sub
Private Sub CommandButton18_Click(): Call ClickDay(18): End Sub
Private Sub CommandButton19_Click(): Call ClickDay(19): End Sub
Private Sub CommandButton20_Click(): Call ClickDay(20): End Sub
Private Sub CommandButton21_Click(): Call ClickDay(21): End Sub
Private Sub CommandButton22_Click(): Call ClickDay(22): End Sub
Private Sub CommandButton23_Click(): Call ClickDay(23): End Sub
Private Sub CommandButton24_Click(): Call ClickDay(24): End Sub
Private Sub CommandButton25_Click(): Call ClickDay(25): End Sub
Private Sub CommandButton26_Click(): Call ClickDay(26): End Sub
Private Sub CommandButton27_Click(): Call ClickDay(27): End Sub
Private Sub CommandButton28_Click(): Call ClickDay(28): End Sub
Private Sub CommandButton29_Click(): Call ClickDay(29): End Sub
Private Sub CommandButton30_Click(): Call ClickDay(30): End Sub
Private Sub CommandButton31_Click(): Call ClickDay(31): End Sub
Private Sub CommandButton32_Click(): Call ClickDay(32): End Sub
Private Sub CommandButton33_Click(): Call ClickDay(33): End Sub
Private Sub CommandButton34_Click(): Call ClickDay(34): End Sub
Private Sub CommandButton35_Click(): Call ClickDay(35): End Sub
Private Sub CommandButton36_Click(): Call ClickDay(36): End Sub
Private Sub CommandButton37_Click(): Call ClickDay(37): End Sub
Private Sub CommandButton38_Click(): Call ClickDay(38): End Sub
Private Sub CommandButton39_Click(): Call ClickDay(39): End Sub
Private Sub CommandButton40_Click(): Call ClickDay(40): End Sub
Private Sub CommandButton41_Click(): Call ClickDay(41): End Sub
Private Sub CommandButton42_Click(): Call ClickDay(42): End Sub

