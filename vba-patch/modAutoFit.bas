Attribute VB_Name = "modAutoFit"
' =========================================================================
' TU DONG CO FORM THEO MAN HINH
' Goi "FitForm Me" o dau UserForm_Initialize cua moi form.
' Form chi thu nho khi lon hon man hinh, khong phong to.
' Dung API Windows vi Excel bi an (Application.Visible = False)
' nen Application.UsableHeight khong tin duoc.
' =========================================================================
Option Explicit

#If VBA7 Then
    Private Declare PtrSafe Function GetSystemMetrics Lib "user32" (ByVal nIndex As Long) As Long
    Private Declare PtrSafe Function GetDC Lib "user32" (ByVal hWnd As LongPtr) As LongPtr
    Private Declare PtrSafe Function ReleaseDC Lib "user32" (ByVal hWnd As LongPtr, ByVal hDC As LongPtr) As Long
    Private Declare PtrSafe Function GetDeviceCaps Lib "gdi32" (ByVal hDC As LongPtr, ByVal nIndex As Long) As Long
#Else
    Private Declare Function GetSystemMetrics Lib "user32" (ByVal nIndex As Long) As Long
    Private Declare Function GetDC Lib "user32" (ByVal hWnd As Long) As Long
    Private Declare Function ReleaseDC Lib "user32" (ByVal hWnd As Long, ByVal hDC As Long) As Long
    Private Declare Function GetDeviceCaps Lib "gdi32" (ByVal hDC As Long, ByVal nIndex As Long) As Long
#End If

' Chinh so nay neu form van sat mep: 0.95 = chiem toi da 95% man hinh
Public Const FIT_MARGIN As Double = 0.95

Public Sub FitForm(f As Object)
    Dim dpi As Long, scrW As Double, scrH As Double, r As Double
    #If VBA7 Then
        Dim hDC As LongPtr
    #Else
        Dim hDC As Long
    #End If

    On Error Resume Next
    hDC = GetDC(0)
    dpi = GetDeviceCaps(hDC, 90) ' LOGPIXELSY
    ReleaseDC 0, hDC
    If dpi <= 0 Then dpi = 96

    ' Vung lam viec (tru taskbar), doi pixel -> point (don vi cua UserForm)
    scrW = GetSystemMetrics(16) * 72 / dpi ' SM_CXFULLSCREEN
    scrH = GetSystemMetrics(17) * 72 / dpi ' SM_CYFULLSCREEN
    If scrW <= 0 Or scrH <= 0 Then Exit Sub

    r = FIT_MARGIN * scrW / f.Width
    If FIT_MARGIN * scrH / f.Height < r Then r = FIT_MARGIN * scrH / f.Height
    If r >= 1 Then Exit Sub
    r = Int(r * 100) / 100

    f.Zoom = r * 100
    f.Width = f.Width * r
    f.Height = f.Height * r
    f.StartUpPosition = 0
    f.Left = (scrW - f.Width) / 2
    f.Top = (scrH - f.Height) / 2
End Sub
