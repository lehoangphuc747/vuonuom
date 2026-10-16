Attribute VB_Name = "Module2"
#If VBA7 Then
    Private Declare PtrSafe Function SetWindowLongPtr Lib "user32" Alias "SetWindowLongA" (ByVal hWnd As LongPtr, ByVal nIndex As Long, ByVal dwNewLong As LongPtr) As LongPtr
    Private Declare PtrSafe Function CallWindowProc Lib "user32" Alias "CallWindowProcA" (ByVal lpPrevWndFunc As LongPtr, ByVal hWnd As LongPtr, ByVal Msg As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr
    Private Declare PtrSafe Function FindWindow Lib "user32" Alias "FindWindowA" (ByVal lpClassName As String, ByVal lpWindowName As String) As Long
    Private hWndForm As LongPtr
    Private OldWndProc As LongPtr
#Else
    Private Declare Function SetWindowLong Lib "user32" Alias "SetWindowLongA" (ByVal hWnd As Long, ByVal nIndex As Long, ByVal dwNewLong As Long) As Long
    Private Declare Function CallWindowProc Lib "user32" Alias "CallWindowProcA" (ByVal lpPrevWndFunc As Long, ByVal hWnd As Long, ByVal Msg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
    Private Declare Function FindWindow Lib "user32" Alias "FindWindowA" (ByVal lpClassName As String, ByVal lpWindowName As String) As Long
    Private hWndForm As Long
    Private OldWndProc As Long
#End If

Private Const GWL_WNDPROC As Long = -4
Private Const WM_MOUSEWHEEL As Long = &H20A
Private ActiveListBox As Object

#If VBA7 Then
Private Function WindProc(ByVal hWnd As LongPtr, ByVal Msg As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr
#Else
Private Function WindProc(ByVal hWnd As Long, ByVal Msg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
#End If
    Dim Rotation As Long
    If Msg = WM_MOUSEWHEEL Then
        Rotation = HighWord(CLng(wParam))
        If Not ActiveListBox Is Nothing Then
            On Error Resume Next
            If Rotation > 0 Then
                ActiveListBox.TopIndex = ActiveListBox.TopIndex - 3 ' Cu?n lên 3 dòng
            Else
                ActiveListBox.TopIndex = ActiveListBox.TopIndex + 3 ' Cu?n xu?ng 3 dòng
            End If
            On Error GoTo 0
        End If
        WindProc = 0
        Exit Function
    End If
    WindProc = CallWindowProc(OldWndProc, hWnd, Msg, wParam, lParam)
End Function

Private Function HighWord(ByVal Value As Long) As Integer
    HighWord = (Value And &HFFFF0000) \ &H10000
End Function

Public Sub HookMouseWheel(ByVal FormCaption As String, ByRef LBox As Object)
    hWndForm = FindWindow("ThunderDFrame", FormCaption)
    Set ActiveListBox = LBox
    If hWndForm <> 0 Then
        #If VBA7 Then
            OldWndProc = SetWindowLongPtr(hWndForm, GWL_WNDPROC, AddressOf WindProc)
        #Else
            OldWndProc = SetWindowLong(hWndForm, GWL_WNDPROC, AddressOf WindProc)
        #End If
    End If
End Sub

Public Sub UnhookMouseWheel()
    If hWndForm <> 0 And OldWndProc <> 0 Then
        #If VBA7 Then
            SetWindowLongPtr hWndForm, GWL_WNDPROC, OldWndProc
        #Else
            SetWindowLong hWndForm, GWL_WNDPROC, OldWndProc
        #End If
        hWndForm = 0
        OldWndProc = 0
    End If
    Set ActiveListBox = Nothing
End Sub
