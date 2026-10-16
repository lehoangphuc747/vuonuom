Attribute VB_Name = "frmLuaChonLuu"
Attribute VB_Base = "0{D40CE32A-0D62-4333-8198-A5D94CE55D53}{A216509A-30E9-4715-B086-F85D6F78AC7A}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Public LuaChon As String ' Bi?n h?ng l?a ch?n c?a ngu?i dùng

Private Sub btnLuoichuan_Click()
    LuaChon = "Luu"
    Me.Hide
End Sub

Private Sub btnLuuVaIn_Click()
    LuaChon = "LuuVaIn"
    Me.Hide
End Sub

Private Sub btnHuyBo_Click()
    LuaChon = "Huy"
    Me.Hide
End Sub

' N?u ngu?i dùng b?m d?u X góc Form thì coi nhu H?y
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then
        LuaChon = "Huy"
    End If
End Sub
