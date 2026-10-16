Attribute VB_Name = "frmChonNhanCong"
Attribute VB_Base = "0{48780901-A1BD-4221-96D0-21956E335E8D}{8C7138E5-9FC3-4344-94C3-75802C4FBE78}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
' =========================================================================
' CODE FORM CH?N LO?I NHÂN CÔNG (frmChonNhanCong) - ÐÃ FIX S?CH L?I
' =========================================================================

Private Sub UserForm_Initialize()
    Me.StartUpPosition = 1 ' Can gi?a màn hình
End Sub

' KHI B?M CÔNG C?M V? -> B?T FORM NHÂN CÔNG (frmNhanCong)
Private Sub btnCamVi_Click()
    Me.Hide
    frmNhanCong.Show
    Unload Me
End Sub

' KHI B?M CÔNG D?N V? -> B?T FORM D?N V? (frmDonVi)
Private Sub btnDonVi_Click()
    Me.Hide
    frmDonVi.Show
    Unload Me
End Sub

' NÚT H?Y
Private Sub btnHuy_Click()
    Unload Me
End Sub
