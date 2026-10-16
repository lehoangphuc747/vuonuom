Attribute VB_Name = "frmMenuSearch"
Attribute VB_Base = "0{EBA4895A-7B79-4F34-B1B4-D178FDF8D50C}{E2BE5BE5-088D-4538-B826-98B5C3737F48}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
' 1. KHI ?N NÚT Ð?T TRU?C: NH?Y TH?NG V? SHEET DAT TRUOC
Private Sub btnDatTruoc_Click()
    Unload Me ' Ðóng form ch?n nh? l?i tru?c
    frmTraCuuDatTruoc.Show ' B?T B?NG TRA C?U Ð?T TRU?C L?N LÊN!
End Sub

' 2. KHI ?N NÚT Ð?T HÀNG: M? B?NG TRA C?U ÐON HÀNG (USERFORM1)
Private Sub btnDatHang_Click()
    Unload Me ' Ðóng form menu này l?i tru?c
    UserForm1.Show ' B?t b?ng tra c?u l?n lên
End Sub

' 3. KHI ?N NÚT H?Y: ÐÓNG H?P THO?I
Private Sub btnHuy_Click()
    Unload Me
End Sub
