Attribute VB_Name = "frmMenuXuLyNhanCong"
Attribute VB_Base = "0{E5659727-0919-47C8-8A6D-4E8F1B1E0D1C}{F77DDC8F-FF9F-479E-8827-8A187D420880}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
' =========================================================================
' CODE CHU?N HOÀN CH?NH CHO FORM MENU X? LÝ (frmMenuXuLyNhanCong)
' =========================================================================

Public TargetRow As Long    ' Bi?n luu v? trí dòng trên Sheet
Public TargetSheet As String ' Bi?n luu tên Sheet làm vi?c

Private Sub UserForm_Initialize()
    Me.StartUpPosition = 1 ' Can gi?a màn hình
End Sub

' NÚT S?A BÊN frmMenuXuLyNhanCong
Private Sub btnSua_Click()
    Me.Hide
    
    Dim sheetUpper As String
    sheetUpper = UCase(Trim(TargetSheet))
    
    If InStr(sheetUpper, "DON") > 0 Or InStr(sheetUpper, "D?N") > 0 Then
        frmNhapDonVi.EditRowIndex = TargetRow
        On Error Resume Next
        frmNhapDonVi.LoadDataToEdit
        On Error GoTo 0
        frmNhapDonVi.Show
    Else
        frmNhapNhanCong.EditRowIndex = TargetRow
        On Error Resume Next
        frmNhapNhanCong.TargetSheet = TargetSheet
        frmNhapNhanCong.LoadDataToEdit
        On Error GoTo 0
        frmNhapNhanCong.Show
    End If
    
    Unload Me
End Sub

' NÚT XÓA: XÓA DÒNG TRÊN SHEET VÀ D?N D? LI?U LÊN
Private Sub btnXoa_Click()
    Dim ws As Worksheet
    Dim ans As VbMsgBoxResult
    Dim sheetUpper As String
    
    ans = MsgBox("Ban co chac chan muon XOA dong du lieu nay khong?", _
                 vbQuestion + vbYesNo + vbDefaultButton2, "Xac Nhan Xoa")
                 
    If ans = vbYes Then
        On Error Resume Next
        Set ws = ThisWorkbook.Sheets(TargetSheet)
        If ws Is Nothing Then
            For Each s In ThisWorkbook.Sheets
                If UCase(Trim(s.name)) = UCase(Trim(TargetSheet)) Then
                    Set ws = s
                    Exit For
                End If
            Next s
        End If
        On Error GoTo 0
        
        If ws Is Nothing Then
            MsgBox "Khong tim thay Sheet de xoa!", vbCritical, "Loi"
            Exit Sub
        End If
        
        If TargetRow >= 2 Then
            ' Xóa dòng th?c t? trên Sheet
            ws.Rows(TargetRow).Delete Shift:=xlUp
            ThisWorkbook.Save
            MsgBox "Da xoa va cap nhat lai danh sach thanh cong!", vbInformation, "Thong Bao"
            
            ' Refresh làm m?i l?i b?ng hi?n th? tuong ?ng
            sheetUpper = UCase(Trim(TargetSheet))
            On Error Resume Next
            If InStr(sheetUpper, "DON") > 0 Or InStr(sheetUpper, "D?N") > 0 Or InStr(sheetUpper, "VI") > 0 Then
                Call frmDonVi.LoadDataDonVi(False)
            Else
                Call frmNhanCong.LoadDataNhanCong(False)
            End If
            On Error GoTo 0
        End If
        Unload Me
    End If
End Sub

' NÚT H?Y
Private Sub btnHuy_Click()
    Unload Me
End Sub

