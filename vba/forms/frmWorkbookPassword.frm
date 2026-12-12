VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmWorkbookPassword
   Caption         =   "NADABAS"
   ClientHeight    =   2796
   ClientLeft      =   108
   ClientTop       =   456
   ClientWidth     =   6084
   OleObjectBlob   =   "frmWorkbookPassword.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmWorkbookPassword"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit
Private accepted As Boolean
Private existing As Boolean

Public Function Choose(ByVal purpose As String, ByRef chosen As String, Optional ByVal current As Boolean = False) As Boolean
    chosen = vbNullString
    accepted = False
    existing = current
    If existing Then
        lblNew.Caption = GetMsg("MasterPasswordLabel")
        lblConfirm.Visible = False
        txtConfirm.Visible = False
    End If
    lblPurpose.Caption = purpose
    Me.Show vbModal
    If accepted Then chosen = txtNew.Text
    Choose = accepted
End Function

Private Sub UserForm_Initialize()
    Translateform Me
End Sub

Private Sub cmdOK_Click()
    If existing Then
        If Len(txtNew.Text) > 0 Then
            accepted = True
            Me.Hide
        End If
        Exit Sub
    End If
    If Len(Trim$(txtNew.Text)) = 0 Or Len(txtNew.Text) > 15 Then
        MsgBox GetMsg("FilePassLength"), vbExclamation, "NADABAS"
        Exit Sub
    End If
    If StrComp(txtNew.Text, txtConfirm.Text, vbBinaryCompare) <> 0 Then
        MsgBox GetMsg("FilePassMismatch"), vbExclamation, "NADABAS"
        txtConfirm.Text = vbNullString
        txtConfirm.SetFocus
        Exit Sub
    End If
    accepted = True
    Me.Hide
End Sub

Private Sub cmdCancel_Click()
    Me.Hide
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then
        Cancel = True
        Me.Hide
    End If
End Sub
