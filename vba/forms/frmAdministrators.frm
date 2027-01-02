VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmAdministrators
   Caption         =   "Administrators"
   ClientHeight    =   6780
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   6750
   OleObjectBlob   =   "frmAdministrators.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmAdministrators"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

Public Sub Initialize()

Dim admin As clsAdministrator


    ListBox1.Clear
    For Each admin In CurrentDB.Administrators
       ListBox1.AddItem admin.UserName
    Next admin
    txtNewName.Text = ""
    If ListBox1.ListCount > 0 Then
       ListBox1.ListIndex = 0
    Else
        txtNewName = get_NTUserName
    End If

    Me.Caption = Me.Caption & "    " & CurrentDB.DbDisplayNameIf
End Sub



Private Sub cmdAdd_Click()
Dim admin As clsAdministrator
    If Len(Trim$(txtNewName.Text)) = 0 Then
       MsgBox GetMsg("M063"), vbCritical  'Please enter a name above
       Exit Sub
    End If
    If CurrentDB.AdministratorExists(txtNewName.Text) Then
       MsgBox txtNewName.Text & " " & GetMsg("M064"), vbCritical
       Exit Sub
    End If
    Set admin = New clsAdministrator
    admin.UserName = txtNewName.Text
    admin.AddToDB
    CurrentDB.Administrators.Add admin, admin.UserName
    Initialize
End Sub

Private Sub cmdDelete_Click()
Dim admin As clsAdministrator

    If ListBox1.ListIndex < 0 Then Exit Sub
    Set admin = New clsAdministrator '
    admin.UserName = ListBox1.Text
    admin.DeleteFromDB
    CurrentDB.Administrators.Remove admin.UserName
    Initialize
End Sub

Private Sub cmdFinish_Click()
   Me.Hide
End Sub

Private Sub UserForm_Initialize()
    Translateform Me    ' translate all labels etc.
End Sub
