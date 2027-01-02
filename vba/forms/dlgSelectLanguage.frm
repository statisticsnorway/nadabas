VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} dlgSelectLanguage
   Caption         =   "Select Language"
   ClientHeight    =   2955
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   4215
   OleObjectBlob   =   "dlgSelectLanguage.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "dlgSelectLanguage"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim lancode As Integer

Private Sub OptionButton1_Click()
lancode = 3
End Sub
Private Sub OptionButton2_Click()
  lancode = 4
End Sub

Private Sub OptionButton3_Click()
    lancode = 5
End Sub


Private Sub OptionButton4_Click()
    lancode = 6
End Sub

Private Sub UserForm_Initialize()
    DropClose Me               ' get rid of Close button on frame
'    Translateform Me    ' translate all labels etc.
    OptionButton1.Caption = "English"
    OptionButton2.Caption = "Français"
    OptionButton3.Caption = "Português"
    OptionButton4.Caption = "Bahasa Indonesia"
    lancode = GetLanguageSetting(3)
    Select Case lancode
        Case 4: OptionButton2.Value = True
        Case 5: OptionButton3.Value = True
        Case 6: OptionButton4.Value = True
        Case Else
            lancode = 3
            OptionButton1.Value = True
    End Select
End Sub

Private Sub cmdCancel_Click()
   Me.Hide
End Sub

Private Sub cmdOK_Click()
 SetLanguageSetting lancode
 Me.Hide
End Sub
