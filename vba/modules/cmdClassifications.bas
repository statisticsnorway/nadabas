Attribute VB_Name = "cmdClassifications"
Option Private Module
Option Explicit

Dim ClassBook As Workbook


Public Sub ViewClassifications()
' *******************
' called from Ribbon
' *******************
 '
'    ************************************************************************
'    *                                                                      *
'    *   View Classifications (Browse only)                                *
'    *                                                                      *
'    ************************************************************************
'
'
   ViewOrManageClassifications False, BaseDb

End Sub
Public Sub ViewClassifcationsExch()
' *******************
' called from Ribbon
' *******************
 '    ************************************************************************
'    *                                                                      *
'    *  View Classifications (Browse only)  ExchangeDB                                                         *
'    *                                                                      *
'    ************************************************************************
'
     ViewOrManageClassifications False, ExchDB
     Set CurrentDB = BaseDb
End Sub

Public Sub ManageClassifications()
' *******************
' called from Ribbon
' *******************
 '    ************************************************************************
'    *                                                                      *
'    *   Manage Classification                                              *
'    *                                                                      *
'    ************************************************************************
'
   ViewOrManageClassifications True, BaseDb
End Sub

Public Sub ManageClassificationsExch()
' *******************
' called from Ribbon
' *******************
 '    ************************************************************************
'    *                                                                      *
'    *     Manage Classification   Exchange DB                                                      *
'    *                                                                      *
'    ************************************************************************
'
   ViewOrManageClassifications True, ExchDB
   Set CurrentDB = BaseDb
End Sub

'
'
'

Private Sub ViewOrManageClassifications(doManage As Boolean, ByVal Database As clsDB)

'
Dim CClass As clsClassification
Dim first As Boolean
    Set CurrentDB = Database
    OpenDb
    CurrentDB.LoadKeyNames
    CurrentDB.LoadClassifications     ' get classifications if any
    CurrentDB.LoadDimensionClass
    CurrentDB.LoadClassDescriptions
    CurrentDB.LoadDimensions                       ' tabledefinition may be need as we go on
    CloseDB

    Load frmClassification
    frmClassification.SetImportDatabase Database
    frmClassification.Initialize doManage
    frmClassification.Show vbModal
    Select Case frmClassification.Returncode
    Case 1
' new
     CreateClassWorkbook frmClassification.ClassnameToEdit, True
    Case 2
' edit
     CreateClassWorkbook frmClassification.ClassnameToEdit, True
     FillClassWorkbook CurrentDB.Classifications(frmClassification.ClassnameToEdit), True
    Case 3
'
' export classifications
'
    ExportClassifications
    Case Else
        Unload frmClassification
        Exit Sub
    End Select

    Unload frmClassification
    End Sub


Public Sub TestClassLen(CClass As clsClassification)
Dim field As clsFieldNames
Dim DCItem As clsDimClass
Dim Keyname As clsKeyName
Dim minlen As Long
Dim Dimensions As Collection
Dim CItem As clsClassItem
Dim s As String
Dim n As Long

    Set Dimensions = New Collection
    CurrentDB.LoadDimensionClass
    For Each DCItem In CurrentDB.DimensionClasses
        If DCItem.classname = CClass.classname Then
           Dimensions.Add DCItem
        End If
    Next DCItem
    minlen = 254
    For Each DCItem In Dimensions
       For Each Keyname In CurrentDB.KeyNames
              For Each field In Keyname.TableDefinition
                  If UCase$(field.name) = UCase$(DCItem.Dimensionname) Then
                     If field.Length < minlen Then
                        minlen = field.Length
                     End If
                  End If
              Next field
        Next Keyname
    Next DCItem
    s = ""
    n = 0
    For Each CItem In CClass.Items
        If Len(CItem.code) > minlen Then

           n = n + 1
           If n > 20 Then
              s = s & vbCrLf & "more ..."
              Exit For
           End If
           s = s & vbCrLf & CItem.code
        End If
    Next CItem
    If Len(s) <> 0 Then
       MsgBox GetMsg("M041") & s 'Following codes are too long to fit
    End If

End Sub
