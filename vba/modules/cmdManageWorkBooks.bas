Attribute VB_Name = "cmdManageWorkBooks"
Option Explicit
Option Private Module

'
' Functions to manage workbooks (including register workbook)
'
'

Public Sub ManageWorkbooks()
' *******************
' called from Ribbon
' *******************
'
'
    OpenDb
    CurrentDB.LoadKeyNames
    CurrentDB.LoadGroupNames
    CurrentDB.LoadWorkbookInfo
    CloseDB

    If CurrentDB.GroupNames.count = 0 Then
      MsgBox GetMsg("M115"), vbOKOnly             'No workbooks has been registered
      Exit Sub
    End If

    Load frmManageWorkBooks
    frmManageWorkBooks.Initialize
    frmManageWorkBooks.Show vbModal
    Unload frmManageWorkBooks

End Sub
