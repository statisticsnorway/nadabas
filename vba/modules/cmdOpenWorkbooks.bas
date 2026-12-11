Attribute VB_Name = "cmdOpenWorkbooks"
Option Explicit
Option Private Module

'
' Functions ralted to Open Workbooks from Ribbon
'
'

Global MenuLastTab As Long      ' last tab used on ufmenu
Global MenuLastIndex As Long    ' last file - index used

Global LastOpenWorkbook As Workbook
Global LastOpenFullName As String


Public Sub OpenWorkbooks()
'  *******************
'  called from ribbon
'  *******************
    OpenDb
    CurrentDB.LoadGroupNames
    CurrentDB.LoadWorkbookInfo
    CloseDB

    If CurrentDB.GroupNames.count = 0 Then
      MsgBox GetMsg("M115"), vbOKOnly   'No workbooks has been registered
      Exit Sub
    End If

    Load frmOpenWorkbooks

    frmOpenWorkbooks.Initialize
    frmOpenWorkbooks.Show vbModal
    If frmOpenWorkbooks.Returncode = 1 Then
       DoOpenWorkbook frmOpenWorkbooks.WBtoOpen, Usersettings.UpdateExternalLinks
     End If
    Unload frmOpenWorkbooks


End Sub



Public Function DoOpenWorkbook(WBtoOpen As clsWorkBookInfo, xULinks As Variant) As Long

'
' Called from OpenWorkbooks (the Menu) and  DoBatchUpdate and Export Workbook
'
' returns -1 if already open
'         0 if OK
'         1 if workbook is open as readonly
'         2 if workbook cannot be opened
'         3 if a silent batch cannot open the workbook without user input
'
'  LastOpenWorkBook is set to the WorkbookObject or Nothing

Dim ftop As Variant
Dim filter As String
Dim silentBatch As Boolean
Dim wbdata As New clsWBData
'
'
'

   silentBatch = BatchRunInProgress And BatchRunData.ConsolidationSilent
   On Error GoTo nofile:

    LastOpenFullName = GetFullWorkbookName(WBtoOpen.path & "\" & WBtoOpen.WorkbookName)
    If LastOpenFullName = "" Then GoTo nofile:

    If MultipleFiles Then
        Load dlgSelectExcelFile
        dlgSelectExcelFile.Initialize GetPath(LastOpenFullName), WBtoOpen.WorkbookName
        dlgSelectExcelFile.Show vbModal

        If dlgSelectExcelFile.cancel Then
           DoOpenWorkbook = 2
           Unload dlgSelectExcelFile
           Exit Function
        End If


        LastOpenFullName = WBtoOpen.path & "\" & dlgSelectExcelFile.FileSelected
        Unload dlgSelectExcelFile
     End If
'
' LastOpenFullName now contains path and extension
'
   Set wbdata = AddWBDataColl(LastOpenFullName)
'
'    check if already opended
'
   On Error Resume Next
   Set LastOpenWorkbook = Nothing
   Set LastOpenWorkbook = Application.WorkBooks(GetFilename(LastOpenFullName))

   On Error GoTo OpenError:
   If Not LastOpenWorkbook Is Nothing Then
      LastOpenWorkbook.Activate
      DoOpenWorkbook = -1
      Exit Function
   End If



    If CurrentDB.DbIsSatellite Then
'
'     ***** Satellite  *****
'
       wbdata.DoOpenWorkbookOpen = True
       wbdata.GetDataFromWbInfo WBtoOpen
       wbdata.Protected = True
       If WBtoOpen.Status = "Transferred" Then
          Set LastOpenWorkbook = OpenRegisteredFile(LastOpenFullName, False, False, silentBatch)
          wbdata.Protected = False
          DoOpenWorkbook = 1
          If LastOpenWorkbook.ReadOnly Then
              DoOpenWorkbook = 1
           End If
        Else
           Set LastOpenWorkbook = OpenRegisteredFile(LastOpenFullName, False, True, silentBatch)
           wbdata.Protected = True
           DoOpenWorkbook = 1
        End If
     Else
'
'   ****** Not Sattelite *****************
'
        wbdata.DoOpenWorkbookOpen = True
        wbdata.GetDataFromWbInfo WBtoOpen
        If wbdata.Protected Or wbdata.ReadOnly Or wbdata.FileIsReadOnly Or wbdata.Transferred Or wbdata.Exported Then
           If CurrentDB.DbIsSatellite = False Then
               ProtectMessage WBtoOpen, wbdata                 ' inform user
           End If
           wbdata.ReadOnly = True
           Set LastOpenWorkbook = OpenRegisteredFile(LastOpenFullName, False, True, silentBatch)
           DoOpenWorkbook = 1
        Else
           Set LastOpenWorkbook = OpenRegisteredFile(LastOpenFullName, xULinks, False, silentBatch)
           DoOpenWorkbook = 0
           If LastOpenWorkbook.ReadOnly Then
              DoOpenWorkbook = 1
           End If
        End If
'
        If DoOpenWorkbook = 0 Then
           If silentBatch And Usersettings.PasswordOnWB And Not LastOpenWorkbook.HasPassword Then GoTo NeedsInput
           If Not EnsureWorkbookPassword(LastOpenWorkbook) Then
              LastOpenWorkbook.Close SaveChanges:=False
              Set LastOpenWorkbook = Nothing
              RemoveWBDataColl wbdata.WBName
              DoOpenWorkbook = 2
              Exit Function
           End If
        End If
   End If



   LastOpenWorkbook.Saved = True

   If CurrentDB.DbIsSatellite Then Exit Function
'
'   test if there is a need for update
'
   If BatchRunInProgress = False And Usersettings.NoTestAtOpen = False Then
      If DoOpenWorkbook = 0 Then     ' ie. not redonly
'
'  Check if data in database has been changed after last Get
'
         TestGetData
       End If
    End If
   Exit Function

nofile:
    MsgBox GetMsg("M117") & vbCrLf & _
           WBtoOpen.path & "\" & WBtoOpen.WorkbookName & vbCrLf & vbCrLf & _
           GetMsg("M117B"), vbExclamation, "Nadabas"
    DoOpenWorkbook = 2
    Exit Function
NeedsInput:
   LastOpenWorkbook.Close SaveChanges:=False
   Set LastOpenWorkbook = Nothing
OpenError:
   If silentBatch Then
       RemoveWBDataColl wbdata.WBName
       DoOpenWorkbook = 3
       Exit Function
   End If
   RemoveWBDataColl wbdata.WBName
   MsgBox GetMsg1("M118", vbCrLf & err.Description), vbOKOnly  'Unable to open file
   DoOpenWorkbook = 2

End Function





Private Function OpenRegisteredFile(ByVal fileName As String, ByVal links As Variant, ByVal readOnly As Boolean, ByVal silentBatch As Boolean) As Workbook
    If silentBatch Then
        Set OpenRegisteredFile = Workbooks.Open(fileName, UpdateLinks:=links, ReadOnly:=readOnly, _
            Password:=vbNullString, WriteResPassword:=vbNullString)
    Else
        Set OpenRegisteredFile = Workbooks.Open(fileName, UpdateLinks:=links, ReadOnly:=readOnly)
    End If
End Function

 Public Sub ProtectMessage(WBtoOpen As clsWorkBookInfo, wbdata As clsWBData)
     If wbdata.FileIsReadOnly Then
       MsgBox GetMsg("M119A") & vbCrLf & GetMsg("M119B"), vbExclamation 'The excell file is ReadOnly / It will open as read only
              Exit Sub
     End If
     If wbdata.ReadOnly Then
       MsgBox GetMsg("M120A") & vbCrLf & GetMsg("M119B"), vbExclamation   'You have no Permissions to alter this workbook / It will open as read only
              Exit Sub
    End If
    If wbdata.Protected Then
       MsgBox GetMsg2("M121A", WBtoOpen.ReservedBy, WBtoOpen.ReservedDate) & vbCrLf & GetMsg("M119B"), vbExclamation
               'This workbook is reserved by %1 at &2It will open as read only
     End If
    If wbdata.Transferred Or wbdata.Exported Then
       MsgBox GetMsg2("M122A", WBtoOpen.ReservedBy, WBtoOpen.ReservedDate) & vbCrLf & GetMsg("M119B"), vbExclamation
       'This workbook is exported by %1 at &2It will open as read only

     End If
 End Sub
