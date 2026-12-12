Attribute VB_Name = "cmdSatteliteSystem"
Option Private Module
Option Explicit

'
Public Sub ExportOneWorkbook()
'  *******************************************************
'   Export a workbook (Not to a sattelite)
'  *******************************************************

'   First the workbook will load and save data to be fully synchronised
'   and the workbook is saved
'   Then the workbook is saved as .. outside the scope of the basefolder.
'
'   The book is marked as exportported (reserved and exported)

    OpenDb
    CurrentDB.LoadGroupNames
    CurrentDB.LoadWorkbookInfo
    CloseDB

    Load frmOpenWorkbooks
    frmOpenWorkbooks.cmdOpen.Caption = "Export"
    frmOpenWorkbooks.Initialize
       frmOpenWorkbooks.Show vbModal
    If frmOpenWorkbooks.Returncode = 1 Then
       If OpenAndTest(frmOpenWorkbooks.WBtoOpen) Then
           DoExportOneWorkbook frmOpenWorkbooks.WBtoOpen
       End If
     End If
    Unload frmOpenWorkbooks

End Sub


Public Sub ExportWorkbookToSatellite()

'  *******************************************************
'   Transfer a workbook to the sattelite system
'  *******************************************************

'   First the workbook will load and save data to be fully synchronised
'   and the workbook is save
'   Then the workbook is saved as .. outside the scope of the basefolder.
'
'   The book is marked as exportported (reserved and exported)



    OpenDb
    CurrentDB.LoadGroupNames
    CurrentDB.LoadWorkbookInfo
    CloseDB

    Load frmOpenWorkbooks
    frmOpenWorkbooks.cmdOpen.Caption = "Transfer"
    frmOpenWorkbooks.Initialize
       frmOpenWorkbooks.Show vbModal
    If frmOpenWorkbooks.Returncode = 1 Then
       If OpenAndTest(frmOpenWorkbooks.WBtoOpen) Then
           DoExportWorkbook frmOpenWorkbooks.WBtoOpen
       End If
     End If
    Unload frmOpenWorkbooks
    End Sub

Private Function OpenAndTest(WBtoOpen As clsWorkBookInfo) As Boolean
Dim rc As Integer
'
'     open the workbook
'
    rc = DoOpenWorkbook(WBtoOpen, 0)
    If rc = 1 Then
       MsgBox "Workbook is " & WBtoOpen.Status & " and cannot be transferred/exported", vbCritical
       LastOpenWorkbook.Close
       OpenAndTest = False
       Exit Function
    End If
    If rc = 2 Then
       MsgBox GetMsg("M173"), vbCritical
       OpenAndTest = False
       Exit Function
    End If
    OpenAndTest = True

End Function
Private Sub DoExportOneWorkbook(WBtoOpen As clsWorkBookInfo)

'                       export, no sattelite

Dim awb As Workbook
Dim WBD As clsWBData
Dim tid As Date

Dim WBinfo As clsWorkBookInfo
Dim namesheet As Worksheet
Dim sync As Boolean
Dim UserName As String
Dim s As String
Dim newfname As String

    Set awb = LastOpenWorkbook
    Load dlgExportWB
    dlgExportWB.lbWBName = awb.name
    dlgExportWB.Show vbModal
    If dlgExportWB.Returncode = False Then
       Unload dlgExportWB
       Exit Sub
    End If
    sync = dlgExportWB.cbSyncronize.value
    UserName = dlgExportWB.txtUsername.Text
    Unload dlgExportWB


     If sync Then
        If DoSyncronize(awb, False) = False Then
            Exit Sub
        End If
   End If

'   now ready to save as (Get new filename
'


    s = BrowseFolder(GetMsg("M174"))
    If s <> "" Then
        newfname = s & "\" & awb.name
    Else
        Exit Sub
    End If


'  now get the fileinfo from BASEDB and mark as transferrred
    Set WBinfo = BaseDb.GetCurrentWbInfo(awb)
    WBinfo.Status = "Exported"
    WBinfo.ReservedBy = UserName
    WBinfo.ReservedDate = Now()
    WBinfo.FreeOrReserveinDB

    Set WBD = GetWbData(awb.fullname)   ' also mark in the WBD
    WBD.Registered = False               ' this is no longer registered in basedatabase
    WBD.ReservedBy = False

'
'   create tab with filename (original) and templates
'
     Set namesheet = awb.Worksheets.Add(, Worksheets(Worksheets.count))   'ADD AS LAST
     namesheet.name = "NADABASExportInfo"
     namesheet.Cells(1, 1).value = WBinfo.RelPath
     namesheet.Cells(1, 2).value = WBinfo.WorkbookName
     namesheet.Visible = xlSheetVeryHidden

     cmdShowHide.ShowOrHide xlSheetVeryHidden, awb
'

    Application.DisplayAlerts = False    ' no reason to get overwrite message
    awb.SaveAs filename:=newfname
    Application.DisplayAlerts = True

    MsgBox GetMsg1("M175", newfname), vbInformation
    awb.Close    ' now close the workbook

End Sub


Private Sub DoExportWorkbook(WBtoOpen As clsWorkBookInfo)

Dim awb As Workbook
Dim WBD As clsWBData
Dim tid As Date
Dim SatFileName As String, chosen As String
Dim SatPath As String
Dim WBinfo As clsWorkBookInfo
Dim namesheet As Worksheet
Dim sync As Boolean

    Set awb = LastOpenWorkbook
    Load dlgTransferExport
    dlgTransferExport.lbWBName = awb.name
    dlgTransferExport.lbSatteliteName = SatelliteDB.DbDisplayName
    dlgTransferExport.Show vbModal
    If dlgTransferExport.Returncode = False Then
       Unload dlgTransferExport
       Exit Sub
    End If
    sync = dlgTransferExport.cbSyncronize.value
    Unload dlgTransferExport
    If Not ChooseWorkbookPassword(GetMsg("FilePassSatellite"), chosen) Then Exit Sub


     If sync Then
        If DoSyncronize(awb, False) = False Then
            Exit Sub
        End If
   End If

'   now ready to save in the target system
'


' first we need to open the target dabase
     If OpenSatteliteDB = False Then Exit Sub
     Set CurrentDB = SatelliteDB

'  now get the fileinfo from BASEDB and mark as transferrred
    Set CurrentDB = BaseDb
    Set WBinfo = BaseDb.GetCurrentWbInfo(awb)
    WBinfo.Status = "Transferred"
    WBinfo.ReservedBy = get_NTUserName
    WBinfo.ReservedDate = Now()
    WBinfo.FreeOrReserveinDB

    Set WBD = GetWbData(awb.fullname)   ' also mark in the WBD
    WBD.Registered = False               ' this is no longer registered in basedatabase
    WBD.ReservedBy = False

'   now save fileinfo in the sattelite
    Set CurrentDB = SatelliteDB

    WBinfo.SaveInDB
    SatelliteDB.LoadWorkbookInfo
'
'   create tab with filename (original) and templates
'
     Set namesheet = awb.Worksheets.Add(, Worksheets(Worksheets.count))   'ADD AS LAST
     namesheet.name = "NADABASTransferInfo"
     namesheet.Cells(1, 1).value = WBinfo.RelPath
     namesheet.Cells(1, 2).value = WBinfo.WorkbookName
     namesheet.Visible = xlSheetVeryHidden

     cmdShowHide.ShowOrHide xlSheetVeryHidden, awb
'
'     save to Sattelite (and make folder as nessecary)
'
    SatPath = AppendBasePath(WBinfo.RelPath)

    InterfaceFileScripting.CreateFolder SatPath

    SatFileName = SatPath & "\" & awb.name
    Application.DisplayAlerts = False    ' no reason to get overwrite message
    awb.SaveAs filename:=SatFileName, Password:=chosen
    Application.DisplayAlerts = True
    Set CurrentDB = BaseDb

    MsgBox GetMsg("M176") & vbCrLf & SatFileName, vbInformation
    awb.Close    ' now close the workbook

End Sub

Private Function DoSyncronize(awb As Workbook, usebatchlog As Boolean) As Boolean
'
'   synchronize with da as requested
'
    BatchRunData.ConsolidationSilent = True
    DoSyncronize = True
    FillDBGlobals awb                  ' Fill DBGlobals if it exists
    GetYear                             ' get data to delimit year
    If TestDefinitions(awb, True) Then  ' Test that Defintions are Ok
        If ScanTableDefTest.DBLinkHasOffRows Then
            If (MsgBox(GetMsg("M111A") & vbCrLf & GetMsg("M111B"), vbYesNo)) = vbNo Then
                  DoSyncronize = False
                  Exit Function
            End If
        End If
        GetDataToRangeForLoadAndSave awb
        DoSaveDataForLoadAndSave awb
        If usebatchlog = False Then
           LoadAndSaveMessage awb
        End If

    Else
        If MsgBox(GetMsg("M177"), vbYesNo) = vbNo Then
            DoSyncronize = False
        End If
   End If

End Function

Public Sub ImportOneWorkboook()

'   import a workbook that has been exportedd (not sattelite)
'
' locate the file
'
    Dim importFile As String, masterInfo As clsWorkBookInfo
    importFile = FileOpenDialog(GetMsg("M178"), "Excel files (*.xls;*.xlsb;*.xlsx;*.xlsm)", "*.xls;*.xlsb;*.xlsx;*.xlsm", "Select")
    If Len(importFile) = 0 Then Exit Sub
    Set CurrentDB = BaseDb
    CurrentDB.LoadWorkbookInfo
    Set masterInfo = BaseDb.GetNamedWBInfo(DropFileType(GetFilename(importFile)))
    If masterInfo Is Nothing Then
        MsgBox GetMsg1("M179", GetFilename(importFile)) & vbCrLf & GetMsg("M180"), vbInformation
        Exit Sub
    End If
    If masterInfo.Status <> "Exported" Then
        MsgBox GetMsg1("M181", masterInfo.WorkbookName) & vbCrLf & GetMsg("M180"), vbInformation
        Exit Sub
    End If
    If ImportReturnedFile(importFile, masterInfo, Nothing, False) Then MsgBox GetMsg("M183"), vbInformation
End Sub

Private Function ImportReturnedFile(ByVal source As String, ByVal masterInfo As clsWorkBookInfo, _
    ByVal satelliteInfo As clsWorkBookInfo, ByVal sync As Boolean) As Boolean
    Dim master As New clsImportMaster
    Dim wb As Workbook, marker As Worksheet, sheetName As String
    Dim wasConverting As Boolean, wasSilent As Boolean, failure As String, committed As Boolean
    wasConverting = FileConversionInProgress
    wasSilent = BatchRunData.ConsolidationSilent
    On Error GoTo Failed
    Set CurrentDB = BaseDb
    If Not master.Prepare(masterInfo, source) Then Exit Function
    If satelliteInfo Is Nothing Then
        sheetName = "NADABASExportInfo"
    Else
        sheetName = "NADABASTransferInfo"
        Set CurrentDB = SatelliteDB
    End If
    FileConversionInProgress = True
    Set wb = OpenExchangeWorkbook(source)
    FileConversionInProgress = wasConverting
    Set CurrentDB = BaseDb
    If wb Is Nothing Then GoTo Finished
    On Error Resume Next
    Set marker = wb.Worksheets(sheetName)
    On Error GoTo Failed
    If marker Is Nothing Then GoTo InvalidMarker
    If StrComp(CStr(marker.Cells(1, 2).Value), masterInfo.WorkbookName, vbTextCompare) <> 0 Then GoTo InvalidMarker
    If sync Then
        If Not DoSyncronize(wb, True) Then GoTo Finished
    End If
    If Not master.SaveReturned(wb, sheetName) Then GoTo Finished
    committed = True
    If sync Then
        BatchLog.AddWBnameToBatchLog masterInfo.WorkbookName
        BatchLog.AddLoadStatToBatchLog LoadStats.CellsGet, LoadStats.CellsTested, LoadStats.AllMissing, LoadStats.CellsCleared, LoadStats.CellsFormula, LoadStats.CellFormMiss
        BatchLog.AddSaveStatToBatchLog SaveStats.CellsPut, SaveStats.CellsTested
    End If
    ReleaseImportedWorkbook masterInfo
    If Not satelliteInfo Is Nothing Then
        Set CurrentDB = SatelliteDB
        ReleaseImportedWorkbook satelliteInfo
    End If
    ImportReturnedFile = True
Finished:
    FileConversionInProgress = wasConverting
    BatchRunData.ConsolidationSilent = wasSilent
    Set CurrentDB = BaseDb
    If Not wb Is Nothing Then wb.Close SaveChanges:=False
    If Len(failure) > 0 Then MsgBox failure, vbExclamation, "NADABAS"
    Exit Function
InvalidMarker:
    failure = GetMsg1("M182", masterInfo.WorkbookName) & vbCrLf & GetMsg("M180")
    GoTo Finished
Failed:
    failure = Err.Description
    If committed Then failure = GetMsg("MasterStatusFailed") & vbCrLf & failure
    Resume Finished
End Function

Private Sub ReleaseImportedWorkbook(ByVal info As clsWorkBookInfo)
    info.Status = ""
    info.ReservedBy = ""
    info.ReservedDate = ""
    info.FreeOrReserveinDB
End Sub

Public Sub ImportWorkbookFromSatellite()

'  *******************************************************
'   Import workbooks from sattelite system
'  *******************************************************
'
'  First create a list of workbooks that may be imported
'
Dim WBs As Collection
Dim WBinfo As clsWorkBookInfo
Dim awb As Workbook
Dim WBName As String
Dim SaveasName As String
Dim BaseWBInfo As clsWorkBookInfo
Dim namesheet As Worksheet
Dim original As Boolean
Dim ImportedFiles As String
Dim sync As Boolean
     ImportedFiles = ""
     If OpenSatteliteDB = False Then Exit Sub
     CurrentDB.LoadWorkbookInfo
     Set CurrentDB = SatelliteDB
     CurrentDB.LoadWorkbookInfo
     Set WBs = New Collection
     For Each WBinfo In CurrentDB.WorkBooks
         If WBinfo.Status = "Transferred" Then
            WBs.Add WBinfo
         End If
     Next WBinfo


     '
     If WBs.count = 0 Then
        MsgBox GetMsg("M184"), vbInformation 'No exported workbooks found in satelliteDB
        Set CurrentDB = BaseDb
        Exit Sub
     End If

    Load frmSatelliteImport
    frmSatelliteImport.Initialize WBs
    frmSatelliteImport.Show
    If frmSatelliteImport.Returncode = False Then
          Unload frmSatelliteImport
          Set CurrentDB = BaseDb
          Exit Sub
    End If
    Set WBs = frmSatelliteImport.WBsToOpen
    sync = frmSatelliteImport.cbSyncronize
    Unload frmSatelliteImport

         '
     ' check that workbooks is marked and Transferred in base system
     '
     For Each WBinfo In WBs
        WBinfo.DontCopy = False
        Set BaseWBInfo = BaseDb.GetNamedWBInfo(WBinfo.WorkbookName)
        If BaseWBInfo Is Nothing Then
            MsgBox GetMsg1("M179", WBinfo.WorkbookName) & vbCrLf & GetMsg("M180"), vbInformation '%1 has been removed from base system / Workbook will not be imported
            WBinfo.DontCopy = True
        Else
          If BaseWBInfo.Status <> "Transferred" Then
            MsgBox GetMsg1("M181", WBinfo.WorkbookName) & vbCrLf & GetMsg("M180"), vbInformation '%1 has been freed in base system /Workbook will not be imported
            WBinfo.DontCopy = True
          End If
        End If
     Next WBinfo

    If sync Then
       BatchLog.StartBatchLog
    End If

    Application.ScreenUpdating = True

    For Each WBinfo In WBs
        If Not WBinfo.DontCopy Then
            Set CurrentDB = BaseDb
            Set BaseWBInfo = BaseDb.GetNamedWBInfo(WBinfo.WorkbookName)
            Set CurrentDB = SatelliteDB
            WBName = GetFullWorkbookName(WBinfo.path & "\" & WBinfo.WorkbookName)
            Set CurrentDB = BaseDb
            If MultipleFiles Or Len(WBName) = 0 Then
                MsgBox GetMsg1("M118", WBinfo.WorkbookName), vbExclamation
                Exit For
            End If
            If Not ImportReturnedFile(WBName, BaseWBInfo, WBinfo, sync) Then Exit For
            ImportedFiles = ImportedFiles & WBinfo.WorkbookName & vbCrLf
        End If
    Next WBinfo

'    If sync Then                    ' lie to keep batchlog active
'       BatchLog.StopBatchLog
'    End If

    Application.ScreenUpdating = True
    MsgBox GetMsg1("M185", ImportedFiles), vbInformation  '%1 has been imported"



End Sub

Public Sub CopyWorkbooksToSatellite()
Dim WBs As Collection
Dim WBinfo As clsWorkBookInfo
Dim TargetWBInfo As clsWorkBookInfo
Dim awb As Workbook
Dim WBD As clsWBData
Dim WBName As String
Dim SatFileName As String, chosen As String
Dim SatPath As String
Dim CopiedWorkbooks As String

'  *******************************************************
'   Copy workbooks to sattelite system
'  *******************************************************
'
'  First create a list of workbooks that may be copied
'
    CopiedWorkbooks = ""
    OpenDb
    CurrentDB.LoadGroupNames
    CurrentDB.LoadWorkbookInfo
    CloseDB
    If OpenSatteliteDB = False Then Exit Sub
    Set CurrentDB = SatelliteDB
    SatelliteDB.LoadWorkbookInfo

    Set CurrentDB = BaseDb

    Load frmSelectWorkbooksToCopy
    frmSelectWorkbooksToCopy.Initialize
    frmSelectWorkbooksToCopy.Show
    If frmSelectWorkbooksToCopy.Returncode = False Then Exit Sub
    Set WBs = frmSelectWorkbooksToCopy.WBsToOpen
    Unload frmSelectWorkbooksToCopy
    If WBs.count = 0 Then Exit Sub
    If Not ChooseWorkbookPassword(GetMsg("FilePassCopies"), chosen) Then Exit Sub
'
'  copy workbooks to sattelite system
'  if a workbook exists as transfreed in the sattelite system, then it is not copied
'
    For Each WBinfo In WBs
        WBinfo.DontCopy = False
        Set TargetWBInfo = SatelliteDB.GetNamedWBInfo(WBinfo.WorkbookName)
        If Not TargetWBInfo Is Nothing Then
            If TargetWBInfo.Status = "Transferred" Then
                WBinfo.DontCopy = True
            End If
        End If
     Next WBinfo

'
    Application.ScreenUpdating = False

    For Each WBinfo In WBs
        If WBinfo.DontCopy = False Then

'  now get the fileinfo from BASEDB
            Set CurrentDB = BaseDb
            WBName = GetFullWorkbookName(WBinfo.path & "\" & WBinfo.WorkbookName)
            Set awb = OpenExchangeWorkbook(WBName)
            If awb Is Nothing Then Exit For

            Set WBD = GetWbData(awb.fullname)   ' also mark in the WBD
            WBD.Registered = False               ' this is no longer registered in basedatabase
            WBD.ReservedBy = ""                   ' to avaiod message of free etc when closing

'   now save fileinfo in the sattelite
            Set CurrentDB = SatelliteDB
            WBinfo.Status = "Copied"
            WBinfo.SaveInDB
            SatelliteDB.LoadWorkbookInfo
'
'   create make template very hidden
'
             cmdShowHide.ShowOrHide xlSheetVeryHidden, awb      ' also all templates
'
'     save to Sattelite (and make folder as nessecary
'
            SatPath = AppendBasePath(WBinfo.RelPath)

            InterfaceFileScripting.CreateFolder SatPath

            SatFileName = SatPath & "\" & awb.name
            Application.DisplayAlerts = False    ' no reason to get overwrite message
            awb.SaveAs filename:=SatFileName, Password:=chosen
            Application.DisplayAlerts = True
            awb.Close
            Set CurrentDB = BaseDb
             CopiedWorkbooks = CopiedWorkbooks & vbCrLf & WBinfo.WorkbookName
        Else
              CopiedWorkbooks = CopiedWorkbooks & vbCrLf & WBinfo.WorkbookName & "not copied (Exported)"
        End If
    Next WBinfo

    Set CurrentDB = BaseDb                   ' make sure, in case nothing is imported

    Application.ScreenUpdating = True
    MsgBox "Workbooks has been copied " & CopiedWorkbooks, vbOKOnly

End Sub

Private Function OpenExchangeWorkbook(ByVal filename As String) As Workbook
    On Error GoTo OpenFailed
    Set OpenExchangeWorkbook = Workbooks.Open(filename:=filename, UpdateLinks:=False)
    Exit Function
OpenFailed:
    MsgBox GetMsg1("M118", vbCrLf & filename & vbCrLf & Err.Description), vbExclamation, "NADABAS"
End Function

Private Function FileOpenDialog(sTitle As String, _
  sDesc As String, _
  sFilter As String, _
  sButtonName As String) As String
  FileOpenDialog = ""
  With Application.FileDialog(msoFileDialogOpen)
    .ButtonName = sButtonName
    .initialFilename = ""
    .Filters.Clear
    .Filters.Add sDesc, sFilter, 1
    .Title = sTitle
    .AllowMultiSelect = False
    If .Show = -1 Then FileOpenDialog = .SelectedItems(1)
  End With
End Function
