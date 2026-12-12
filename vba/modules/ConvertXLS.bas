Attribute VB_Name = "ConvertXLS"
Option Explicit
Option Private Module

Global FileConversionInProgress As Boolean

Public Sub DoConvertToXlsb()
    Dim confirmed As Boolean
    If Not isAdministrator Or FileConversionInProgress Then Exit Sub
    ufConvertXls1.cancel = True
    ufConvertXls1.Show vbModal
    confirmed = Not ufConvertXls1.cancel
    Unload ufConvertXls1
    If confirmed Then ConvertBooksToXLSB
End Sub

Private Sub ConvertBooksToXLSB()
    Dim info As clsWorkBookInfo
    Dim complete As Boolean
    On Error GoTo Failed
    FileConversionInProgress = True
    CurrentDB.LoadWorkbookInfo
    Unload ufConvertXLS
    ufConvertXLS.CommandButton2.Visible = False
    ufConvertXLS.Show vbModeless
    complete = True
    For Each info In CurrentDB.WorkBooks
        If ufConvertXLS.StopRequested Then Exit For
        If Not ConvertOneWorkbook(info) Then complete = False
    Next info
    If ufConvertXLS.StopRequested Then
        ufConvertXLS.AddText GetMsg("M198")
    ElseIf complete Then
        ufConvertXLS.AddText GetMsg("M199")
    Else
        ufConvertXLS.AddText GetMsg("ConvertIncomplete")
    End If
Finished:
    FileConversionInProgress = False
    ufConvertXLS.CommandButton1.Visible = False
    ufConvertXLS.CommandButton2.Visible = True
    ufConvertXLS.Textcancel.Caption = ""
    Exit Sub
Failed:
    ufConvertXLS.AddText GetMsg("ConvertIncomplete") & vbCrLf & Err.Description
    Resume Finished
End Sub

Private Function ConvertOneWorkbook(ByVal info As clsWorkBookInfo) As Boolean
    Dim source As String, target As String, backup As String, ext As String
    Dim wb As Workbook, opened As Workbook
    Dim message As String, oldSecurity As Long
    On Error GoTo Failed
    oldSecurity = Application.AutomationSecurity
    source = GetFullWorkbookName(AppendBasePath(info.path) & "\" & info.WorkbookName)
    ufConvertXLS.AddText GetMsg1("M186", info.WorkbookName)
    If ufConvertXLS.StopRequested Then Exit Function
    If Len(source) = 0 Then
        message = GetMsg("M187")
    ElseIf MultipleFiles Then
        message = GetMsg("M189")
    Else
        ext = GetFileExtension(source)
        If StrComp(ext, "xlsb", vbTextCompare) = 0 Then
            ufConvertXLS.AddText GetMsg("M188")
            ConvertOneWorkbook = True
            Exit Function
        End If
        target = GetPath(source) & info.WorkbookName & ".xlsb"
        backup = GetPath(source) & "Backup_" & info.WorkbookName & "." & ext
        If fsFileExists(backup) Then message = GetMsg("M190")
        If fsFileExists(target) Then message = GetMsg("M191")
    End If
    If Len(message) > 0 Then GoTo Report
    For Each opened In Workbooks
        If StrComp(opened.Name, GetFilename(source), vbTextCompare) = 0 Then
            message = GetMsg("ConvertCloseFile")
            GoTo Report
        End If
    Next opened

    Application.AutomationSecurity = msoAutomationSecurityForceDisable
    Set wb = Workbooks.Open(Filename:=source, UpdateLinks:=0, AddToMru:=False)
    Application.AutomationSecurity = oldSecurity
    If wb.ReadOnly And Not fsFileIsReadOnly(source) Then
        message = GetMsg("ConvertCloseFile")
        GoTo Report
    End If
    message = GetMsg("M198")
    If Not EnsureWorkbookPasswordForConversion(wb) Then GoTo Report
    If ufConvertXLS.StopRequested Then GoTo Report
    If fsFileExists(target) Or fsFileExists(backup) Then
        message = GetMsg("M191")
        GoTo Report
    End If
    message = GetMsg("M194")
    wb.SaveAs Filename:=target, FileFormat:=xlExcel12, ReadOnlyRecommended:=wb.ReadOnlyRecommended, CreateBackup:=False
    If StrComp(wb.FullName, target, vbTextCompare) <> 0 Or Not wb.Saved Or wb.FileFormat <> xlExcel12 Then GoTo Report
    If Not fsFileExists(target) Then GoTo Report
    If FileLen(target) = 0 Then GoTo Report
    wb.Close SaveChanges:=False
    Set wb = Nothing
    ' Keep the registered original at its ordinary path until Excel commits the XLSB.
    message = GetMsg("M197")
    Name source As backup
    ufConvertXLS.AddText GetMsg1("M192", DropBasePath(backup))
    ufConvertXLS.AddText GetMsg1("M193", DropBasePath(target))
    ConvertOneWorkbook = True
    Exit Function
Failed:
    message = message & " " & Err.Description
    Resume Report
Report:
    On Error Resume Next
    Application.AutomationSecurity = oldSecurity
    If Not wb Is Nothing Then wb.Close SaveChanges:=False
    ufConvertXLS.AddText message
End Function

Private Function EnsureWorkbookPasswordForConversion(wb As Workbook) As Boolean
    Dim chosen As String
    If Usersettings.PasswordOnWB And Not wb.HasPassword Then
        If Not ChooseWorkbookPassword(GetMsg("FilePassConvert"), chosen) Then Exit Function
        wb.Password = chosen
    End If
    EnsureWorkbookPasswordForConversion = True
End Function
