Attribute VB_Name = "ConvertXLS"
Option Explicit
Option Private Module

Global FileConversionInProgress As Boolean


Public Sub DoConvertToXlsb()
     ufConvertXls1.Show vbModal
     If ufConvertXls1.cancel Then Exit Sub
     ConvertBooksToXLSB
End Sub




Private Sub ConvertBooksToXLSB()

Dim WBinfo As clsWorkBookInfo
Dim FileExt As String
Dim fullname As String
Dim backupname As String
Dim NewName As String

Dim sFullName As String
Dim sBackupName As String
Dim sNewName As String

Dim converted As Workbook
Dim ReadOnly As Boolean
'
    OpenDb
    CurrentDB.LoadWorkbookInfo
    CloseDB

    ufConvertXLS.CommandButton2.Visible = False
    ufConvertXLS.Show vbModeless
    FileConversionInProgress = True
    ' Keep Excel visible for its native file-password prompt.

    For Each WBinfo In CurrentDB.WorkBooks
        ufConvertXLS.AddText GetMsg1("M186", WBinfo.path & "\" & WBinfo.WorkbookName)
        fullname = GetFullWorkbookName(AppendBasePath(WBinfo.path) & "\" & WBinfo.WorkbookName)

        If fullname = "" Then
           ufConvertXLS.AddText GetMsg("M187") 'File not found
           GoTo nameerr
        End If

        FileExt = GetFileExtension(fullname)
        If FileExt = "xlsb" Then
            ufConvertXLS.AddText GetMsg("M188") 'File is allready xlsb
            GoTo nameerr
        End If

        If MultipleFiles Then    ' from GetFullWorkbookName
           ufConvertXLS.AddText GetMsg("M189") 'Multiple files, not processed
           GoTo nameerr
        End If


        backupname = AppendBasePath(WBinfo.path) & _
                     "\Backup_" & WBinfo.WorkbookName & "." & FileExt

        NewName = AppendBasePath(WBinfo.path) & _
                     "\" & WBinfo.WorkbookName & ".xlsb"

        sBackupName = DropBasePath(backupname)
        sFullName = DropBasePath(fullname)
        sNewName = DropBasePath(NewName)

        If fsFileExists(backupname) Then
           ufConvertXLS.AddText GetMsg("M190")  'Backupfile exist
           GoTo nameerr
        End If
        If fsFileExists(NewName) Then
           ufConvertXLS.AddText GetMsg("M191")  '.xlsb file exist
            GoTo nameerr
        End If
        On Error GoTo nameerr1
        ReadOnly = fsFileIsReadOnly(fullname)
        Name fullname As backupname
        ufConvertXLS.AddText GetMsg1("M192", sBackupName)                          'File renamed to
        On Error GoTo OpenError
        Set converted = WorkBooks.Open(filename:=backupname, ReadOnly:=ReadOnly, UpdateLinks:=False)
        If Not EnsureWorkbookPasswordForConversion(converted) Then GoTo RestoreOriginal
        On Error GoTo SaveError
        converted.SaveAs filename:=NewName, FileFormat:=50, ReadOnlyRecommended:=False, CreateBackup:=False
        ufConvertXLS.AddText GetMsg1("M193", sNewName)
        converted.Close SaveChanges:=False
        Set converted = Nothing
        GoTo nameerr

SaveError:
        ufConvertXLS.AddText GetMsg("M194")
        Resume RestoreOriginal
OpenError:
        ufConvertXLS.AddText GetMsg("M195")
        Resume RestoreOriginal
RestoreOriginal:
        On Error GoTo nameerr1
        If Not converted Is Nothing Then converted.Close SaveChanges:=False
        Set converted = Nothing
        Name backupname As fullname
        ufConvertXLS.AddText GetMsg("M196")
        GoTo nameerr
nameerr1:
        ufConvertXLS.AddText GetMsg("M197")
        Resume nameerr
nameerr:
      If FileConversionInProgress = False Then
       ufConvertXLS.AddText GetMsg("M198")   'Conversion cancelled"
          Exit For
       End If
    Next WBinfo

    ufConvertXLS.AddText GetMsg("M199")  'Conversion Done
    ufConvertXLS.CommandButton1.Visible = False
    ufConvertXLS.CommandButton2.Visible = True
    ufConvertXLS.Textcancel.Caption = ""
    Application.Visible = True
    FileConversionInProgress = False
 End Sub

Private Function EnsureWorkbookPasswordForConversion(wb As Workbook) As Boolean
    Dim chosen As String
    If Usersettings.PasswordOnWB And Not wb.HasPassword Then
        If Not ChooseWorkbookPassword(GetMsg("FilePassConvert"), chosen) Then Exit Function
        wb.Password = chosen
    End If
    EnsureWorkbookPasswordForConversion = True
End Function
