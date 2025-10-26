Attribute VB_Name = "Module1"
Option Explicit

'Declare ShellExecute function to open PDF files and Explorer folders
Public Declare Function ShellExecute Lib "shell32.dll" Alias _
"ShellExecuteA" (ByVal hwnd As Long, ByVal lpOperation As String, _
ByVal lpFile As String, ByVal lpParameters As String, ByVal _
lpDirectory As String, ByVal nShowCmd As Long) As Long _

'Declare Crystal report variables for printing reports
Dim cryApp As CRPEAuto.Application 'crystal reports application
Dim cryView As CRPEAuto.View        'holds preview window open

Public EditAll As Boolean   'Allows user to edit any ECO

Public UserECOMaster As Boolean 'Creates ECO's and checks in any
Public UserECOCreator As Boolean    'Creates ECO's and checks in own
Public UserDocExplorer As Boolean     'Can explore archive folders

Public Const cNotInMacola = "Not in Macola!!"   'Text to display when description can't be found

'Setup popup menu varables to track which menu option does what
Global Const gintDocECO As Integer = 0  'Open ECO form
Global Const gintDocRevUsage As Integer = 1 'Document Revision Usage
Global Const gintDocBar1 As Integer = 2     'separator bar
Global Const gintDocBOM As Integer = 3  'Open BOM form
Global Const gintDocBOMCompare As Integer = 4   'Compare BOM's
Global Const gintDocBOMHist As Integer = 5   'View BOM history
Global Const gintDocRework As Integer = 6   'Open rework form
Global Const gintDocBar2 As Integer = 7     'separator bar
Global Const gintDocDescHist As Integer = 8   'View desc history
Global Const gintDocQPL As Integer = 9      'View QPL Info
Global Const gintDocBar3 As Integer = 10     'separator bar
Global Const gintDocExplore As Integer = 11  'Open explorer folder
Global Const gintDocPDF As Integer = 12      'Open PDF file
Global Const gintDocBar4 As Integer = 13     'separator bar
Global Const gintDocUsed As Integer = 14     'Show where used tree
Global Const gintDocTree As Integer = 15     'Show tree
Global Const gintDocBar5 As Integer = 16     'separator bar
Global Const gintDocALink As Integer = 17   'Allow user to add a link
Global Const gintDocRLink As Integer = 18   'Allow user to remove a link
Global Const gintDocADocLink As Integer = 19    'Allow user to add doc link
Global Const gintDocRDocLink As Integer = 20    'Allow user to remove doc link

'Setup archive access variables
Public DocPath As String
Public DocAccess As Boolean
Public DocMarkPath As String
Public DocMarkAccess As Boolean
Global gstrPDFViewerSetup As String

'Setup database access and other main variables
Public wrkMain As Workspace 'Used to track the main workspace when using DataNav control
Public dbAccess As Database 'Use in future to track who can access what
Public dbEng As Database    'Main database for DocControl
Public dbMfg As Database    'Temporary - used because DataNav control references it
Public rstUsers As Recordset    'Users recordset
Public usrUser As User      'User object based on custom user class
Public ReportsPrinter As Printer    'Variable to access the printer that reports should go to
Public fMainForm As frmMain     'Variable to access main form

Sub Main()
    Dim dbTemp As Database
    Dim rstTemp As Recordset
    Dim sReportsPrinterName As String
    Dim vPrinter As Printer
    Dim strCommandLine As String
    Dim fLogin As New frmLogin
    Dim fTemp As frmDocuments
    
    'Temporarily remove next two lines before compling
    ' They are to allow access to the standard database during design time
    ' 5-15-02 Had to un-remark these lines because WPNApp cannot call DocControl without it"
    ChDir "Q:\Engineer\DocControl"
    ChDrive "Q"
    
    'Setup user object to track users settings
    Set usrUser = New User
    usrUser.MainDir = CurDir
    usrUser.DataDir = usrUser.MainDir
    
    'Setup path to archive directories
    Set dbTemp = OpenDatabase(usrUser.DataDir & "\DocLocation")
    Set rstTemp = dbTemp.OpenRecordset("DocLocation", dbOpenSnapshot)
    With rstTemp
    Do While Not .EOF
        Select Case !ID
        Case "DocPath"
            DocPath = !DocLocation
        Case "DocMarkPath"
            DocMarkPath = !DocLocation
        Case "PDFViewerSetup"
            gstrPDFViewerSetup = !DocLocation
        End Select
        .MoveNext
    Loop
    End With
    
    'Set DocAccess to true if can access the master file directory
    DocAccess = True
    On Error Resume Next
    If Dir(DocPath, vbDirectory) = "" Then
        DocAccess = False
    End If
    On Error GoTo 0
    
    'Set DocMarkAccess to true if can access the marked-up file directory
    DocMarkAccess = True
    On Error Resume Next
    If Dir(DocMarkPath, vbDirectory) = "" Then
        DocMarkAccess = False
    End If
    On Error GoTo 0
    
    'Open database
    Set wrkMain = DBEngine.Workspaces(0)
    Set dbEng = OpenDatabase(usrUser.DataDir & "\ENG")
    Set dbMfg = dbEng
    Set dbAccess = dbMfg    'Change in future when security is implememented
    
    'Check for valid user
    fLogin.GetUser
    fLogin.cmdOK_Click
    If Not fLogin.OK Then
        'Login Failed so exit app
        End
    End If
    Unload fLogin

    'Load the main form
    Set fMainForm = New frmMain
    Load fMainForm
    
    'Setup menus and status bar base on users settings
    If usrUser.Admin Then fMainForm.mnuAdmin.Visible = True 'User is admin - show admin menu
    If DocAccess Then   'User has access to the archive
        fMainForm.sbStatusBar.Panels(3).Text = "File Access Enabled"
    Else
        fMainForm.sbStatusBar.Panels(3).Text = "File Access Disabled"
        MsgBox "Warning, you do not currently have access to the main file archive" & vbCrLf _
            & DocPath & "." & vbCrLf _
            & "The options to explore that archive and to view PDF's have been disabled.", vbExclamation
    End If
    If Not DocMarkAccess And UserDocExplorer Then
        MsgBox "Warning, you do not currently have access to the Marked-Up file archive" & vbCrLf _
            & DocMarkPath & "." & vbCrLf _
            & "The option to explore that archive has been disabled.", vbExclamation
    End If
    
    'See if command line is requesting editall mode.
    ' If the /editall command line switch is included
    ' then edit, void, and complete buttons will always
    ' be enabled no matter what the status of the ECO is
    ' but the user must have admin rights
    strCommandLine = Command()
    If UCase(strCommandLine) = "/EDITALL" Then
        EditAll = usrUser.Admin
        'Open Document finder form
        fMainForm.mnuViewDocument_Click
        'Show the main form
        fMainForm.Show
    ElseIf Len(strCommandLine) <> 0 Then
        'Show specified part number.
        fMainForm.Show
        Set fTemp = New frmDocuments
        fTemp.PartNumber = Mid(strCommandLine, 2)
        fTemp.Show
    Else
        'Open Document finder form
        fMainForm.mnuViewDocument_Click
        'Show the main form
        fMainForm.Show
    End If
    
    'Get Printer Settings
    On Error Resume Next
    ' Get the last printer that was selected
    sReportsPrinterName = GetSetting(App.Title, "ReportsPrinter", "Name", Printer.DeviceName)
    On Error GoTo 0
    ' See if the printer still exists
    For Each vPrinter In Printers
        If vPrinter.DeviceName = sReportsPrinterName Then
            'Printer does exist - get reference to it
            Set ReportsPrinter = vPrinter
        End If
    Next
    ' If printer didn't exist then use default printer
    If ReportsPrinter Is Nothing Then
        'Hugh Summerhays Added 1-30-01 to prevent type mismatch when setting printer object = to itself.
        ' Was preventing Set Printer = ReportsPrinter from working in PrinterReport code
        ' Notice that you will get an error when doing Set Test = Printer then Set Printer = Test
        'Set ReportsPrinter = Printer
        For Each vPrinter In Printers
            If vPrinter.DeviceName = Printer.DeviceName Then
                'Default printer found - get reference
                Set ReportsPrinter = vPrinter
            End If
        Next
    End If
End Sub

Public Function GetDescription(ByVal PartNumber As String, Optional blnWithoutRev As Boolean) As String
    'Added this to help with WPNApp changes allowing frmRework inside of it
    GetPartDesc PartNumber, blnWithoutRev
End Function

Public Function GetPartDesc(ByVal PartNumber As String, Optional blnWithoutRev As Boolean) As String
    Dim qdfTemp As QueryDef
    Dim rstTemp As Recordset
    Dim strWithoutRev As String
    
    'Handle without revisions option for descriptions
    If blnWithoutRev Then
        strWithoutRev = " without Revision"
    End If
    'Lookup the description
    Set qdfTemp = dbEng.QueryDefs("Part Number Description" & strWithoutRev)
    qdfTemp("Part Number") = PartNumber
    Set rstTemp = qdfTemp.OpenRecordset(dbOpenSnapshot)
    If Not rstTemp.EOF Then
        'Found description in Macola
        GetPartDesc = Trim(IIf(IsNull(rstTemp!Description), "", rstTemp!Description))
    Else
        'See if part exists in doc
        Set qdfTemp = dbEng.QueryDefs("Document List by Part Number")
        qdfTemp("Part Number") = PartNumber
        Set rstTemp = qdfTemp.OpenRecordset(dbOpenForwardOnly)
        If Not rstTemp.EOF Then
            'Found part in doc - show generic "not in Macola" description
            GetPartDesc = cNotInMacola
        End If
    End If
End Function

Public Function ShowHourglass(bShow As Boolean)
    Static iBusyForms As Integer
    
    'Track number of times this form has been called to show hour glass
    ' then hide it once it is called enough times with bShow = false
    If bShow Then
        iBusyForms = iBusyForms + 1
        fMainForm.MousePointer = vbHourglass
    Else
        iBusyForms = iBusyForms - 1
        If iBusyForms = 0 Then
            fMainForm.MousePointer = vbDefault
        End If
    End If
End Function

Public Function PrintReport(strReportName As String, _
    strReportCaption As String, blnPreview As Boolean, _
    blnLandscape As Boolean, ParamArray vntParameters() As Variant) _
    As Boolean
    Dim cryParameter As CRPEAuto.ParameterFieldDefinition
    Dim cryReport As CRPEAuto.Report
    Dim cryPageSetup As CRPEAuto.PageSetup
    Dim x As Integer
    Dim intParamCount As Integer
    
    'Get report file name
    strReportName = usrUser.MainDir & "\" & strReportName
    If Dir(strReportName) = "" Then
        MsgBox "Report " & strReportName & " not found."
        Exit Function
    End If
    
    ShowHourglass True
    
    'Trap errors
    On Error GoTo ErrHandler
    'Initialize app variable if needed
    If cryApp Is Nothing Then
        Set cryApp = CreateObject("Crystal.CRPE.Application")
    End If
    'Open the report
    Set cryReport = cryApp.OpenReport(strReportName)
    'Set parameters if passed
    If Not IsMissing(vntParameters) Then
        intParamCount = UBound(vntParameters)
        For x = 0 To intParamCount
            If TypeName(vntParameters(x)) = "Recordset" Then
                'Parameter is the recordset itself - setup crystal reports to use it
                Dim reportDb As CRPEAuto.Database
                Dim reportTables As CRPEAuto.DatabaseTables
                Dim reportTable As CRPEAuto.DatabaseTable
                Set reportDb = cryReport.Database
                Set reportTables = reportDb.Tables
                Set reportTable = reportTables.Item(1)
                reportTable.SetPrivateData 3, (vntParameters(x))
                'cryReport.Database.Tables.Item(1).SetPrivateData 3, vntParameters(x)
            Else
                Set cryParameter = cryReport.ParameterFields(x + 1)
                If TypeName(vntParameters(x)) = "Long" Then
                    'Parameter is numeric
                    cryParameter.SetCurrentValue CLng(vntParameters(x))
                Else
                    'parameter is text
                    cryParameter.SetCurrentValue vntParameters(x)
                End If
            End If
        Next
    End If
    'Use the reportsprinter
    Set Printer = ReportsPrinter
    cryReport.SelectPrinter Printer.DriverName, Printer.DeviceName, Printer.Port
    'Make sure the orientation of the report is correct
    Set cryPageSetup = cryReport.PageSetup
    cryPageSetup.PaperOrientation = IIf(blnLandscape, crLandscape, crPortrait)
    'Show or print the report
    If blnPreview Then
        Set cryView = cryReport.Preview("Preview / Export " & strReportCaption)
    Else
        cryReport.PrintOut False
    End If
    'If we got here then the function was successful
    PrintReport = True
    ShowHourglass False
    Exit Function
    
ErrHandler:
    MsgBox "Error printing report: " & Err.Number & " - " & Err.Description
    ShowHourglass False
End Function

Public Function HasBOM(ByVal strPartNumber As String, Optional blnShowError As Boolean) As Boolean
    Dim rstTemp As Recordset
    Dim qdfTemp As QueryDef
    
    'See if item has a BOM
    Set qdfTemp = dbEng.QueryDefs("HasBOM")
    qdfTemp("Part Number") = strPartNumber
    Set rstTemp = qdfTemp.OpenRecordset(dbOpenSnapshot)
    HasBOM = Not rstTemp.EOF
    If Not HasBOM And blnShowError Then
        MsgBox "Sorry, " & strPartNumber & " does not have a BOM", vbExclamation
    End If
End Function

Public Function GetQPLDesc(ByVal PartNumber As String) As String
    Dim qdfTemp As QueryDef
    Dim rstTemp As Recordset
    
    'Lookup the description
    Set qdfTemp = dbEng.QueryDefs("QPL Description")
    qdfTemp("Part Number") = PartNumber
    Set rstTemp = qdfTemp.OpenRecordset(dbOpenSnapshot)
    If Not rstTemp.EOF Then
        'Found description in QPL
        GetQPLDesc = Trim(IIf(IsNull(rstTemp!Description), "", rstTemp!Description))
    End If
End Function

Public Function GetQPLIDPartNumber(ByVal QPLID As String) As String
    Dim qdfTemp As QueryDef
    Dim rstTemp As Recordset
    
    'Lookup the description
    Set qdfTemp = dbEng.QueryDefs("QPL ID Lookup")
    qdfTemp("QPL ID") = QPLID
    Set rstTemp = qdfTemp.OpenRecordset(dbOpenSnapshot)
    If Not rstTemp.EOF Then
        'Found description in QPL
        GetQPLIDPartNumber = rstTemp!Part
    End If
End Function

Public Function StripDocSType(ByVal strItem As String) As String
    Dim intLenOfItem As Integer
    Dim x As Integer
    'If item number includes doc short type at beginning, get rid of it.
    intLenOfItem = Len(strItem)
    For x = 1 To intLenOfItem
        If IsNumeric(Mid(strItem, x, 1)) Then
            Exit For
        End If
    Next
    StripDocSType = Mid(strItem, x)
End Function

Public Function GetDocSType(ByVal strItem As String) As String
    Dim intLenOfItem As Integer
    Dim x As Integer
    'If item number includes doc short type at beginning, return it.
    If IsNumeric(Left(strItem, 1)) Then
        Exit Function
    End If
    intLenOfItem = Len(strItem)
    For x = 1 To intLenOfItem
        If IsNumeric(Mid(strItem, x, 1)) Then
            Exit For
        End If
    Next
    GetDocSType = Left(strItem, x - 1)
End Function

Public Function ZeroOrAbove(lNumber As Long)
    'Return zero if number is negative, otherwise return number
    ZeroOrAbove = IIf(lNumber < 0, 0, lNumber)
End Function
