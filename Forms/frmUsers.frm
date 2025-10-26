VERSION 5.00
Object = "{FAEEE763-117E-101B-8933-08002B2F4F5A}#1.1#0"; "DBLIST32.OCX"
Begin VB.Form frmUsers 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Users"
   ClientHeight    =   3465
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4815
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   3465
   ScaleWidth      =   4815
   Begin VB.TextBox txtStatus 
      Height          =   285
      Left            =   4080
      TabIndex        =   18
      Top             =   1080
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.Data datUserReports 
      Caption         =   "Data1"
      Connect         =   "Access"
      DatabaseName    =   ""
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   4800
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "UserReports"
      Top             =   3120
      Visible         =   0   'False
      Width           =   1140
   End
   Begin VB.TextBox txtUserNumber 
      DataField       =   "UserNumber"
      DataSource      =   "datUsers"
      Height          =   315
      Left            =   4800
      TabIndex        =   16
      Top             =   765
      Visible         =   0   'False
      Width           =   840
   End
   Begin VB.CommandButton cmdReportAdd 
      Caption         =   "Add"
      Height          =   390
      Left            =   5025
      TabIndex        =   13
      Top             =   2295
      Visible         =   0   'False
      Width           =   765
   End
   Begin VB.CommandButton cmdReportRemove 
      Caption         =   "Remove"
      Height          =   390
      Left            =   5025
      TabIndex        =   12
      Top             =   2745
      Visible         =   0   'False
      Width           =   765
   End
   Begin VB.CheckBox chkReports 
      Caption         =   "Reports"
      DataField       =   "Reports"
      DataSource      =   "datUsers"
      Height          =   240
      Left            =   465
      TabIndex        =   11
      Top             =   1500
      Visible         =   0   'False
      Width           =   1140
   End
   Begin VB.CheckBox chkDocViewer 
      Caption         =   "Document Viewer"
      DataField       =   "DocViewer"
      DataSource      =   "datUsers"
      Height          =   240
      Left            =   2595
      TabIndex        =   7
      ToolTipText     =   "View PDF's and print ECO's and Rev lists"
      Top             =   1440
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.CheckBox chkDocRetriever 
      Caption         =   "Document Explorer"
      DataField       =   "DocRetriever"
      DataSource      =   "datUsers"
      Height          =   240
      Left            =   2595
      TabIndex        =   6
      ToolTipText     =   "Retreive documents from master archive"
      Top             =   1215
      Width           =   1725
   End
   Begin VB.CheckBox chkDocCreator 
      Caption         =   "Document Creator"
      DataField       =   "DocCreator"
      DataSource      =   "datUsers"
      Height          =   240
      Left            =   2595
      TabIndex        =   5
      ToolTipText     =   "Stores document and PDF files"
      Top             =   990
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.CheckBox chkECOCreator 
      Caption         =   "ECO Creator"
      DataField       =   "ECOCreator"
      DataSource      =   "datUsers"
      Height          =   240
      Left            =   2595
      TabIndex        =   4
      ToolTipText     =   "Creates ECO's and checks in own"
      Top             =   765
      Width           =   1215
   End
   Begin VB.CheckBox chkECOMaster 
      Caption         =   "ECO Master"
      DataField       =   "ECOMaster"
      DataSource      =   "datUsers"
      Height          =   240
      Left            =   2595
      TabIndex        =   3
      ToolTipText     =   "Creates ECO's and checks in any"
      Top             =   540
      Width           =   1215
   End
   Begin VB.Data datAsProcess 
      Caption         =   "Data2"
      Connect         =   "Access"
      DatabaseName    =   ""
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   4800
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "AsProcess"
      Top             =   1560
      Visible         =   0   'False
      Width           =   1140
   End
   Begin VB.CheckBox chkAdmin 
      Caption         =   "Administrator"
      DataField       =   "Admin"
      DataSource      =   "datUsers"
      Height          =   240
      Left            =   465
      TabIndex        =   1
      ToolTipText     =   "Setup Users"
      Top             =   1050
      Width           =   1290
   End
   Begin VB.CheckBox chkActive 
      Caption         =   "User Active"
      DataField       =   "Active"
      DataSource      =   "datUsers"
      Height          =   240
      Left            =   465
      TabIndex        =   2
      ToolTipText     =   "Locks old users out"
      Top             =   1275
      Width           =   1215
   End
   Begin VB.TextBox txtName 
      DataField       =   "UserName"
      DataSource      =   "datUsers"
      Height          =   315
      Left            =   225
      TabIndex        =   0
      Top             =   300
      Width           =   1815
   End
   Begin VB.Data datUsers 
      Connect         =   "Access"
      DatabaseName    =   ""
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   840
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "Users"
      Top             =   2220
      Width           =   3240
   End
   Begin VB.Frame Frame1 
      Caption         =   "User Functions:"
      Height          =   1500
      Left            =   2445
      TabIndex        =   8
      Top             =   315
      Width           =   1950
   End
   Begin VB.Frame Frame3 
      Caption         =   "Settings"
      Height          =   990
      Left            =   315
      TabIndex        =   9
      Top             =   825
      Width           =   1515
   End
   Begin VB.Frame Frame4 
      Caption         =   "Name"
      Height          =   615
      Left            =   75
      TabIndex        =   10
      Top             =   75
      Width           =   2115
   End
   Begin DocControl.ctrDataNavigator ctrDataNav 
      Height          =   315
      Left            =   600
      TabIndex        =   17
      Top             =   2745
      Width           =   3690
      _ExtentX        =   6509
      _ExtentY        =   556
   End
   Begin MSDBCtls.DBList dblstReports 
      Bindings        =   "frmUsers.frx":0000
      Height          =   840
      Left            =   240
      TabIndex        =   14
      Top             =   2280
      Visible         =   0   'False
      Width           =   4440
      _ExtentX        =   7832
      _ExtentY        =   1482
      _Version        =   393216
      ListField       =   "Report"
      BoundColumn     =   ""
   End
   Begin VB.Frame Frame5 
      Caption         =   "Reports"
      Height          =   1290
      Left            =   75
      TabIndex        =   15
      Top             =   1995
      Visible         =   0   'False
      Width           =   5940
   End
End
Attribute VB_Name = "frmUsers"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit
Public OK As Boolean

Private Sub cmdReportAdd_Click()
    Dim sTemp As String
    Dim sReport As String
    Dim frmF As frmReports
    
    'Get Report Name
    Set frmF = New frmReports
    frmF.Caption = "Add Report"
    frmF.cmdPrint.Caption = "OK"
    frmF.cmdClose.Caption = "Cancel"
    frmF.Mode = 1
    'Do While frmF.Visible 'Wait for form to be "Closed"
    '    DoEvents
    'Loop
    frmF.Show vbModal  'Did not work because it's MDI Child
    sReport = IIf(frmF.OK, frmF.txtFilename, "")
    Unload frmF
    If sReport = "" Then Exit Sub
    'Add to table
    On Error GoTo ErrHandler
    datUserReports.Recordset.AddNew
    datUserReports.Recordset!UserNumber = txtUserNumber
    datUserReports.Recordset!Report = Left(sReport, datUserReports.Recordset.Fields("Report").Size)
    datUserReports.Recordset.Update
    ctrDataNav.DataReposition
    'Mark record as edited to get around data nav save error
    sTemp = txtStatus
    txtStatus = " "
    txtStatus = sTemp
    Exit Sub
    
ErrHandler:
    MsgBox Err.Number & " " & Err.Description
    datUserReports.Recordset.CancelUpdate
End Sub

Private Sub cmdReportRemove_Click()
    datUserReports.Recordset.FindFirst "UserNumber = " & txtUserNumber & " And Report = '" & dblstReports.Text & "'"
    If Not datUserReports.Recordset.NoMatch Then
        datUserReports.Recordset.Delete
        ctrDataNav.DataReposition
    End If
End Sub

Private Sub Form_Load()
    'Setup DataNav control
    With ctrDataNav
        Set .LinkControl = txtUserNumber
        .SearchField = "UserName"
        Set .DataControl = datUsers
        Set .DataControl.Recordset = dbMfg.OpenRecordset( _
            "Select * From Users Order by UserName")
        .AddBoundControls .BoundControls, txtName, chkActive, chkAdmin, chkECOMaster, chkECOCreator, chkDocCreator, chkDocRetriever, chkDocViewer
        .DataChildren.Add datUserReports, datUserReports.RecordSource, "UserNumber", "", "", dbOpenDynaset
        .Setup
    End With
    'Setup recordsets for drop down lists
    'Set datAsProcess.Recordset = dbMfg.OpenRecordset _
        ("Select ProcessNumber, ProcessName From AsProcess" _
        & " Where StatusNumber = 20 and (FormNumber > 0 Or ProcessNumber < 0) Order By ProcessNumber")
    OK = True
End Sub

Public Function DataNavDelete()
    DataNavDelete = False
    MsgBox "Sorry, deleting users is not allowed." & _
        vbCrLf & "Please uncheck their active box instead."
End Function

Public Sub DataNavAddNew()
    txtStatus = 20
End Sub

Private Sub datUsers_Error(DataErr As Integer, Response As Integer)
    ctrDataNav.DataError DataErr, Response
End Sub

Private Sub datUsers_Reposition()
    ctrDataNav.DataReposition
End Sub

Private Sub datUsers_Validate(Action As Integer, Save As Integer)
    'Make sure action is acceptable to DataNav control
    ctrDataNav.CheckDataAction Action, Save
End Sub

