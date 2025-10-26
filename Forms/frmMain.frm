VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.MDIForm frmMain 
   BackColor       =   &H8000000C&
   Caption         =   "DocControl"
   ClientHeight    =   3195
   ClientLeft      =   165
   ClientTop       =   735
   ClientWidth     =   4680
   LinkTopic       =   "MDIForm1"
   StartUpPosition =   3  'Windows Default
   Begin MSComctlLib.StatusBar sbStatusBar 
      Align           =   2  'Align Bottom
      Height          =   285
      Left            =   0
      TabIndex        =   1
      Top             =   2910
      Width           =   4680
      _ExtentX        =   8255
      _ExtentY        =   503
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   5
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            AutoSize        =   1
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Text            =   "User"
            TextSave        =   "User"
         EndProperty
         BeginProperty Panel3 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   2910
            MinWidth        =   2910
            Text            =   "File Access"
            TextSave        =   "File Access"
         EndProperty
         BeginProperty Panel4 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   6
            Object.Width           =   1587
            MinWidth        =   1587
            TextSave        =   "4/4/2002"
         EndProperty
         BeginProperty Panel5 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   5
            Object.Width           =   1587
            MinWidth        =   1587
            TextSave        =   "9:58 AM"
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.ImageList imlToolbarIcons 
      Left            =   2625
      Top             =   1410
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   14
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":0000
            Key             =   "Print"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":0544
            Key             =   "Preview"
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":0A88
            Key             =   "Cut"
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":0FCC
            Key             =   "Copy"
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":10DE
            Key             =   "Paste"
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":11F0
            Key             =   "ECO"
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":134C
            Key             =   "DocFind"
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":1666
            Key             =   "RevList"
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":1980
            Key             =   "BOM"
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":1ADC
            Key             =   "Rework"
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":1F30
            Key             =   "Explore"
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":238C
            Key             =   "ExploreMark"
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":24F4
            Key             =   "SelectedECO"
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":2650
            Key             =   "PDF"
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.Toolbar tbToolBar 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   4680
      _ExtentX        =   8255
      _ExtentY        =   635
      ButtonWidth     =   609
      ButtonHeight    =   582
      AllowCustomize  =   0   'False
      Appearance      =   1
      Style           =   1
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   17
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "Print"
            Object.ToolTipText     =   "Print"
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "Preview"
            Object.ToolTipText     =   "Print Preview / Export"
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "Cut"
            Object.ToolTipText     =   "Cut"
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "Copy"
            Object.ToolTipText     =   "Copy"
         EndProperty
         BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "Paste"
            Object.ToolTipText     =   "Paste"
         EndProperty
         BeginProperty Button7 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button8 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "ECO"
            Object.ToolTipText     =   "ECO Form"
         EndProperty
         BeginProperty Button9 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "DocFind"
            Object.ToolTipText     =   "Document Finder"
         EndProperty
         BeginProperty Button10 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "RevList"
            Object.ToolTipText     =   "Revision List"
         EndProperty
         BeginProperty Button11 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Object.Visible         =   0   'False
            Key             =   "Bar3"
            Style           =   3
         EndProperty
         BeginProperty Button12 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Object.Visible         =   0   'False
            Key             =   "BOM"
            Object.ToolTipText     =   "View BOM"
         EndProperty
         BeginProperty Button13 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Object.Visible         =   0   'False
            Key             =   "Rework"
            Object.ToolTipText     =   "View Rework Info"
         EndProperty
         BeginProperty Button14 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Object.Visible         =   0   'False
            Key             =   "Explore"
            Object.ToolTipText     =   "Explore Archive Folder"
         EndProperty
         BeginProperty Button15 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Object.Visible         =   0   'False
            Key             =   "ExploreMark"
            Object.ToolTipText     =   "Explore Marked-Up Documents"
         EndProperty
         BeginProperty Button16 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Object.Visible         =   0   'False
            Key             =   "SelectedECO"
            Object.ToolTipText     =   "View Selected ECO"
         EndProperty
         BeginProperty Button17 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Object.Visible         =   0   'False
            Key             =   "PDF"
            Object.ToolTipText     =   "View PDF File"
         EndProperty
      EndProperty
   End
   Begin VB.Menu mnuFile 
      Caption         =   "&File"
      Begin VB.Menu mnuFilePageSetup 
         Caption         =   "Printer Set&up..."
      End
      Begin VB.Menu mnuFilePrintPreview 
         Caption         =   "Print Pre&view / Export"
      End
      Begin VB.Menu mnuFilePrint 
         Caption         =   "&Print..."
         Shortcut        =   ^P
      End
      Begin VB.Menu mnuFileBar1 
         Caption         =   "-"
      End
      Begin VB.Menu mnuFileExit 
         Caption         =   "E&xit"
      End
   End
   Begin VB.Menu mnuEdit 
      Caption         =   "&Edit"
      Begin VB.Menu mnuEditCut 
         Caption         =   "Cu&t"
         Shortcut        =   ^X
      End
      Begin VB.Menu mnuEditCopy 
         Caption         =   "&Copy"
         Shortcut        =   ^C
      End
      Begin VB.Menu mnuEditPaste 
         Caption         =   "&Paste"
         Shortcut        =   ^V
      End
   End
   Begin VB.Menu mnuView 
      Caption         =   "&View"
      Begin VB.Menu mnuViewToolbar 
         Caption         =   "&Toolbar"
         Checked         =   -1  'True
      End
      Begin VB.Menu mnuViewStatusBar 
         Caption         =   "Status &Bar"
         Checked         =   -1  'True
      End
      Begin VB.Menu mnuViewBar1 
         Caption         =   "-"
      End
      Begin VB.Menu mnuViewDocument 
         Caption         =   "&Document Finder"
      End
      Begin VB.Menu mnuViewECO 
         Caption         =   "&ECO Form"
      End
      Begin VB.Menu mnuViewIncompleteECOs 
         Caption         =   "&Incomplete ECO List"
      End
      Begin VB.Menu mnuViewRevision 
         Caption         =   "&Revision List"
      End
   End
   Begin VB.Menu mnuAdmin 
      Caption         =   "A&dmin"
      Visible         =   0   'False
      Begin VB.Menu mnuAdminMain 
         Caption         =   "&Document Types"
         Index           =   0
      End
      Begin VB.Menu mnuAdminMain 
         Caption         =   "&Users"
         Index           =   1
      End
   End
   Begin VB.Menu mnuWindow 
      Caption         =   "&Window"
      WindowList      =   -1  'True
      Begin VB.Menu mnuWindowCascade 
         Caption         =   "&Cascade"
      End
      Begin VB.Menu mnuWindowTileHorizontal 
         Caption         =   "Tile &Horizontal"
      End
      Begin VB.Menu mnuWindowTileVertical 
         Caption         =   "Tile &Vertical"
      End
   End
   Begin VB.Menu mnuHelp 
      Caption         =   "&Help"
      Begin VB.Menu mnuHelpAbout 
         Caption         =   "&About DocControl..."
      End
   End
   Begin VB.Menu popDocument 
      Caption         =   "&Document"
      Visible         =   0   'False
      Begin VB.Menu mnuDocument 
         Caption         =   "View &ECO"
         Index           =   0
      End
      Begin VB.Menu mnuDocument 
         Caption         =   "View Document Revision &Usage"
         Index           =   1
      End
      Begin VB.Menu mnuDocument 
         Caption         =   "-"
         Index           =   2
      End
      Begin VB.Menu mnuDocument 
         Caption         =   "View Current &BOM"
         Index           =   3
      End
      Begin VB.Menu mnuDocument 
         Caption         =   "&Compare to Another BOM"
         Index           =   4
      End
      Begin VB.Menu mnuDocument 
         Caption         =   "&View BOM Change History"
         Index           =   5
      End
      Begin VB.Menu mnuDocument 
         Caption         =   "View &Rework"
         Index           =   6
      End
      Begin VB.Menu mnuDocument 
         Caption         =   "-"
         Index           =   7
      End
      Begin VB.Menu mnuDocument 
         Caption         =   "View Description Change &History"
         Index           =   8
      End
      Begin VB.Menu mnuDocument 
         Caption         =   "View &QPL Information"
         Index           =   9
      End
      Begin VB.Menu mnuDocument 
         Caption         =   "-"
         Index           =   10
      End
      Begin VB.Menu mnuDocument 
         Caption         =   "Expl&ore Document Folder"
         Index           =   11
      End
      Begin VB.Menu mnuDocument 
         Caption         =   "View &PDF"
         Index           =   12
      End
      Begin VB.Menu mnuDocument 
         Caption         =   "-"
         Index           =   13
      End
      Begin VB.Menu mnuDocument 
         Caption         =   "&Where Used"
         Index           =   14
      End
      Begin VB.Menu mnuDocument 
         Caption         =   "Show &Tree"
         Index           =   15
      End
      Begin VB.Menu mnuDocument 
         Caption         =   "-"
         Index           =   16
      End
      Begin VB.Menu mnuDocument 
         Caption         =   "&Add Link"
         Index           =   17
      End
      Begin VB.Menu mnuDocument 
         Caption         =   "Remo&ve Link"
         Index           =   18
      End
      Begin VB.Menu mnuDocument 
         Caption         =   "Link Current &Document to Another Part"
         Index           =   19
      End
      Begin VB.Menu mnuDocument 
         Caption         =   "Remo&ve Document Link"
         Index           =   20
      End
      Begin VB.Menu mnuDocument 
         Caption         =   "PlaceHolder"
         Index           =   99
      End
   End
End
Attribute VB_Name = "frmMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Declare Function OSWinHelp% Lib "user32" Alias "WinHelpA" (ByVal hwnd&, ByVal HelpFile$, ByVal wCommand%, dwData As Any)

Private Sub MDIForm_Load()
    Dim tbButton As Button
    
    'Show user name on status bar
    sbStatusBar.Panels(2) = usrUser.Name
    
    'Get screen position from registry
    Me.Left = GetSetting(App.Title, "Settings", "MainLeft", 1000)
    Me.Top = GetSetting(App.Title, "Settings", "MainTop", 1000)
    Me.Width = GetSetting(App.Title, "Settings", "MainWidth", 6500)
    Me.Height = GetSetting(App.Title, "Settings", "MainHeight", 6500)
    
    'Setup user functions
    UserECOMaster = rstUsers!ECOMaster
    UserECOCreator = rstUsers!ECOCreator
    UserDocExplorer = rstUsers!DocRetriever
    
    'Add icons to buttons on the toolbar
    Set tbToolBar.ImageList = imlToolbarIcons
    For Each tbButton In tbToolBar.Buttons
        If tbButton.Key <> "" And Left(tbButton.Key, 3) <> "Bar" Then
            tbButton.Image = tbButton.Key
        End If
    Next
End Sub

Private Sub MDIForm_Unload(Cancel As Integer)
    Dim frmTemp As Form
    
    'Save current window position to the registry
    If Me.WindowState <> vbMinimized Then
        SaveSetting App.Title, "Settings", "MainLeft", Me.Left
        SaveSetting App.Title, "Settings", "MainTop", Me.Top
        SaveSetting App.Title, "Settings", "MainWidth", Me.Width
        SaveSetting App.Title, "Settings", "MainHeight", Me.Height
    End If
    
    'Make sure all forms are unloaded
    For Each frmTemp In Forms
        Unload frmTemp
    Next
End Sub

Private Sub mnuAdminMain_Click(Index As Integer)
    Dim frmTemp As Form
    Dim strCaption As String
    
    Select Case Index
    Case 0  'Document Types
        Set frmTemp = OpenManageForm("Manage Document Types")
        With frmTemp
            .mstrQueryName = "AllDocTypes"
            .mstrMainField = "DocType"
            .mobjColumnAttributes.Add "DocType", 2000, False
            .mobjColumnAttributes.Add "ShortType", 800, False
        End With
    Case 1  'Users
        Set frmTemp = OpenManageForm("Manage Users")
        With frmTemp
            .mstrQueryName = "AllUsers"
            .mstrMainField = "UserName"
            .mobjColumnAttributes.Add "UserName", 2000, False
        End With
    End Select
    
    'Make sure form is visible
    If frmTemp.Visible Then
        Exit Sub
    Else
        'Make sure form loads OK
        Load frmTemp    'Force form to load
        If frmTemp.OK Then
            frmTemp.Show
        Else
            Unload frmTemp
        End If
    End If
End Sub

Private Function OpenManageForm(strCaption As String) As Form
    Dim frmTemp As Form
    'Attempt to find form
    For Each frmTemp In Forms
        If frmTemp.Caption = strCaption Then
            'Form found - set focus and exit
            frmTemp.SetFocus
            Set OpenManageForm = frmTemp
            Exit Function
        End If
    Next
    'If form wasn't found...
    Set OpenManageForm = New frmManage
    OpenManageForm.mstrFormCaption = strCaption
End Function

Private Sub mnuDocument_Click(Index As Integer)
    ActiveForm.mnuDocument_Click Index
End Sub

Private Sub mnuHelpAbout_Click()
    frmAbout.Show vbModal, Me
End Sub

Public Sub mnuViewDocument_Click()
    OpenAnyForm "Documents"
End Sub

Public Function OpenAnyForm(strFormName As String, Optional strNumber As String) As Form
    Dim frmTemp As Form
    Dim blnNoValidate As Boolean
    
    ShowHourglass True
    'See which form to load
    Select Case strFormName
    Case "BOM"
        Set frmTemp = New frmBOM
    Case "Documents"
        Set frmTemp = New frmDocuments
        blnNoValidate = True
    Case "ECO"
        Set frmTemp = New frmECO
    Case "RevControl"
        Set frmTemp = New frmRevControl
        blnNoValidate = True
    Case "Rework"
        Set frmTemp = New frmRework
    End Select
    'If a number was selected set it on the form to open
    ' the form with that number
    If strNumber <> "" Then
        On Error Resume Next
        frmTemp.PartNumber = strNumber
        frmTemp.ECONum = Val(strNumber)
        On Error GoTo 0
    End If
    'Show or validate form
    If blnNoValidate Then
        frmTemp.Show
    Else
        Load frmTemp   'Force form to load
        If frmTemp.OK Then
            frmTemp.Show
        Else
            Unload frmTemp
        End If
    End If
    ShowHourglass False
End Function

Private Sub mnuViewECO_Click()
    OpenAnyForm "ECO"
End Sub

Private Sub mnuViewIncompleteECOs_Click()
    Dim frmTemp As frmManage
    Set frmTemp = OpenManageForm("Incomplete ECO List")
    With frmTemp
        .mstrQueryName = "IncompleteECOs"
        .mblnNoUpdate = True
        .mintRowHeight = 1000
        .mobjColumnAttributes.Add "Description", 3000, True
        .mobjColumnAttributes.Add "Assemblies", 2000, True
    End With
    
    'Make sure form is visible
    If frmTemp.Visible Then
        Exit Sub
    Else
        'Make sure form loads OK
        Load frmTemp    'Force form to load
        If frmTemp.OK Then
            frmTemp.Show
        Else
            Unload frmTemp
        End If
    End If
End Sub

Private Sub mnuViewRevision_Click()
    OpenAnyForm "RevControl"
End Sub

Private Sub mnuViewStatusBar_Click()
    If mnuViewStatusBar.Checked Then
        sbStatusBar.Visible = False
        mnuViewStatusBar.Checked = False
    Else
        sbStatusBar.Visible = True
        mnuViewStatusBar.Checked = True
    End If
End Sub

Private Sub mnuViewToolbar_Click()
    If mnuViewToolbar.Checked Then
        tbToolBar.Visible = False
        mnuViewToolbar.Checked = False
    Else
        tbToolBar.Visible = True
        mnuViewToolbar.Checked = True
    End If
End Sub

Private Sub tbToolBar_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.Key
        Case "Print"
            PrintFormReport False
        Case "Preview"
            PrintFormReport True
        Case "Cut"
            mnuEditCut_Click
        Case "Copy"
            mnuEditCopy_Click
        Case "Paste"
            mnuEditPaste_Click
        Case "ECO"
            mnuViewECO_Click
        Case "DocFind"
            mnuViewDocument_Click
        Case "RevList"
            mnuViewRevision_Click
        Case Else
            'Call code on documents form
            If Not ActiveForm Is Nothing Then
                If TypeOf ActiveForm Is frmDocuments Then
                    ActiveForm.SelectOption Button.Key
                End If
            End If
    End Select
End Sub

Private Sub mnuWindowCascade_Click()
    Me.Arrange vbCascade
End Sub

Private Sub mnuWindowTileHorizontal_Click()
    Me.Arrange vbTileHorizontal
End Sub

Private Sub mnuWindowTileVertical_Click()
    Me.Arrange vbTileVertical
End Sub

Private Sub mnuEditPaste_Click()
    CopyCutPaste 3
End Sub

Private Sub mnuEditCopy_Click()
    CopyCutPaste 1
End Sub

Private Sub mnuEditCut_Click()
    CopyCutPaste 2
End Sub

Private Sub CopyCutPaste(intType As Integer)
    Dim objTemp As Object
    Dim strNoEdit As String
    
    strNoEdit = "Sorry, cannot be edit the selected text"
    On Error GoTo HandleErr
    Set objTemp = ActiveForm.ActiveControl
    'Don't allow cut or paste when controls are locked
    If intType = 2 Or intType = 3 Then
        If TypeOf objTemp Is TDBGrid Then
            'Check to see if grid allows edit
            If Not objTemp.AllowUpdate Then
                MsgBox strNoEdit, vbExclamation
                Exit Sub
            End If
        ElseIf Not objTemp.Enabled Or objTemp.Locked Then
            'Control is locked or disabled
            MsgBox strNoEdit, vbExclamation
            Exit Sub
        End If
    End If
    Select Case intType
    Case 1  'Copy
        If objTemp.SelText <> "" Then
            Clipboard.SetText objTemp.SelText
        End If
    Case 2  'Cut
        If objTemp.SelText <> "" Then
            Clipboard.SetText objTemp.SelText
            objTemp.SelText = vbNullString
        End If
    Case 3  'Paste
        objTemp.SelText = Clipboard.GetText
    End Select
    Exit Sub
HandleErr:
    MsgBox "Error performing Copy/Cut/Paste.  Try right clicking the object instead.", vbExclamation, "Copy/Cut/Paste Error"
End Sub

Private Sub mnuFilePageSetup_Click()
    'Show printers form without print or preview buttons
    frmPrinters.SetPrintMode False
    frmPrinters.Visible = True
End Sub

Private Sub mnuFilePrintPreview_Click()
    'Call print code in preview mode
    PrintFormReport True
End Sub

Private Sub mnuFilePrint_Click()
    'Remember the form that was last active
    Set frmPrinters.frmActive = ActiveForm
    'Show printers form with print and preview buttons
    frmPrinters.SetPrintMode True
    frmPrinters.Visible = True
End Sub

Public Sub PrintFormReport(blnPreview As Boolean)
    On Error Resume Next
    Err.Clear
    'Attempt to call forms PrintItem method
    ActiveForm.PrintItem blnPreview
    'See if got error
    If Err.Number = 438 Then
        MsgBox "Printing not yet available for the current form.", vbExclamation
    ElseIf Err.Number <> 0 Then
        MsgBox "Error #" & Err.Number & " " & Err.Description
        ShowHourglass False
    End If
    On Error GoTo 0
End Sub

Private Sub mnuFileExit_Click()
    'unload the form
    Unload Me
End Sub
