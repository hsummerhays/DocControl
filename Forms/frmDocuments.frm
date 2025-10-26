VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmDocuments 
   Caption         =   "Document Finder"
   ClientHeight    =   2805
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8685
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   2805
   ScaleWidth      =   8685
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   255
      Left            =   0
      TabIndex        =   9
      Top             =   2550
      Width           =   8685
      _ExtentX        =   15319
      _ExtentY        =   450
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   1
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            AutoSize        =   1
            Object.Width           =   14817
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.ListView lvwDocs 
      Height          =   1845
      Left            =   4545
      TabIndex        =   8
      Top             =   705
      Width           =   2310
      _ExtentX        =   4075
      _ExtentY        =   3254
      View            =   3
      LabelEdit       =   1
      LabelWrap       =   -1  'True
      HideSelection   =   0   'False
      _Version        =   393217
      ForeColor       =   -2147483640
      BackColor       =   -2147483643
      BorderStyle     =   1
      Appearance      =   1
      NumItems        =   0
   End
   Begin MSComctlLib.ImageList ilsNodeIcons 
      Left            =   2475
      Top             =   915
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   6
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmDocuments.frx":0000
            Key             =   "ClosedFolder"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmDocuments.frx":0458
            Key             =   "ClosedFolderLink"
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmDocuments.frx":0774
            Key             =   "OpenFolderLink"
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmDocuments.frx":0A90
            Key             =   "OpenFolder"
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmDocuments.frx":0EE8
            Key             =   "Part"
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmDocuments.frx":1208
            Key             =   "PartLink"
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.ListView lvwECOs 
      Height          =   1845
      Left            =   6870
      TabIndex        =   7
      Top             =   705
      Width           =   1755
      _ExtentX        =   3096
      _ExtentY        =   3254
      View            =   3
      LabelEdit       =   1
      LabelWrap       =   -1  'True
      HideSelection   =   0   'False
      _Version        =   393217
      ForeColor       =   -2147483640
      BackColor       =   -2147483643
      BorderStyle     =   1
      Appearance      =   1
      NumItems        =   0
   End
   Begin MSComctlLib.TreeView treTree 
      Height          =   1815
      Left            =   90
      TabIndex        =   6
      Top             =   720
      Width           =   4425
      _ExtentX        =   7805
      _ExtentY        =   3201
      _Version        =   393217
      HideSelection   =   0   'False
      Indentation     =   0
      LabelEdit       =   1
      LineStyle       =   1
      Style           =   7
      ImageList       =   "ilsNodeIcons"
      Appearance      =   1
   End
   Begin VB.CommandButton cmdExpand 
      Caption         =   "Expand Tree"
      Height          =   255
      Left            =   7080
      TabIndex        =   5
      Top             =   360
      Width           =   1455
   End
   Begin VB.CheckBox chkRevTree 
      Caption         =   "Where Used Tree"
      Height          =   270
      Left            =   7035
      TabIndex        =   4
      Top             =   75
      Width           =   1605
   End
   Begin VB.Frame Frame2 
      Caption         =   "Description"
      Height          =   615
      Left            =   2040
      TabIndex        =   2
      Top             =   0
      Width           =   4935
      Begin VB.Label Label1 
         Height          =   180
         Left            =   120
         TabIndex        =   3
         Top             =   240
         Width           =   4695
      End
   End
   Begin VB.TextBox txtPart 
      Height          =   285
      Left            =   240
      MaxLength       =   20
      TabIndex        =   0
      Top             =   240
      Width           =   1575
   End
   Begin VB.Frame Frame1 
      Caption         =   "Enter Part Number"
      Height          =   615
      Left            =   120
      TabIndex        =   1
      Top             =   0
      Width           =   1815
   End
End
Attribute VB_Name = "frmDocuments"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private RightClick As Boolean
Private RightClickTime As Single
Private Changed As Boolean
Public PartNumber As String
Public ReverseTree As Boolean
Private FormTitle As String

Private Sub chkRevTree_Click()
    'Rebuild the tree as where used or normal tree based on value of chkRevTree
    BuildTree
End Sub

Private Sub cmdExpand_Click()
    Dim nodCurrent As Node
    Dim blnMoreNodes As Boolean
    Dim nodParent As Node
    Dim intParentCount As Integer
    Dim intRootIndex As Integer
    Const intMaxLevels As Integer = 20
    
    'Go through all the nodes and expand them
    Do
        'Assume there are no more nodes after this loop
        blnMoreNodes = False
        For Each nodCurrent In treTree.Nodes
            'Expand current node if not already expanded
            If Not nodCurrent.Expanded Then
                'See how many parents the current node has before continuing.
                ' This will prevent recursive references from crashing the
                ' program.
                Set nodParent = nodCurrent
                intRootIndex = nodCurrent.Root.Index
                intParentCount = 0
                Do While nodParent.Index <> 1   'Loop until get to the root
                    Set nodParent = nodParent.Parent
                    intParentCount = intParentCount + 1
                Loop
                'Check for too many levels (possible recursive link)
                If intParentCount > intMaxLevels - 2 Then
                    MsgBox "Too many levels.  A recursive link may exist.", vbExclamation
                    Exit Sub
                End If
                'Expand current node
                nodCurrent.Expanded = True
                'There are more nodes now
                blnMoreNodes = True
                'Expanding items changes the number of nodes so must exit
                Exit For
            End If
        Next
    Loop While blnMoreNodes
End Sub

Private Sub Form_Load()
    'Keep track of the original caption
    FormTitle = Me.Caption
    'Display ECO list headers
    lvwECOs.ColumnHeaders.Add , , "ECO", (lvwECOs.Width / 3)
    lvwECOs.ColumnHeaders.Add , , "Rev", (lvwECOs.Width / 3) - 20
    lvwECOs.ColumnHeaders.Add , , "PDF", (lvwECOs.Width / 3) - 70
    'Display Document list header
    lvwDocs.ColumnHeaders.Add , , "Document Type", lvwDocs.Width - 85
    'If part number is provided then use it
    If PartNumber <> "" Then
        txtPart = PartNumber
    End If
    If ReverseTree Then
        'Setting this value will refresh the tree
        chkRevTree.Value = 1
    Else
        'Refresh tree
        BuildTree
    End If
End Sub

Private Sub Form_Deactivate()
    'Hide document finder buttons on toolbar
    ShowButtons False
End Sub

Private Sub Form_Activate()
    'Show document finder buttons on toolbar
    ShowButtons True
End Sub

Private Sub ShowButtons(blnShow As Boolean)
    'Show or hide the document finder toolbar buttons based on the value of blnShow
    With fMainForm.tbToolBar
        .Buttons("Bar3").Visible = blnShow
        .Buttons("BOM").Visible = blnShow
        .Buttons("Rework").Visible = blnShow
        .Buttons("Explore").Visible = blnShow And DocAccess And UserDocExplorer
        .Buttons("ExploreMark").Visible = blnShow And DocMarkAccess And UserDocExplorer
        .Buttons("SelectedECO").Visible = blnShow
        .Buttons("PDF").Visible = blnShow And DocAccess
    End With
End Sub

Private Sub Form_Resize()
    Dim lHeight As Long
    
    'Set the height of all view windows according to form height
    lHeight = ZeroOrAbove(Me.Height - 1395)
    lvwECOs.Height = lHeight
    lvwDocs.Height = lHeight
    treTree.Height = lHeight
    
    'Set the width of all view windows according to form width
    treTree.Width = ZeroOrAbove(Me.Width - lvwDocs.Width - lvwECOs.Width - 570)
    lvwDocs.Left = treTree.Left + treTree.Width + 105
    lvwECOs.Left = lvwDocs.Left + lvwDocs.Width + 105
End Sub

Private Sub Form_Unload(Cancel As Integer)
    'Make sure to hide toolbar buttons
    Form_Deactivate
End Sub

Private Sub lvwDocs_DblClick()
    'Don't execute this if there are no items in the list
    If Not CheckList(lvwDocs) Then Exit Sub
    
    'Show PDF's for all but BOM's
    'If Not Left(lvwDocs.SelectedItem.Text, 4) = "Bill" Then
        'Bring up latest PDF if there is one
        SelectOption "PDF"
    'Else
        'bring up BOM
    '    SelectOption "BOM"
    'End If
End Sub

Private Sub lvwDocs_ItemClick(ByVal Item As ListItem)
    Dim RClick As Boolean
    Dim qdfTemp As QueryDef
    Dim rstTemp As Recordset
    Dim itmTemp As ListItem
    Dim strComplete As String
    Dim blnIsChanging As Boolean
    Dim strFullPath As String
    Dim strPartNumber As String
    
    'Show the hourglass
    ShowHourglass True
    
    'Check for right click before .5 seconds passes
    RClick = RightClicked()
    
    '***Populate ECO's list***
    'Clear ECO's list
    lvwECOs.ListItems.Clear
    'Setup query
    Set qdfTemp = dbEng.QueryDefs("Revisions and ECOs")
    'Set parameters
    strPartNumber = GetLinkedDocPN(StripDocSType(treTree.SelectedItem.Tag))
    qdfTemp("Part Number") = strPartNumber
    qdfTemp("Doc Number") = Item.Tag
    'Get recordset
    Set rstTemp = qdfTemp.OpenRecordset(dbOpenSnapshot)
    If Not rstTemp.EOF Then
        'Get full path to archive folder
        strFullPath = DocPath & GetArchivePath(strPartNumber)
    End If
    'Look through results
    Do While Not rstTemp.EOF
        'Add asterisk if ECO not marked complete
        blnIsChanging = IsNull(rstTemp!CompleteDate)
        strComplete = IIf(blnIsChanging, "*", "")
        'Add item(s) to list
        Set itmTemp = lvwECOs.ListItems.Add(, , rstTemp!ECO & strComplete)
        If blnIsChanging Then
            itmTemp.ToolTipText = "Created " & rstTemp!Date & " by " & Trim(rstTemp!UserName) & " is changing " & StripDocSType(treTree.SelectedItem.Tag) & " " & lvwDocs.SelectedItem.Text
        Else
            itmTemp.ToolTipText = rstTemp!DescOfChange
        End If
        itmTemp.SubItems(1) = rstTemp!Rev & strComplete
        'Get expected path to PDF file
        itmTemp.Tag = strFullPath & rstTemp!PDF
        'See if PDF file exists
        If DocAccess Then
            itmTemp.SubItems(2) = IIf(AccessArchive(itmTemp.Tag), "Yes", "No")
        Else
            itmTemp.SubItems(2) = "N/A"
        End If
        'move to next record
        rstTemp.MoveNext
    Loop
    'Make the ECO list red if changes are in progress
    If blnIsChanging Then
        lvwECOs.ForeColor = vbRed
    Else
        lvwECOs.ForeColor = vbBlack
    End If
    'Make last item in list be selected
    If Not itmTemp Is Nothing Then
        itmTemp.Selected = True
    End If
    'If rightclick - show options
    If RClick Then
        'Show the popup menu with 1 indicating that lvwDocs called it
        BuildDocMenu 1
    End If
    
    'get rid of hourglass
    ShowHourglass False
End Sub

Function GetLinkedDocPN(ByVal strDefault As String) As String
    Dim intLen, x As Integer
    Dim strText, strChar As String
    'Return default if no documents
    If lvwDocs.ListItems.Count = 0 Then
        GetLinkedDocPN = strDefault
        Exit Function
    End If
    'Selected item should return valid reference since count <> 0
    strText = Trim(lvwDocs.SelectedItem.Text)
    'Return default if current document not linked
    If Right(Trim(strText), 1) <> ")" Then
        GetLinkedDocPN = strDefault
        Exit Function
    End If
    'Pull part number out of text
    intLen = Len(strText) - 1
    For x = intLen To 1 Step -1
        strChar = Mid(strText, x, 1)
        If strChar = "(" Then
            'Found left parenthese, stop adding characters
            Exit Function
        End If
        'Add next character
        GetLinkedDocPN = strChar & GetLinkedDocPN
    Next x
End Function

Private Sub lvwDocs_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)
    'Flag possible right click if right mouse button is down
    If Button = 2 And CheckList(lvwDocs) Then
            Me.SetFocus
            RightClicking
    End If
End Sub

Private Sub lvwECOs_DblClick()
    'Bring up ECO
    SelectOption "ECO"
End Sub

Private Sub lvwECOs_ItemClick(ByVal Item As ListItem)
    Dim RClick As Boolean
    
    'Check for right click before .5 seconds passes
    RClick = RightClicked()
    
    'If rightclick - show options
    If RClick Then
        'Show the popup menu with 2 indicating that lvwECOs called it
        BuildDocMenu 2
    End If
End Sub

Private Sub lvwECOs_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)
    'Flag possible right click if right mouse button is down
    If Button = 2 And CheckList(lvwECOs) Then
        Me.SetFocus
        RightClicking
    End If
End Sub

Private Sub treTree_DblClick()
    Dim sImageName As String
    sImageName = LCase(Left(treTree.SelectedItem.Image, 4))
    'Bring up BOM if BOM
    If sImageName = "clos" Then 'closed folder
        SelectOption "BOM"
        treTree.SelectedItem.Expanded = Not treTree.SelectedItem.Expanded
    ElseIf sImageName = "part" Then
        SelectOption "QPL"
        treTree.SelectedItem.Expanded = Not treTree.SelectedItem.Expanded
    End If
End Sub

Private Sub treTree_Expand(ByVal Node As Node)
    'Exit if this node has been expanded before
    'Put items underneath the items below this item but don't expand them
    AddSubNodes Node
End Sub

Private Sub treTree_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)
    'Flag possible right click if right mouse button is down
    If Button = 2 And treTree.Nodes.Count > 0 Then
        Me.SetFocus
        RightClicking
    End If
End Sub

Private Sub BuildDocMenu(ListIndex As Integer)
    Dim blnIsDoc, blnIsECO, blnIsTree
    Dim blnIsWhereUsed, blnLinkOK As Boolean
    Dim blnDocIsBOM, blnDocIsMain, blnPDFExists As Boolean
    Dim mnuCurrent, mnuLastVisible As Menu
    Dim blnLastWasBar As Boolean
    Dim blnIsLinkedDoc, blnDocLinkOK As Boolean
    
    'See if tree called this
    blnIsDoc = (ListIndex = 1)
    blnIsECO = (ListIndex = 2)
    blnIsTree = (ListIndex = 3)
    blnIsWhereUsed = (chkRevTree.Value = 1)
    blnLinkOK = blnIsTree And Not blnIsWhereUsed And UserECOMaster
    If blnIsDoc Then    'If document check for linked document
        blnIsLinkedDoc = (GetLinkedDocPN("") <> "")
    End If
    blnDocLinkOK = blnIsDoc And UserECOMaster
    
    If CheckList(lvwDocs) Then          'Docs list has items
        blnDocIsBOM = (lvwDocs.SelectedItem.Tag = 1)
        blnDocIsMain = (lvwDocs.SelectedItem.Index = 1)
        'Doc is Main means it is the controlling document - usually BOM but
        ' sometimes Finishing Instructions, ROM/PLD Image, etc.
    End If
    If CheckList(lvwECOs) Then          'ECO/Revision list has items
        blnPDFExists = (lvwECOs.SelectedItem.ListSubItems(2) = "Yes")
    End If
    
    With fMainForm
        'All menu items cannot be visible = false or an error will occur
        ' make "PlaceHolder" menu item (Index 99) visible = true
        .mnuDocument(99).Visible = True
        'If on lvwDocs and BOM show BOM else hide
        .mnuDocument(gintDocBOM).Visible = blnDocIsBOM Or (blnIsTree And _
            (treTree.SelectedItem.Image = "ClosedFolder" Or _
            treTree.SelectedItem.Image = "ClosedFolderLink"))
        .mnuDocument(gintDocBOMCompare).Visible = .mnuDocument(gintDocBOM).Visible
        .mnuDocument(gintDocBOMHist).Visible = .mnuDocument(gintDocBOM).Visible
        .mnuDocument(gintDocRework).Visible = blnIsTree
        'Show Document Revision Usage if main document is selected
        .mnuDocument(gintDocRevUsage).Visible = blnDocIsMain
        'If on Tree show description history and other tree options
        .mnuDocument(gintDocDescHist).Visible = blnIsTree
        .mnuDocument(gintDocQPL).Visible = blnIsTree
        .mnuDocument(gintDocTree).Visible = blnIsTree And blnIsWhereUsed
        .mnuDocument(gintDocUsed).Visible = blnIsTree And Not blnIsWhereUsed
        'If user can explore and has access to archive then show Explore
        .mnuDocument(gintDocExplore).Visible = UserDocExplorer And DocAccess
        'If on lvwECOs show ECO else hide
        .mnuDocument(gintDocECO).Visible = blnIsECO
        'If pdf exists show pdf else hide
        .mnuDocument(gintDocPDF).Visible = (blnIsECO Or blnIsDoc) And DocAccess
        .mnuDocument(gintDocPDF).Enabled = blnPDFExists
        'If on tree and ECOMaster show add/remove link
        .mnuDocument(gintDocALink).Visible = blnLinkOK
        .mnuDocument(gintDocRLink).Visible = blnLinkOK _
            And (treTree.SelectedItem.Image = "PartLink" Or _
            treTree.SelectedItem.Image = "OpenFolderLink")
        'If on documents and ECOMaster show add/remove document link
        .mnuDocument(gintDocADocLink).Visible = blnDocLinkOK And Not blnIsLinkedDoc _
            And Not blnDocIsBOM 'Can't be BOM or linked document
        .mnuDocument(gintDocRDocLink).Visible = blnDocLinkOK And blnIsLinkedDoc
    End With
    'Show menu bars as needed
    blnLastWasBar = True
    For Each mnuCurrent In fMainForm.mnuDocument
        If mnuCurrent.Visible And mnuCurrent.Caption <> "-" And mnuCurrent.Index <> 99 Then
            'Current menu item is visible and not a bar
            blnLastWasBar = False
        ElseIf mnuCurrent.Caption = "-" Then
            'Current menu item is a bar - make it visible if item above was visible
            ' and not a bar
            mnuCurrent.Visible = Not blnLastWasBar
            'Make blnLastWasBar true only if the bar was made visible
            If Not blnLastWasBar Then
                blnLastWasBar = True
            End If
        End If
        'Exit if last menu item is reached
        If mnuCurrent.Index = 99 Then
            Exit For
        End If
        'Keep track of the last visible menu item
        If mnuCurrent.Visible Then
            Set mnuLastVisible = mnuCurrent
        End If
    Next
    'Show menu if there is one to show
    If Not mnuLastVisible Is Nothing Then
        'If last menu item was a bar - make it invisible
        If mnuLastVisible.Caption = "-" Then
            mnuLastVisible.Visible = False
        End If
        mnuCurrent.Visible = False
        fMainForm.PopupMenu fMainForm.popDocument
    End If
End Sub

Private Function CountVisibleDocMenuItems(Optional blnMakeVisible As Boolean) As Integer
    Dim itmTemp As Object
    'Go through each menu item and count it if it is visible
    For Each itmTemp In fMainForm.mnuDocument
        'Make item visible if blnMakeVisible is true
        If blnMakeVisible Then
            'Hide all menu bars though
            itmTemp.Visible = (itmTemp.Caption <> "-")
        End If
        If itmTemp.Visible Then
            CountVisibleDocMenuItems = CountVisibleDocMenuItems + 1
        End If
    Next
End Function

Public Sub mnuDocument_Click(Index As Integer)
    Dim strPartNumber As String
    Dim strParentNumber As String
    Dim rstTemp As Recordset
    Dim strErrorCaption As String
    
    Select Case Index
    Case gintDocECO     'Show ECO form
        SelectOption "ECO"
    Case gintDocRevUsage    'Show Doc Rev Usage List
        SelectOption "DRU"
    Case gintDocBOM     'Show BOM form
        SelectOption "BOM"
    Case gintDocBOMCompare  'Compare BOM's
        SelectOption "BOM Compare"
    Case gintDocBOMHist  'Show BOM History
        SelectOption "BOM History"
    Case gintDocDescHist  'Show Description History
        SelectOption "Desc History"
    Case gintDocQPL  'Show QPL Info
        SelectOption "QPL"
    Case gintDocUsed    'Show tree form in where used mode
        OpenTree True
    Case gintDocTree    'Show tree form
        OpenTree False
    Case gintDocRework  'Show rework form
        SelectOption "Rework"
    Case gintDocPDF     'Show PDF file
        SelectOption "PDF"
    Case gintDocExplore 'Open archive folder
        SelectOption "Explore"
    Case gintDocALink   'Allow user to add link
        strErrorCaption = "Add Link"
        'Get part number
        strParentNumber = treTree.SelectedItem.Tag
        Do
            strPartNumber = InputBox("Enter part number to link to " & strParentNumber, strErrorCaption)
            If Len(strPartNumber) > 20 Then
                MsgBox "Sorry, part number must be no longer than 20 characters.", vbExclamation, strErrorCaption
            ElseIf InStr(strPartNumber, " ") Then
                MsgBox "Sorry, part number cannot contain spaces", vbExclamation, strErrorCaption
            ElseIf Trim(strParentNumber) = Trim(strPartNumber) Then
                MsgBox "Sorry, an item cannot be linked to itself.", vbExclamation, strErrorCaption
            ElseIf strPartNumber = "" Then
                Exit Sub
            Else
                Exit Do
            End If
        Loop
        'Add parent and part number to LinkedParts table
        Set rstTemp = dbEng.OpenRecordset("LinkedParts")
        On Error GoTo LinkError
        With rstTemp
            .AddNew
            !Parent = strParentNumber
            !Part = strPartNumber
            .Update
        End With
        On Error GoTo 0
        'Rebuild current part of tree
        RebuildNode treTree.SelectedItem
    Case gintDocRLink   'Remove link
        strErrorCaption = "Remove Link"
        'Get part number and parent item
        strParentNumber = treTree.SelectedItem.Parent.Tag
        strPartNumber = treTree.SelectedItem.Tag
        'Verify that this is what the user wants to do.
        If MsgBox("Are you sure you want to remove the link to '" & strPartNumber _
            & "' from '" & strParentNumber & "'?", vbQuestion + vbOKCancel + _
            vbDefaultButton2, strErrorCaption) = vbCancel Then
            Exit Sub
        End If
        'Get record to delete from LinkedParts
        Set rstTemp = dbEng.OpenRecordset("Select * From LinkedParts Where Part = '" _
            & strPartNumber & "' And Parent = '" & strParentNumber & "'")
        If rstTemp.EOF Then
            MsgBox "Error finding record to delete - Link not deleted.", vbExclamation, strErrorCaption
            'Rebuild tree
            BuildTree
            Exit Sub
        End If
        On Error GoTo LinkError
        rstTemp.Delete
        On Error GoTo 0
        'Rebuild current part of tree
        RebuildNode treTree.SelectedItem.Parent
        treTree_NodeClick treTree.SelectedItem    'Refresh document list
    Case gintDocADocLink    'Add document link
        strErrorCaption = "Add Document Link"
        'Get part number
        strPartNumber = treTree.SelectedItem.Tag
        'Prompt user for part number
        Do
            'Use strParentNumber to store the part number of the item we are linking the document to
            strParentNumber = InputBox("Enter part number to link the selected document to.", strErrorCaption)
            If strParentNumber = "" Then
                Exit Sub
            End If
            'See if link already exists
            Set rstTemp = dbEng.OpenRecordset("Select * From LinkedDocuments Where Part = '" _
                & strPartNumber & "' And LinkPart = '" & strParentNumber & "' And Doc = " & lvwDocs.SelectedItem.Tag)
            If Not rstTemp.EOF Then
                MsgBox "Sorry, link already exists!", vbExclamation
            ElseIf Len(strParentNumber) > 20 Then
                MsgBox "Sorry, part number must be no longer than 20 characters.", vbExclamation, strErrorCaption
            ElseIf GetPartDesc(strParentNumber) = "" Then
                MsgBox "Sorry, part number does not exist.", vbExclamation, strErrorCaption
            ElseIf InStr(strParentNumber, " ") Then
                MsgBox "Sorry, part number cannot contain spaces.", vbExclamation, strErrorCaption
            ElseIf InStr(strParentNumber, "(") Or InStr(strParentNumber, ")") Then
                MsgBox "Sorry, part number cannot contain parentheses.", vbExclamation, strErrorCaption
            ElseIf Trim(strParentNumber) = Trim(strPartNumber) Then
                MsgBox "Sorry, an item cannot be linked to itself.", vbExclamation, strErrorCaption
            Else
                Exit Do
            End If
        Loop
        'Add parent(linked part) and part number to LinkedDocuments table
        Set rstTemp = dbEng.OpenRecordset("LinkedDocuments")
        On Error GoTo LinkError
        With rstTemp
            .AddNew
            !LinkPart = strParentNumber
            !Part = strPartNumber
            !Doc = lvwDocs.SelectedItem.Tag
            .Update
        End With
        On Error GoTo 0
        'Notify the user that the link has been created
        MsgBox "The " & strPartNumber & " " & lvwDocs.SelectedItem.Text _
            & " was successfully linked to " & strParentNumber & ".", _
            vbInformation, strErrorCaption
    Case gintDocRDocLink    'Remove document link
        strErrorCaption = "Remove Document Link"
        'Get part number and linked part (stored in strParent)
        strParentNumber = treTree.SelectedItem.Tag
        strPartNumber = GetLinkedDocPN("")
        'Verify that this is what the user wants to do.
        If MsgBox("Are you sure you want to remove the link to '" & lvwDocs.SelectedItem.Text _
            & "' from '" & strParentNumber & "'?", vbQuestion + vbOKCancel + _
            vbDefaultButton2, strErrorCaption) = vbCancel Then
            Exit Sub
        End If
        'Get record to delete from LinkedDocuments
        Set rstTemp = dbEng.OpenRecordset("Select * From LinkedDocuments Where Part = '" _
            & strPartNumber & "' And LinkPart = '" & strParentNumber & "' And Doc = " & lvwDocs.SelectedItem.Tag)
        If rstTemp.EOF Then
            MsgBox "Error finding record to delete - Link not deleted.", vbExclamation, strErrorCaption
            'Refresh document list
            treTree_NodeClick treTree.SelectedItem
            Exit Sub
        End If
        On Error GoTo LinkError
        rstTemp.Delete
        On Error GoTo 0
        'Refresh document list
        treTree_NodeClick treTree.SelectedItem
    End Select
    
    Exit Sub

LinkError:
    MsgBox "Error #" & Err.Number & " encountered while attempting to " _
        & LCase(strErrorCaption) & " - " & Err.Description
End Sub

Private Sub RebuildNode(nodTemp As Node)
    'Clear old sub nodes
    ClearSubNodes nodTemp
    'Mark current node as needing to be checked by AddSubNodes
    nodTemp.Tag = "-" & nodTemp.Tag
    'Add any items that should be directly below this node
    AddSubNodes nodTemp, True
    'See if there are any sub-sub items (to make sure plus and minuses show up
    If nodTemp.Children > 0 Then
        AddSubNodes treTree.SelectedItem
    End If
    'Make sure the current node is expanded
    nodTemp.Expanded = True
    'Nodes Icon should not have changed since this is only called when adding and
    ' removing links on a non-where-used tree.
End Sub

Private Function CheckList(lvwTemp As Object) As Boolean
    'Return true if the object has one or more listitems
    CheckList = lvwTemp.ListItems.Count
End Function

Private Function RightClicked() As Boolean
    'Return true if user clicked the right mouse buttons within .5 seconds
    RightClicked = RightClick And Abs(RightClickTime - Timer) < 0.5
    RightClick = False
    RightClickTime = -5
End Function

Private Sub RightClicking()
    'Setup variables to track if user is clicking the right mouse button
    RightClick = True
    RightClickTime = Timer
End Sub

Private Sub treTree_NodeClick(ByVal Node As Node)
    Dim RClick As Boolean
    Dim qdfTemp As QueryDef
    Dim rstTemp As Recordset
    Dim itmTemp As Object
    Dim strDocSType As String
    Dim rstSize As Recordset
    
    'Show the hourglass
    ShowHourglass True
    
    'Check for right click before .5 seconds passes
    RClick = RightClicked()
    
    'Show Macola description with rev in status bar of current form
    StatusBar1.Panels.Item(1).Text = GetPartDesc(Node.Tag)
    
    '***Populate Docs list***
    'Clear old list
    lvwDocs.ListItems.Clear
    Set qdfTemp = dbEng.QueryDefs("Document List by Part Number with Links")   'set query
    strDocSType = GetDocSType(Node.Tag)
    If strDocSType = "" Then
        qdfTemp("Part Number") = Node.Tag       'set parameter
    Else
        qdfTemp("Part Number") = StripDocSType(Node.Tag)  'set parameter
    End If
    Set rstTemp = qdfTemp.OpenRecordset(dbOpenSnapshot)             'get resultset
    'loop through matches
    Do While Not rstTemp.EOF
        'Only show matching doc if part number includes documents short type
        If strDocSType = "" Or rstTemp!FirstOfShortType = strDocSType Then
            'list doc type name
            Set itmTemp = lvwDocs.ListItems.Add(, , rstTemp!Type)
            'remember doc type number for ECO lookup
            itmTemp.Tag = rstTemp!Doc
        End If
        'Move to the next record
        rstTemp.MoveNext
    Loop
    If lvwDocs.ListItems.Count = 0 Then
        'Clear ECO's list if there are no documents
        lvwECOs.ListItems.Clear
    Else
        'Update ECO's list
        lvwDocs.ListItems(1).Selected = True    'Select first item
        lvwDocs_ItemClick lvwDocs.ListItems(1)  'execute click method
    End If
    
    'If rightclick - show options
    If RClick Then
        BuildDocMenu 3
    End If
    
    'get rid of the hourglass
    ShowHourglass False
End Sub

Private Sub txtPart_KeyPress(KeyAscii As Integer)
    'Track if part has changed to prevent building the tree otherwise
    Changed = True
    'See if user pressed enter
    If KeyAscii = 13 Then
        'user pressed enter - build the tree
        BuildTree
        Changed = False
        'setting KeyAscii to 0 will prevent the text box from beeping
        KeyAscii = 0
    End If
End Sub

Private Sub txtPart_LostFocus()
    'Build the tree if user moves off the part number text box - see txtPart_Keypress
    If Changed Then
        BuildTree
    End If
    Changed = False
End Sub

Private Sub OpenTree(bReversed As Boolean)
    Dim frmTemp As frmDocuments
    
    'Bring up Tree
    Set frmTemp = New frmDocuments
    frmTemp.PartNumber = treTree.SelectedItem.Tag 'Tell form which tree to bring up
    frmTemp.ReverseTree = bReversed
    frmTemp.Show
End Sub

Private Sub BuildTree(Optional blnExpandAll As Boolean, Optional nodCurrent As Variant)
    Dim qdfTemp As QueryDef
    Dim rstTemp As Recordset
    Dim nodTemp As Node
    Dim blnHasBOM As Boolean
    
    'Exit if empty part number
    If txtPart = "" Then
        Exit Sub
    End If
    'If is QPL ID then convert to MS Number
    If UCase(Left(txtPart, 1)) = "Q" Then
        txtPart.Text = GetQPLIDPartNumber(Mid(txtPart, 2))
    End If
    'Show hourglass
    ShowHourglass True
    'Build only part of the tree if a node is specified
    If IsMissing(nodCurrent) Then
        'Show description
        Label1.Caption = GetPartDesc(Trim(txtPart))
        If Label1.Caption = "" Then
            'No matches - clear info about last match
            Me.Caption = FormTitle
            Label1.Caption = "PART NUMBER NOT FOUND!!"
            Beep
            treTree.Nodes.Clear
            lvwDocs.ListItems.Clear
            lvwECOs.ListItems.Clear
            'Get rid of hourglass
            ShowHourglass False
            Exit Sub
        Else
            'Match found - show info about the match
            Me.Caption = FormTitle & " - " & txtPart & " " & IIf(chkRevTree.Value = 0, "Tree", "Where Used Tree")
        End If
        '***Start New Tree***
        'Clear the tree
        treTree.Nodes.Clear
        'Add the root node
        Set nodTemp = treTree.Nodes.Add(, , , txtPart)
        'add description of part
        nodTemp.Text = txtPart & " (" & GetPartDesc(txtPart, True) & ")"
        'Mark part as not yet having nodes added
        nodTemp.Tag = "-" & txtPart
        'Select (highlight) root node
        nodTemp.Selected = True
        AddSubNodes
        'See if root item has a BOM
        Set qdfTemp = dbEng.QueryDefs("HasBOM")
        qdfTemp("Part Number") = txtPart.Text
        Set rstTemp = qdfTemp.OpenRecordset(dbOpenSnapshot)
        blnHasBOM = Not rstTemp.EOF
        'Select Appropriate Icon
        If blnHasBOM Then
            nodTemp.Image = "ClosedFolder"
            nodTemp.ExpandedImage = "OpenFolder"
        Else
            nodTemp.Image = "Part"
        End If
        'Expand first level
        nodTemp.Expanded = True
    End If
    
    'Execute NodeClick subroutine
    treTree_NodeClick treTree.SelectedItem
    
    'get rid of the hourglass
    ShowHourglass False
End Sub

Private Sub AddSubNodes(Optional nodParent As Variant, Optional blnCurrentLevel As Boolean)
    Dim strQueryName As String
    Dim qdfTemp As QueryDef
    Dim rstTemp As Recordset
    Dim nodTemp As Node
    Dim intCurrentNode As Integer
    
    ShowHourglass True
    If chkRevTree.Value = 0 Then
        'Where used is not checked - use the parent items query
        strQueryName = "Parent Items Only"
    Else
        'Where used is checked - use the where used query
        strQueryName = "Parents of Part"
    End If
    
    'Prepare the query
    Set qdfTemp = dbEng.QueryDefs(strQueryName)
    
    'Get the first node to start with
    If IsMissing(nodParent) Then
        'Current node is root which has no parent
        intCurrentNode = 1
    ElseIf blnCurrentLevel Then
        intCurrentNode = nodParent.Index
    Else
        intCurrentNode = nodParent.Child.Index
    End If
    'Loop through the nodes under the specified parent
    Do
        'Look for nodes that haven't been checked for subassemblies
        With treTree.Nodes(intCurrentNode)
            If Left(.Tag, 1) = "-" Then
                'Lookup current node's subassemblies
                qdfTemp("Part Number") = Mid(.Tag, 2)
                Set rstTemp = qdfTemp.OpenRecordset(dbOpenSnapshot)
                'Add any subassemblies as child nodes
                Do While Not rstTemp.EOF
                    'Add child nodes
                    Set nodTemp = treTree.Nodes.Add(treTree.Nodes(intCurrentNode), tvwChild, , rstTemp!Parent)
                    nodTemp.Tag = "-" & nodTemp.Text
                    'Show correct Icon
                    If rstTemp!HasBOM Then
                        If rstTemp!IsLink Then
                            nodTemp.Image = "ClosedFolderLink"
                            nodTemp.ExpandedImage = "OpenFolderLink"
                        Else
                            nodTemp.Image = "ClosedFolder"
                            nodTemp.ExpandedImage = "OpenFolder"
                        End If
                    Else
                        If rstTemp!IsLink Then
                            nodTemp.Image = "PartLink"
                        Else
                            nodTemp.Image = "Part"
                        End If
                    End If
                    'add description to part
                    nodTemp.Text = nodTemp.Text & " (" & Trim(rstTemp!Desc1) & ")"
                    'Move to next record
                    rstTemp.MoveNext
                Loop
            End If
            'Tag the current node as already processed
            If Left(.Tag, 1) = "-" Then
                .Tag = Mid(.Tag, 2)
            End If
            ' Set n to the next node's index.
            If intCurrentNode = treTree.Nodes(intCurrentNode).LastSibling.Index Then
                Exit Do
            Else
                intCurrentNode = .Next.Index
            End If
        End With
    Loop
    ShowHourglass False
End Sub

Private Sub ClearSubNodes(nodParent As Variant)
    Dim nodTemp As Node
    Dim intCurrentNode As Integer
    
    'If there are no child nodes then exit
    If nodParent.Children = 0 Then
        Exit Sub
    End If
    
    ShowHourglass True
    'Get index of first child node
    intCurrentNode = nodParent.Child.Index
    
    'Loop through the nodes under the specified parent
    Do While nodParent.Children > 0
        'Remove current child node
        treTree.Nodes.Remove nodParent.Child.Index
    Loop
    ShowHourglass False
End Sub

Private Function GetArchivePath(strPartNumber As String) As String
    Dim intLen As Integer
    Dim intStart As Integer
    Dim intEnd As Integer
    Dim lngNumPart As Long
    Dim lngStart100 As Long
    Dim lngStart1000 As Long
    Dim x As Integer
    
    'Take leading letters and trailing characters off of part number
    intLen = Len(strPartNumber)
    For x = 1 To intLen
        If IsNumeric(Mid(strPartNumber, x, 1)) Then
            'Numeric - get start of numeric part
            If intStart = 0 Then
                intStart = x
            End If
        Else
            'Not numeric - get end of numeric part
            If intStart <> 0 Then
                'Got start already now we must be at the end
                Exit For
            End If
        End If
        intEnd = x
    Next
    If intStart = 0 Then
        'No numbers in the part number
        lngNumPart = 0
    Else
        'strip out the numeric part
        lngNumPart = Val(Mid(strPartNumber, intStart, (intEnd - intStart) + 1))
    End If
    'Calculate the lowest begining of range
    lngStart1000 = (Int(lngNumPart / 1000) * 1000)
    lngStart100 = (Int(lngNumPart / 100) * 100)
    GetArchivePath = PadZeros(lngStart1000) & "-" & PadZeros(lngStart1000 + 999) & "\"
    GetArchivePath = GetArchivePath & PadZeros(lngStart100) & _
        "-" & PadZeros(lngStart100 + 99) & "\" & Trim(strPartNumber) & "\"
End Function

Private Function PadZeros(ByVal strUnpaded As String) As String
    Const intMinLength As Integer = 4
    'Get rid of extraspaces
    strUnpaded = Trim(strUnpaded)
    'see if long as needs to be
    If Len(strUnpaded) < intMinLength Then
        'Add zeros on the left of the string
        PadZeros = Right(String(intMinLength, "0") & strUnpaded, intMinLength)
    Else
        'Original string was already long enough
        PadZeros = strUnpaded
    End If
End Function

Private Function AccessArchive(strFilePath As String, Optional blnOpen As Boolean) As Boolean
    Dim blnFileExists As Boolean
    Dim RetVal As Long
    Const strErrorCaption As String = "Error Opening File"

    If Not DocAccess Then
        'Ignore this call if they don't have access
        Exit Function
    End If
    'Make sure file exists
    On Error Resume Next
    blnFileExists = (Dir(strFilePath) <> "")
    On Error GoTo 0
    'Open file if requested
    If blnOpen Then
        If Not blnFileExists Then
            MsgBox Chr(34) & strFilePath & Chr(34) _
                & " does not exists!", vbExclamation, strErrorCaption
            Exit Function
        End If
        'Code here should open the file
        RetVal = ShellExecute(Me.hwnd, "Open", strFilePath, "", "", 3)
        If RetVal = 31 Then
            If UCase(Right(strFilePath, 3)) = "PDF" Then
                If MsgBox("Adobe Acrobat does not appear to be installed. Do you want to attempt to install it?", vbQuestion + vbOKCancel) = vbOK Then
                    RetVal = ShellExecute(Me.hwnd, "Open", gstrPDFViewerSetup, "", "", 3)
                    If RetVal < 33 Then
                        MsgBox "Error opening Acrobat Reader setup.  Please make sure the file " & vbCrLf _
                            & gstrPDFViewerSetup & " exists.", vbExclamation
                    End If
                    Exit Function
                End If
            End If
            MsgBox "Could not open " & strFilePath & ".  Associated application may not be installed.", vbExclamation, strErrorCaption
        ElseIf RetVal < 33 Then
            MsgBox "Error attempting to open " & strFilePath, vbExclamation, strErrorCaption
        End If
    Else
        AccessArchive = blnFileExists
    End If
    'Return results
End Function

Private Function ExploreArchive(strPartNumber As String, Optional blnMarkedUp As Boolean)
    Dim strFullPath As String
    Dim blnFolderExists As Boolean
    Dim RetVal
    Const strErrorCaption As String = "Explore Folder Error"
    
    'Get full path to current part numbers archive directory.
    If blnMarkedUp Then
        strFullPath = DocMarkPath & GetArchivePath(strPartNumber)
    Else
        strFullPath = DocPath & GetArchivePath(strPartNumber)
    End If
    'See if the directory exists
    On Error Resume Next
    blnFolderExists = (Dir(strFullPath, vbDirectory) <> "")
    On Error GoTo 0
    'Explore if possible
    If blnFolderExists Then
        'Attempt to open explorer
        RetVal = ShellExecute(Me.hwnd, "Open", strFullPath, "", "", 1)
        If RetVal < 33 Then
            MsgBox "Error attempting to explore " & strFullPath, vbExclamation, strErrorCaption
        End If
    Else
        MsgBox "Sorry, " & strFullPath & " folder not found!", vbExclamation, strErrorCaption
    End If
End Function

Public Sub SelectOption(strOption As String)
    Dim strFormName, strNumber, strPrompt As String
    Dim frmTemp As frmManage
    Dim str2ndNumber As String
    Dim blnOK As Boolean
    
    'Use the part number for prompt by default
    strPrompt = "part number"
    ShowHourglass True
    blnOK = True
    
    'See which option was selected
    On Error Resume Next
    Select Case strOption
    Case "DRU"  'Document Revision Usage
        strFormName = "DRU"
        strNumber = treTree.SelectedItem.Tag
        'Get Next ECO Number
        If lvwECOs.SelectedItem.Index + 1 > lvwECOs.ListItems.Count Then
            str2ndNumber = -1
        Else
            str2ndNumber = lvwECOs.ListItems(lvwECOs.SelectedItem.Index + 1).Text
        End If
    Case "BOM"
        strFormName = "BOM"
        strNumber = treTree.SelectedItem.Tag
    Case "BOM Compare"
        strFormName = "BOM Compare"
        strNumber = treTree.SelectedItem.Tag
        str2ndNumber = InputBox("Enter BOM part number to compare against.", "BOM Compare for " & strNumber)
        If str2ndNumber = "" Then
            blnOK = False
        ElseIf Trim(str2ndNumber) = Trim(strNumber) Then
            MsgBox "Sorry, numbers must be different", vbExclamation
            blnOK = False
        Else
            If Not HasBOM(str2ndNumber, True) Then
                blnOK = False
            End If
        End If
    Case "BOM History"
        strFormName = "BOM History"
        strNumber = treTree.SelectedItem.Tag
        If Not HasBOM(strNumber, True) Then
            blnOK = False
        End If
    Case "Desc History"
        strFormName = "Desc History"
        strNumber = treTree.SelectedItem.Tag
    Case "QPL"
        strFormName = "QPL"
        strNumber = treTree.SelectedItem.Tag
    Case "Explore"
        strFormName = "Explore"
        'If doc is linked get part number otherwise use selected tree part number
        strNumber = StripDocSType(GetLinkedDocPN(treTree.SelectedItem.Tag))
    Case "ExploreMark"
        strFormName = "ExploreMark"
        strNumber = StripDocSType(treTree.SelectedItem.Tag)
    Case "PDF"
        If CheckList(lvwECOs) Then
            If lvwECOs.SelectedItem.ListSubItems(2) = "No" Then
                MsgBox "Sorry, there is no PDF for the currently selected revision.", vbExclamation, "View PDF"
                blnOK = False
            End If
        End If
        strFormName = "PDF"
        strNumber = lvwECOs.SelectedItem.Tag
        strPrompt = "revision"
    Case "Rework"
        strFormName = "Rework"
        strNumber = treTree.SelectedItem.Tag
    Case "SelectedECO", "ECO"
        strFormName = "ECO"
        strNumber = lvwECOs.SelectedItem.Text
        strPrompt = "ECO"
    End Select
    On Error GoTo 0
    If Not blnOK Then
        ShowHourglass False
        Exit Sub
    End If
    'Open a form if needed
    If strFormName <> "" Then
        If strNumber = "" Then
            'strNumber could not be set - show error to user
            MsgBox "Sorry, no " & strPrompt & " has been selected.", vbExclamation
        Else
            Select Case strFormName
            Case "DRU" 'Document Revision Usage List
                Set frmTemp = New frmManage
                With frmTemp
                    .mstrFormCaption = "Document Revision Usage List for " & strNumber & " revision " & lvwECOs.SelectedItem.SubItems(1)
                    .mstrQueryName = "DocRevUsage"
                    .mobjColumnAttributes.Add "Document Type", 2000, False
                    .mobjColumnAttributes.Add "Rev", 500, False
                    .mobjColumnAttributes.Add "Description", 0, False
                    .mobjColumnAttributes.Add "Part", 0, False
                    .mblnNoUpdate = True
                    .strParam1Name = "Part Number"
                    .strParam1Value = strNumber
                    .strParam2Name = "NextECO"
                    .strParam2Value = str2ndNumber
                End With
            Case "BOM Compare"
                Set frmTemp = New frmManage
                With frmTemp
                    .mstrFormCaption = "Conversion of a " & strNumber & " into a " & str2ndNumber
                    .mstrQueryName = "BOM Compare"
                    .mobjColumnAttributes.Add "Change", 800, False
                    .mobjColumnAttributes.Add "Qty", 500, False
                    .mobjColumnAttributes.Add "Part#", 800, False
                    .mobjColumnAttributes.Add "Description", 5000, False
                    .mobjColumnAttributes.Add "Cost", 800, False
                    .mblnNoUpdate = True
                    .strParam1Name = "From"
                    .strParam1Value = strNumber
                    .strParam2Name = "To"
                    .strParam2Value = str2ndNumber
                End With
                Load frmTemp    'Force form to load
                If frmTemp.OK Then
                    frmTemp.Show
                Else
                    Unload frmTemp
                End If
            Case "BOM History"
                Set frmTemp = New frmManage
                With frmTemp
                    .mstrFormCaption = "BOM Changes History for " & strNumber
                    .mstrQueryName = "BOM Change History"
                    .mobjColumnAttributes.Add "Part#", 800, False
                    .mobjColumnAttributes.Add "OldQty", 800, False
                    .mobjColumnAttributes.Add "NewQty", 800, False
                    .mobjColumnAttributes.Add "Description", 5000, False
                    .mblnNoUpdate = True
                    .strParam1Name = "Part Number"
                    .strParam1Value = strNumber
                End With
            Case "Desc History"
                Set frmTemp = New frmManage
                With frmTemp
                    .mstrFormCaption = "Description Changes History for " & strNumber
                    .mstrQueryName = "Description Change History"
                    .mobjColumnAttributes.Add "Description", 5000, False
                    .mobjColumnAttributes.Add "Cost", 800, False
                    .mblnNoUpdate = True
                    .strParam1Name = "Part Number"
                    .strParam1Value = strNumber
                End With
            Case "QPL"
                Set frmTemp = New frmManage
                With frmTemp
                    .mstrFormCaption = "QPL Info for " & strNumber & " " & GetQPLDesc(strNumber)
                    .mstrQueryName = "QPL Manufacturers"
                    .mobjColumnAttributes.Add "Manufacturer", 3000, False
                    .mobjColumnAttributes.Add "Mfrs Part#", 3000, False
                    .mobjColumnAttributes.Add "QPL ID", 1200, False
                    .mblnNoUpdate = True
                    .strParam1Name = "Part Number"
                    .strParam1Value = strNumber
                End With
            Case "Explore"
                'Open explorer window
                ExploreArchive (strNumber)
            Case "ExploreMark"
                'Open explorer window
                ExploreArchive (strNumber), True
            Case "PDF"
                'Open PDF file
                AccessArchive (strNumber), True
            Case Else
                'Open the form for the selected option
                fMainForm.OpenAnyForm (strFormName), (strNumber)
            End Select
        End If
    End If
    'Load manage form if needed
    If Not frmTemp Is Nothing Then
        Load frmTemp    'Force form to load
        If frmTemp.OK Then
            frmTemp.Show
        Else
            Unload frmTemp
        End If
    End If
    ShowHourglass False
End Sub
