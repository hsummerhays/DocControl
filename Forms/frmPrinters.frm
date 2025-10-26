VERSION 5.00
Begin VB.Form frmPrinters 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Printer Setup"
   ClientHeight    =   1485
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4905
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   1485
   ScaleWidth      =   4905
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdCancelPrint 
      Caption         =   "Cancel"
      Height          =   405
      Left            =   3180
      TabIndex        =   6
      Top             =   960
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "Print"
      Height          =   405
      Left            =   480
      TabIndex        =   4
      Top             =   960
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.CommandButton cmdCancel 
      Cancel          =   -1  'True
      Caption         =   "Exit"
      Height          =   390
      Left            =   1875
      TabIndex        =   0
      Top             =   975
      Width           =   1065
   End
   Begin VB.ComboBox cboReports 
      Height          =   315
      Left            =   975
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   375
      Width           =   3690
   End
   Begin VB.Frame Frame4 
      Caption         =   "Selected Printer"
      Height          =   765
      Left            =   75
      TabIndex        =   2
      Top             =   75
      Width           =   4740
      Begin VB.Label Label4 
         Caption         =   "Printer:"
         Height          =   240
         Left            =   300
         TabIndex        =   3
         Top             =   375
         Width           =   615
      End
   End
   Begin VB.CommandButton cmdPreview 
      Caption         =   "Preview/Export"
      Height          =   405
      Left            =   1785
      TabIndex        =   5
      Top             =   960
      Visible         =   0   'False
      Width           =   1305
   End
End
Attribute VB_Name = "frmPrinters"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public frmActive As Form

Private Sub cboReports_Click()
    'Set reports printer to the selected value
    SetPrinter ReportsPrinter, cboReports.Text
    'Save new printer name to the registry
    SaveSetting App.Title, "ReportsPrinter", "Name", cboReports.Text
End Sub

Private Sub cmdCancel_Click()
    Unload Me
End Sub

Private Sub cmdCancelPrint_Click()
    Unload Me
End Sub

Private Sub cmdPreview_Click()
    frmActive.SetFocus
    fMainForm.PrintFormReport True
    Unload Me
End Sub

Private Sub cmdPrint_Click()
    'Set focus back to the original active form
    frmActive.SetFocus
    'Call print code
    fMainForm.PrintFormReport False
    'Get rid of this form
    Unload Me
End Sub

Public Sub SetPrintMode(blnPrintMode As Boolean)
    'Hide print and preview buttons when just doing
    ' printer setup (blnPrintMode = false)
    cmdCancel.Visible = Not blnPrintMode
    cmdCancelPrint.Visible = blnPrintMode
    cmdPrint.Visible = blnPrintMode
    cmdPreview.Visible = blnPrintMode
    Me.Caption = IIf(blnPrintMode, "Print Report", "Printer Setup")
End Sub

Private Sub Form_Load()
    'Get list of printers
    GetPrinters
    'Attempt to select current printer in combo box (if it exists)
    On Error Resume Next
    cboReports.Text = ReportsPrinter.DeviceName
End Sub

Public Function SetPrinter(prtPrinter As Printer, sPrinterName As String) As String
    Dim x As Printer
    'Set the printer printer to selected printer
    Set prtPrinter = Nothing
    For Each x In Printers
        If x.DeviceName = sPrinterName Then
            Set prtPrinter = x
        End If
    Next
    If Not prtPrinter Is Nothing Then
        SetPrinter = prtPrinter.DeviceName
    End If
End Function

Private Sub GetPrinters()
    Dim x As Printer
    
    'Put list of printers in combo box
    For Each x In Printers
        cboReports.AddItem x.DeviceName
    Next
End Sub
