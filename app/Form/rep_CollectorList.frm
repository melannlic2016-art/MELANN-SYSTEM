VERSION 5.00
Object = "{F62B9FA4-455F-4FE3-8A2D-205E4F0BCAFB}#11.5#0"; "CRViewer.dll"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form rep_CollectorsPastdueClientsPlus30Days 
   Caption         =   "rep_CollectorsPastdueClientsPlus30Days"
   ClientHeight    =   10350
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   14535
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form2"
   ScaleHeight     =   10350
   ScaleWidth      =   14535
   WindowState     =   2  'Maximized
   Begin VB.CommandButton cmdPrint 
      Caption         =   "GO Print"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   600
      Left            =   17760
      TabIndex        =   6
      Top             =   480
      Width           =   2055
   End
   Begin CrystalActiveXReportViewerLib11_5Ctl.CrystalActiveXReportViewer CRViewer 
      Height          =   9135
      Left            =   120
      TabIndex        =   0
      Top             =   1320
      Width           =   19995
      _cx             =   35269
      _cy             =   16113
      DisplayGroupTree=   -1  'True
      DisplayToolbar  =   -1  'True
      EnableGroupTree =   -1  'True
      EnableNavigationControls=   -1  'True
      EnableStopButton=   -1  'True
      EnablePrintButton=   -1  'True
      EnableZoomControl=   -1  'True
      EnableCloseButton=   -1  'True
      EnableProgressControl=   0   'False
      EnableSearchControl=   -1  'True
      EnableRefreshButton=   -1  'True
      EnableDrillDown =   -1  'True
      EnableAnimationControl=   -1  'True
      EnableSelectExpertButton=   0   'False
      EnableToolbar   =   -1  'True
      DisplayBorder   =   -1  'True
      DisplayTabs     =   -1  'True
      DisplayBackgroundEdge=   -1  'True
      SelectionFormula=   ""
      EnablePopupMenu =   -1  'True
      EnableExportButton=   -1  'True
      EnableSearchExpertButton=   0   'False
      EnableHelpButton=   0   'False
      LaunchHTTPHyperlinksInNewBrowser=   -1  'True
      EnableLogonPrompts=   -1  'True
      LocaleID        =   13321
      EnableInteractiveParameterPrompting=   0   'False
   End
   Begin MSComCtl2.DTPicker MaturityDate 
      Height          =   615
      Left            =   10200
      TabIndex        =   2
      Top             =   465
      Width           =   2655
      _ExtentX        =   4683
      _ExtentY        =   1085
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   282918913
      CurrentDate     =   43341
   End
   Begin MSComCtl2.DTPicker DTP_End_Date 
      Height          =   615
      Left            =   15000
      TabIndex        =   3
      Top             =   465
      Width           =   2295
      _ExtentX        =   4048
      _ExtentY        =   1085
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   282656769
      CurrentDate     =   43341
   End
   Begin VB.Label lblEndDate 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "End Date"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   13560
      TabIndex        =   5
      Top             =   600
      Width           =   1290
   End
   Begin VB.Label lblStartDate 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Start Date"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   8640
      TabIndex        =   4
      Top             =   600
      Width           =   1455
   End
   Begin VB.Label lblSelectStarting 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   $"rep_CollectorList.frx":0000
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   11.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   1080
      Left            =   360
      TabIndex        =   1
      Top             =   120
      Width           =   8415
      WordWrap        =   -1  'True
   End
End
Attribute VB_Name = "rep_CollectorsPastdueClientsPlus30Days"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Sub PrintReport()

        '<EhHeader>
        On Error GoTo PrintReport_Err

        '</EhHeader>
        Dim CRApp  As New CRAXDDRT.Application

        Dim Report As New CRAXDDRT.Report

100     Set Report = CRApp.OpenReport(ReportPath & "collectors past due based on maturity plus 30days.rpt")
102     Report.Database.Tables(1).Location = ServerPath & "\DB\JCashdb.mdb"
104     Report.Database.Tables(1).SetSessionInfo "", Chr$(10) & "kim123"
106     CRViewer.ReportSource = Report

        Dim startDate As String

        Dim strString As String

        Dim EndDate   As String

108     startDate = CStr(DateAdd("d", -1, MaturityDate))

110     EndDate = CStr(DTP_End_Date)

112     strString = "{@PastDueMarkerNumberOfDays} > 29.00 and {tblLoan.Status} = 'Good' and {tblLoan.Maturity} in  DateTime('" & startDate & "') to DateTime('" & EndDate & "') "
114     Report.RecordSelectionFormula = strString
116     MaturityDate.Enabled = False
118     cmdPrint.Enabled = False
120     cmdPrint.Caption = "Working"
122     CRViewer.viewReport

124     While CRViewer.IsBusy

126         DoEvents

        Wend

128     CRViewer.Zoom (100)
130     rep_CollectorsPastdueClientsPlus30Days.WindowState = vbMaximized
132     MaturityDate.Enabled = True
134     cmdPrint.Enabled = True
136     cmdPrint.Caption = "Go Print"

        '<EhFooter>
        Exit Sub

PrintReport_Err:
        ErrReport Err.Description, "Please call brayan immediately 0915-891-8530 LendingClientV2.rep_CollectorsPastdueClientsPlus30Days.PrintReport", Erl

        Resume Next

        '</EhFooter>

End Sub

Private Sub cmdPrint_Click()
    PrintReport
End Sub

Private Sub Form_Load()

    '<EhHeader>
    On Error GoTo Form_Load_Err

    'TxtLog "Entered Form_Load"
    '</EhHeader>

    MaturityDate = Now
    DTP_End_Date = Now
    Me.Show
    Me.WindowState = vbMaximized  ' Maximize the form
    CRViewer.Width = Me.Width - 800    ' Set viewer width to form width
    CRViewer.Height = Me.Height - 1500  ' Set viewer height
    '
    '        Dim CRApp  As New CRAXDDRT.Application
    '
    '        Dim Report As New CRAXDDRT.Report
    '
    '100     Set Report = CRApp.OpenReport( _
    '                ServerPath & "\report\collector list updated.rpt")
    '102     Report.Database.Tables(1).Location = ServerPath & "\DB\JCashdb.mdb"
    '104     Report.Database.Tables(1).SetSessionInfo "", Chr$(10) & "kim123"
    '106     CRViewer.ReportSource = Report
    '        Report.RecordSelectionFormula = _
    '                "{@PastDueMarkerNumberOfDays} >= 30.00 and {tblLoan.Status} = 'Good' and {tblLoan.Maturity} >= #" _
    '                & MaturityDate & "#"
    '108     CRViewer.viewReport
    '110     CRViewer.Zoom (100)
    '112     rep_CollectorList.WindowState = vbMaximized
    '<EhFooter>
    'TxtLog "Exited Form_Load"
    Exit Sub

Form_Load_Err:
    ErrReport Err.Description, "LendingClientV2.rep_CollectorList.Form_Load", Erl

    Resume Next

    '</EhFooter>

End Sub
