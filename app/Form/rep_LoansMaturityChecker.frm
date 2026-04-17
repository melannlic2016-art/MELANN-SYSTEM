VERSION 5.00
Object = "{F62B9FA4-455F-4FE3-8A2D-205E4F0BCAFB}#11.5#0"; "CRViewer.dll"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form rep_LoansMaturityChecker 
   BackColor       =   &H00C0FFC0&
   Caption         =   "rep_LoansMaturityChecker"
   ClientHeight    =   10335
   ClientLeft      =   390
   ClientTop       =   1095
   ClientWidth     =   17565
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
   ScaleHeight     =   10335
   ScaleWidth      =   17565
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
      Top             =   585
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
      EnableProgressControl=   -1  'True
      EnableSearchControl=   -1  'True
      EnableRefreshButton=   -1  'True
      EnableDrillDown =   -1  'True
      EnableAnimationControl=   0   'False
      EnableSelectExpertButton=   0   'False
      EnableToolbar   =   -1  'True
      DisplayBorder   =   0   'False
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
      BeginProperty DataFormat 
         Type            =   1
         Format          =   "MM/dd/yyyy"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   1033
         SubFormatType   =   3
      EndProperty
      Height          =   615
      Left            =   10200
      TabIndex        =   2
      Top             =   585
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
      Format          =   239206401
      CurrentDate     =   43341
   End
   Begin MSComCtl2.DTPicker DTP_End_Date 
      BeginProperty DataFormat 
         Type            =   1
         Format          =   "MM/dd/yyyy"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   1033
         SubFormatType   =   3
      EndProperty
      Height          =   615
      Left            =   15000
      TabIndex        =   3
      Top             =   585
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
      Format          =   239206401
      CurrentDate     =   43341
   End
   Begin VB.Label lblLoansMaturity 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Loans Maturity List"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF0000&
      Height          =   375
      Left            =   120
      TabIndex        =   7
      Top             =   120
      Width           =   20055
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
      Top             =   720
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
      Top             =   720
      Width           =   1455
   End
   Begin VB.Label lblSelectStarting 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   $"rep_LoansMaturityChecker.frx":0000
      BeginProperty Font 
         Name            =   "Candara"
         Size            =   11.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000080&
      Height          =   810
      Left            =   360
      TabIndex        =   1
      Top             =   120
      Width           =   7080
      WordWrap        =   -1  'True
   End
End
Attribute VB_Name = "rep_LoansMaturityChecker"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

'Sub PrintReport()
'
'        '<EhHeader>
'        On Error GoTo PrintReport_Err
'
'        '</EhHeader>
'        Dim CRApp  As New CRAXDDRT.Application
'
'        Dim Report As New CRAXDDRT.Report
'
'100     Set Report = CRApp.OpenReport( _
'            ReportPath & _
'            "loans maturity checker.rpt")
'102     Report.Database.Tables(1).Location = _
'            ServerPath & "\DB\JCashdb.mdb"
'104     Report.Database.Tables( _
'            1).SetSessionInfo "", Chr$(10) & _
'            "kim123"
'106     CRViewer.ReportSource = Report
'
'        ' the solution was just to swith the format to dd/mm wahhhhhhhhhhhhhhhhh!!!!!!!!!!!!!!!
'        Dim startDate As String
'
'        Dim strString As String
'
'        Dim EndDate   As String
'
'108     startDate = Format(CStr(DateAdd("d", 0, _
'            MaturityDate)), "dd/mm/yyyy")
'
'110     EndDate = Format((CStr(DTP_End_Date)), _
'            "dd/mm/yyyy")
'
'112     strString = _
'            "{tblLoan.Status} = 'Good' and {tblLoan.Maturity} in  DateTime('" _
'            & startDate & "') to DateTime('" & _
'            EndDate & "') "
'        'Print strString, MaturityDate, DTP_End_Date, startDate, EndDate
'114     Report.RecordSelectionFormula = strString
'116     MaturityDate.Enabled = False
'118     cmdPrint.Enabled = False
'120     cmdPrint.Caption = "Working"
'122     CRViewer.viewReport
'
'124     While CRViewer.IsBusy
'
'126         DoEvents
'
'        Wend
'
'128     CRViewer.Zoom (100)
'130     Me.WindowState = vbMaximized
'132     MaturityDate.Enabled = True
'134     cmdPrint.Enabled = True
'136     cmdPrint.Caption = "Go Print"
'138     MousePointer = vbNormal
'
'        '<EhFooter>
'        Exit Sub
'
'PrintReport_Err:
'        ErrReport Err.Description, _
'            "Please call brayan immediately 0915-891-8530 LendingClientV2.rep_LoansMaturityChecker.PrintReport", _
'            Erl
'
'        Resume Next
'
'        '</EhFooter>
'
'End Sub

Sub PrintReport()

        '<EhHeader>
    On Error GoTo PrintReport_Err

        '</EhHeader>

    Dim CRApp As New CRAXDDRT.Application
    Dim Report As CRAXDDRT.Report

    Set Report = CRApp.OpenReport(ReportPath & "loans maturity checker.rpt")
    Report.Database.Tables(1).Location = ServerPath & "\DB\JCashdb.mdb"
    Report.Database.Tables(1).SetSessionInfo "", Chr$(10) & "kim123"
     CRViewer.ReportSource = Report

    Dim startDate As Date
    Dim endDate As Date
    Dim strString As String

    MousePointer = vbHourglass

    ' Dates from controls or variables
    startDate = MaturityDate
    endDate = DTP_End_Date

    ' Force format to MM/dd/yyyy regardless of system locale
    Dim startDateStr As String
    Dim endDateStr As String
    startDateStr = Format$(startDate, "MM/dd/yyyy")
    endDateStr = Format$(endDate, "MM/dd/yyyy")

    ' Use US-style date string in Crystal syntax
    strString = "{tblLoan.Status} = 'Good' and " & _
                "Date({tblLoan.Maturity}) in Date(#" & startDateStr & "#) to Date(#" & endDateStr & "#)"

    Report.RecordSelectionFormula = strString

    MaturityDate.Enabled = False
    cmdPrint.Enabled = False
    cmdPrint.Caption = "Working"

    CRViewer.viewReport

    Do While CRViewer.IsBusy
        DoEvents
    Loop

    CRViewer.Zoom 100
    Me.WindowState = vbMaximized

    MaturityDate.Enabled = True
    cmdPrint.Enabled = True
    cmdPrint.Caption = "Go Print"
    MousePointer = vbNormal
  
  
    '<EhFooter>
        Exit Sub

PrintReport_Err:
        ErrReport Err.Description, _
            "Please call brayan immediately 0915-891-8530 LendingClientV2.rep_LoansMaturityChecker.PrintReport", _
            Erl

        Resume Next

        '/EhFooter>

End Sub

Sub PrintReportBackup()

        'delete later  backup
        Dim CRApp  As New CRAXDDRT.Application

        Dim Report As New CRAXDDRT.Report

100     Set Report = CRApp.OpenReport( _
            ReportPath & _
            "loans maturity checker.rpt")
102     Report.Database.Tables(1).Location = _
            ServerPath & "\DB\JCashdb.mdb"
104     Report.Database.Tables( _
            1).SetSessionInfo "", Chr$(10) & _
            "kim123"
106     CRViewer.ReportSource = Report

        Dim startDate As Date

        Dim strString As String

        Dim endDate   As Date

        MousePointer = vbHourglass
        'Date(Year({datetimefield}), Month({datetimefield}), Day({datetimefield}))
        'let's just say it is a recordset value for now
        startDate = Format(MaturityDate, _
            "M/d/yyyy")

        '
        endDate = Format((DTP_End_Date), _
            "M/d/yyyy")

        startDate = (MaturityDate)

        endDate = (DTP_End_Date)

        ' the fucking solution was just to swith the format to dd/mm wahhhhhhhhhhhhhhhhh!!!!!!!!!!!!!!!
        'strString = "{tblLoan.Status} = 'Good' and date({tblLoan.Maturity}) in  Date('" & startDate & "') to Date('" & EndDate & "') "
        strString = _
            "{tblLoan.Status} = 'Good' and date({tblLoan.Maturity}) in  CDate('" _
            & Format(MaturityDate, _
            "dd/mm/yyyy") & "') to CDate('" & _
            Format(DTP_End_Date, "dd/mm/yyyy") _
            & "') "
        'Cls
        'Print strString, MaturityDate, DTP_End_Date, startDate, EndDate
        'strString = "{tblLoan.Status} = 'Good' and date({tblLoan.Maturity}) in  Date(format(MaturityDate, "M/d/yyyy")   to Date(format(DTP_End_Date, "M/d/yyyy") & "
        '    Report.RecordSelectionFormula = _
             "{tblLoan.Status} = 'Good' and {tblCustomer.Balance} <> 0 and {tblLoan.Maturity} >= #" _
             & MaturityDate & "#" & collectorIDs
        Report.RecordSelectionFormula = strString
        '
        '{tblLoan.TotalAmortization} <> 0 and
        '{tblLoan.Status} = "Good" and
        '{@PastDueMarkerNumberOfDays} >= 30.00
        MaturityDate.Enabled = False
        cmdPrint.Enabled = False
        cmdPrint.Caption = "Working"
108     CRViewer.viewReport

        While CRViewer.IsBusy

            DoEvents

        Wend

110     CRViewer.Zoom (100)
112     Me.WindowState = vbMaximized
        MaturityDate.Enabled = True
        cmdPrint.Enabled = True
        cmdPrint.Caption = "Go Print"
        MousePointer = vbNormal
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
    CRViewer.Height = Me.Height - 2000   ' Set viewer height to form height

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
    ErrReport Err.Description, _
        "LendingClientV2.rep_CollectorList.Form_Load", _
        Erl

    Resume Next

    '</EhFooter>

End Sub

