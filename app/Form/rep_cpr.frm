VERSION 5.00
Object = "{F62B9FA4-455F-4FE3-8A2D-205E4F0BCAFB}#11.5#0"; "CRViewer.dll"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form rep_cpr 
   Caption         =   "Statement of Account (rep_cpr)"
   ClientHeight    =   10935
   ClientLeft      =   1710
   ClientTop       =   3600
   ClientWidth     =   13140
   ScaleHeight     =   10935
   ScaleWidth      =   13140
   Begin CrystalActiveXReportViewerLib11_5Ctl.CrystalActiveXReportViewer CRViewer 
      Height          =   9615
      Left            =   240
      TabIndex        =   2
      Top             =   840
      Width           =   19215
      _cx             =   33893
      _cy             =   16960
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
      LocaleID        =   1033
      EnableInteractiveParameterPrompting=   0   'False
   End
   Begin MSComCtl2.DTPicker dtp_cpr 
      Height          =   735
      Left            =   4440
      TabIndex        =   1
      Top             =   120
      Visible         =   0   'False
      Width           =   3735
      _ExtentX        =   6588
      _ExtentY        =   1296
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   24
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   282656769
      CurrentDate     =   41891
   End
   Begin VB.Label testlabel 
      Caption         =   "Label1"
      Height          =   375
      Left            =   8760
      TabIndex        =   3
      Top             =   240
      Visible         =   0   'False
      Width           =   1935
   End
   Begin VB.Label lblSelectDate 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Please Select Date"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   24
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   555
      Left            =   240
      TabIndex        =   0
      Top             =   120
      Visible         =   0   'False
      Width           =   4020
   End
End
Attribute VB_Name = "rep_cpr"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub dtp_cpr_Change()

    '<EhHeader>
    On Error GoTo dtp_cpr_Change_Err

    'TxtLog "Entered dtp_cpr_Change"
    '</EhHeader>
    '100     Form_Load
    '<EhFooter>
    'TxtLog "Exited dtp_cpr_Change"
    Exit Sub

dtp_cpr_Change_Err:
    ErrReport Err.Description, "LendingClientV2.rep_cpr.dtp_cpr_Change", Erl

    Resume Next

    '</EhFooter>

End Sub

Private Sub InitializeRSLoan(pASScODE As Integer)

        '<EhHeader>
        On Error GoTo InitializeRSLoan_Err

        '</EhHeader>
100     If rsLoan1.State = 1 Then rsLoan1.Close
102     rsLoan1.Open " Select * from tblLoan where Code = " & pASScODE & " and Status = 'Good' Order By LoanID Desc"

        '<EhFooter>
        Exit Sub

InitializeRSLoan_Err:
        ErrReport Err.Description, "Please call brayan immediately 0915-891-8530 LendingClientV2.rep_cpr.InitializeRSLoan", Erl

        Resume Next

        '</EhFooter>

End Sub

Private Sub Diclosure2()

        '<EhHeader>
        On Error GoTo Diclosure2_Err

        '</EhHeader>
        Dim RunningBal, TotalAmort, PaymentAmount, TermsDay As Double

        'TODO: remove unused variable InterestAmount , OutstandingBalance, PrincipalAmount, TotalPrincipal, TotalInterest, InterestAmountLoanTotal, PrincipalAmountStart
        'Dim TotalInterest, PrincipalAmountStart, OutstandingBalance, RunningBal, TotalPrincipal, InterestAmount, PrincipalAmount, InterestAmountLoanTotal, TotalAmort, PaymentAmount, TermsDay As Double
        Dim ctr2 As Integer

        Dim DueDate, DateRelease As Date

        'clean up table delete all data
        'Call connect
100     conn.Execute "delete * from tblAmortizationSchedule"
        'conn.Close
        'Initialize DB
        'connect
        'Call Loan1
102     Call AmortizationSchedule ' table setup

        'Given values
104     If rsLoan1.EOF = True Then Exit Sub
106     DateRelease = rsLoan1!DateRelease
108     DueDate = rsLoan1!DateRelease + 1
110     TotalAmort = Format(rsLoan1!total, "####################")
112     PaymentAmount = rsLoan1!PaymentPerDay
114     TermsDay = Val(rsLoan1!LoanPeriod) - (Val(rsLoan1!LoanPeriod) / 36 * 4) ' get the variable with less sundays
        'For monitoring of values or totals. Can be used to control balance to be equal to
        ' Initialize
116     ctr2 = 1
118     RunningBal = TotalAmort ' change from PrincipalAmountStart to totalamort

120     For ctr2 = 1 To (TermsDay + 1) 'Val(rsLoan1!LoanPeriod)  ' number of days

            'total for monthly Payment or recurring payment
            'totalPayments = Val(PaymentAmount) + Val(totalPayments)
            'start equal to PrincipalAmount
            'Balance of principal
122         If PaymentAmount > Val(RunningBal) Then
124             PaymentAmount = RunningBal 'set to remaining balance
126             RunningBal = RunningBal - Val(PaymentAmount)
            Else
                'totalPayments = Val(PaymentAmount) + Val(totalPayments)
128             RunningBal = RunningBal - Val(PaymentAmount)
            End If

            'check if paymentamount is less than running balance
130         With rsAmortizationSchedule
132             .AddNew
134             !LoanID = rsLoan1!LoanID
136             !Numbering = ctr2
138             !Date = Format(DueDate, "MM/dd/yyyy")
140             !Rate = rsLoan1!InterestRate ' Val(TermsDay * txtInterestRate / 100) * 100
142             !Amortization = PaymentAmount
144             !runningBalance = Val(RunningBal)
146             .Update
            End With

148         DueDate = DateAdd("d", 1, DueDate)

            'add if sunday skip 1 day find code
150         If Weekday(DueDate) = vbSunday Then
152             DueDate = DateAdd("d", 1, DueDate)
            End If

154     Next ctr2

        '<EhFooter>
        Exit Sub

Diclosure2_Err:
        ErrReport Err.Description, "Please call brayan immediately 0915-891-8530 LendingClientV2.rep_cpr.Diclosure2", Erl

        Resume Next

        '</EhFooter>

End Sub

'</EhFooter>
Function Disclosure(pASScODE As Integer)
    ' called by cmdGenerateDisclosure_Click()
    'Call connect
    Call Loan1
    Call InitializeRSLoan(pASScODE)
    Call Diclosure2
    testlabel.Caption = pASScODE

    Dim CRApp  As New CRAXDDRT.Application

    Dim Report As New CRAXDDRT.Report

    Set Report = CRApp.OpenReport(ReportPath & "Disclosure.rpt ")
    Report.Database.Tables(1).Location = ServerPath & "\DB\JCashdb.mdb"
    Report.Database.Tables(1).SetSessionInfo "", Chr$(10) & "kim123"
    CRViewer.ReportSource = Report
    CRViewer.viewReport
    CRViewer.Zoom (1)
    CRViewer.DisplayTabs = False
    CRViewer.EnableGroupTree = False
    CRViewer.EnableCloseButton = False
    CRViewer.EnableStopButton = False
    CRViewer.EnableExportButton = True
    Report.RecordSelectionFormula = "{tblCustomer.Code} = " & testlabel & "and {tblLoan.Status} = 'Good'"
    rep_cpr.WindowState = vbMaximized
    'CRViewer.PrintReport
    rep_cpr.Refresh
End Function

Function pASScODE4SOA(pASScODE As Integer)

        'TODO: Enter task description here
        '<EhHeader>
        On Error GoTo pASScODE4SOA_Err

        'TxtLog "Entered pASScODE4SOA"
        '</EhHeader>

100     testlabel.Caption = pASScODE

        Dim CRApp  As New CRAXDDRT.Application

        Dim Report As New CRAXDDRT.Report

102     Set Report = CRApp.OpenReport(ReportPath & "CPR.rpt")
104     Report.Database.Tables(1).Location = ServerPath & "\DB\JCashdb.mdb"
106     Report.Database.Tables(1).SetSessionInfo "", Chr$(10) & "kim123"
108     CRViewer.ReportSource = Report
110     CRViewer.viewReport
112     CRViewer.Zoom (1)
114     CRViewer.DisplayTabs = False
116     CRViewer.EnableGroupTree = False
118     CRViewer.EnableCloseButton = False
120     CRViewer.EnableStopButton = False
122     CRViewer.EnableExportButton = True
124     Report.RecordSelectionFormula = "{tblCustomer.Code} = " & testlabel & ""
126     rep_cpr.WindowState = vbMaximized
        'CRViewer.PrintReport
128     rep_cpr.Refresh
Me.Show
    Me.WindowState = vbMaximized  ' Maximize the form
    CRViewer.Width = Me.Width - 800    ' Set viewer width to form width
    CRViewer.Height = Me.Height - 1500  ' Set viewer height
        '<EhFooter>
        'TxtLog "Exited pASScODE4SOA"
        Exit Function

pASScODE4SOA_Err:
        ErrReport Err.Description, "LendingClientV2.rep_cpr.pASScODE4SOA", Erl

        Resume Next

        '</EhFooter>

End Function

