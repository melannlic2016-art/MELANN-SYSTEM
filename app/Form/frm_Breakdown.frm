VERSION 5.00
Begin VB.Form frm_Breakdown 
   Caption         =   "frmBreakdown"
   ClientHeight    =   6780
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   9720
   LinkTopic       =   "Form1"
   ScaleHeight     =   6780
   ScaleWidth      =   9720
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox txtTwenty 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   375
      Left            =   2520
      TabIndex        =   5
      Text            =   "0"
      Top             =   2880
      Width           =   1695
   End
   Begin VB.TextBox txtFifty 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   375
      Left            =   2520
      TabIndex        =   4
      Text            =   "0"
      Top             =   2400
      Width           =   1695
   End
   Begin VB.TextBox txtOneHundred 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   375
      Left            =   2520
      TabIndex        =   3
      Text            =   "0"
      Top             =   1920
      Width           =   1695
   End
   Begin VB.TextBox txtTwoHundred 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   375
      Left            =   2520
      TabIndex        =   2
      Text            =   "0"
      Top             =   1440
      Width           =   1695
   End
   Begin VB.TextBox txtFiveHundred 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   375
      Left            =   2520
      TabIndex        =   1
      Text            =   "0"
      Top             =   960
      Width           =   1695
   End
   Begin VB.TextBox txtThousand 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   375
      Left            =   2520
      TabIndex        =   0
      Text            =   "0"
      Top             =   480
      Width           =   1695
   End
   Begin VB.Frame Frame1 
      Caption         =   "Money BreakDown"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   6735
      Left            =   120
      TabIndex        =   6
      Top             =   0
      Width           =   9495
      Begin VB.TextBox txtTime 
         BackColor       =   &H0080FFFF&
         Height          =   375
         Left            =   6360
         TabIndex        =   38
         Top             =   1800
         Width           =   3015
      End
      Begin VB.ComboBox cbCollector 
         Height          =   315
         Left            =   6360
         TabIndex        =   36
         Top             =   3000
         Width           =   3015
      End
      Begin VB.Timer Timer1 
         Interval        =   1
         Left            =   6600
         Top             =   4440
      End
      Begin VB.TextBox txtDate 
         BackColor       =   &H0080FFFF&
         Height          =   375
         Left            =   6360
         TabIndex        =   31
         Top             =   840
         Width           =   3015
      End
      Begin VB.CommandButton Command2 
         Caption         =   "Close"
         Height          =   735
         Left            =   4440
         TabIndex        =   29
         Top             =   5880
         Width           =   1695
      End
      Begin VB.TextBox txtTotalten 
         Alignment       =   1  'Right Justify
         BackColor       =   &H0080FFFF&
         Enabled         =   0   'False
         Height          =   375
         Left            =   4440
         TabIndex        =   28
         Text            =   "0.00"
         Top             =   3720
         Width           =   1695
      End
      Begin VB.TextBox txtTen 
         Alignment       =   1  'Right Justify
         Enabled         =   0   'False
         Height          =   375
         Left            =   2400
         TabIndex        =   27
         Text            =   "0"
         Top             =   3720
         Width           =   1695
      End
      Begin VB.TextBox txtTotalone 
         Alignment       =   1  'Right Justify
         BackColor       =   &H0080FFFF&
         Enabled         =   0   'False
         Height          =   375
         Left            =   4440
         TabIndex        =   26
         Text            =   "0.00"
         Top             =   4680
         Width           =   1695
      End
      Begin VB.TextBox txtTotalfive 
         Alignment       =   1  'Right Justify
         BackColor       =   &H0080FFFF&
         Enabled         =   0   'False
         Height          =   375
         Left            =   4440
         TabIndex        =   25
         Text            =   "0.00"
         Top             =   4200
         Width           =   1695
      End
      Begin VB.TextBox txtTotaltwenty 
         Alignment       =   1  'Right Justify
         BackColor       =   &H0080FFFF&
         Enabled         =   0   'False
         Height          =   375
         Left            =   4440
         TabIndex        =   24
         Text            =   "0.00"
         Top             =   2880
         Width           =   1695
      End
      Begin VB.TextBox txtTotalfifty 
         Alignment       =   1  'Right Justify
         BackColor       =   &H0080FFFF&
         Enabled         =   0   'False
         Height          =   375
         Left            =   4440
         TabIndex        =   23
         Text            =   "0.00"
         Top             =   2400
         Width           =   1695
      End
      Begin VB.TextBox txtTotalhundred 
         Alignment       =   1  'Right Justify
         BackColor       =   &H0080FFFF&
         Enabled         =   0   'False
         Height          =   375
         Left            =   4440
         TabIndex        =   18
         Text            =   "0.00"
         Top             =   1920
         Width           =   1695
      End
      Begin VB.TextBox txtTotaltwohundred 
         Alignment       =   1  'Right Justify
         BackColor       =   &H0080FFFF&
         Enabled         =   0   'False
         Height          =   375
         Left            =   4440
         TabIndex        =   16
         Text            =   "0.00"
         Top             =   1440
         Width           =   1695
      End
      Begin VB.TextBox txtTotalfivehundred 
         Alignment       =   1  'Right Justify
         BackColor       =   &H0080FFFF&
         Enabled         =   0   'False
         Height          =   375
         Left            =   4440
         TabIndex        =   15
         Text            =   "0.00"
         Top             =   960
         Width           =   1695
      End
      Begin VB.TextBox txtTotalthousand 
         Alignment       =   1  'Right Justify
         BackColor       =   &H0080FFFF&
         Enabled         =   0   'False
         Height          =   375
         Left            =   4440
         TabIndex        =   11
         Text            =   "0.00"
         Top             =   480
         Width           =   1695
      End
      Begin VB.TextBox txtTotal 
         Alignment       =   1  'Right Justify
         BackColor       =   &H0080FFFF&
         Enabled         =   0   'False
         Height          =   495
         Left            =   4440
         TabIndex        =   10
         Text            =   "0.00"
         Top             =   5280
         Width           =   1695
      End
      Begin VB.CommandButton btnAdd 
         Caption         =   "&Add"
         Height          =   735
         Left            =   480
         TabIndex        =   9
         Top             =   5880
         Width           =   1695
      End
      Begin VB.TextBox txtOne 
         Alignment       =   1  'Right Justify
         Enabled         =   0   'False
         Height          =   375
         Left            =   2400
         TabIndex        =   8
         Text            =   "0"
         Top             =   4680
         Width           =   1695
      End
      Begin VB.TextBox txtfive 
         Alignment       =   1  'Right Justify
         Enabled         =   0   'False
         Height          =   375
         Left            =   2400
         TabIndex        =   7
         Text            =   "0"
         Top             =   4200
         Width           =   1695
      End
      Begin VB.Label Label12 
         AutoSize        =   -1  'True
         Caption         =   "Collector:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   6480
         TabIndex        =   37
         Top             =   2520
         Width           =   990
      End
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         Caption         =   "Time"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   6480
         TabIndex        =   33
         Top             =   1320
         Width           =   510
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "Date:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   6480
         TabIndex        =   32
         Top             =   480
         Width           =   585
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         Caption         =   "Ten                         :"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   360
         TabIndex        =   30
         Top             =   3720
         Width           =   1965
      End
      Begin VB.Line Line1 
         X1              =   360
         X2              =   6600
         Y1              =   5160
         Y2              =   5160
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         Caption         =   "One                        :"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   360
         TabIndex        =   22
         Top             =   4680
         Width           =   1950
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         Caption         =   "Five                        :"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   360
         TabIndex        =   21
         Top             =   4200
         Width           =   1935
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Twenty                    :"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   360
         TabIndex        =   20
         Top             =   2880
         Width           =   2010
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Fifty                         :"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   360
         TabIndex        =   19
         Top             =   2400
         Width           =   2010
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "One Hundred        :"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   360
         TabIndex        =   17
         Top             =   1920
         Width           =   1980
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Two Hundred        :"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   360
         TabIndex        =   14
         Top             =   1440
         Width           =   1965
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Five Hundred        :"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   360
         TabIndex        =   13
         Top             =   960
         Width           =   1965
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "One Thousand      :"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   360
         TabIndex        =   12
         Top             =   480
         Width           =   1995
      End
   End
   Begin VB.Label lblUserlevel 
      AutoSize        =   -1  'True
      Height          =   195
      Left            =   9720
      TabIndex        =   35
      Top             =   4200
      Width           =   45
   End
   Begin VB.Label lblUser 
      AutoSize        =   -1  'True
      Height          =   195
      Left            =   9720
      TabIndex        =   34
      Top             =   3600
      Width           =   45
   End
End
Attribute VB_Name = "frm_Breakdown"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

'<CSCC>
'--------------------------------------------------------------------------------
'    Component  : frm_Breakdown
'    Project    : Project1
'
'    Description: [This Module will compute the breakdown of collectopn of every collector in a day]
'
'    Modified   :
'--------------------------------------------------------------------------------
'</CSCC>

Sub addItems()
        '<EhHeader>
        On Error GoTo addItems_Err
        TxtLog "Entered addItems"
        '</EhHeader>


        '<CsTrace>

100     AxCsTrace "Project1", "frm_Breakdown", "additems", ProcEnter
        '</CsTrace>

102     If rsCollector.State = 1 Then rsCollector.Close
104     rsCollector.Open "Select * from tblCollector "

106     If rsCollector.RecordCount <> 0 Then

108         Do While Not rsCollector.EOF
110             cbCollector.AddItem rsCollector!lastname
112             rsCollector.MoveNext
            Loop

        End If

        '<CsTrace>
114     AxCsTrace "Project1", "frm_Breakdown", "additems", ProcExit

        '</CsTrace>


        '<EhFooter>
        TxtLog "Exited addItems"
        Exit Sub

addItems_Err:
        ErrReport Err.Description, "LendingClient.frm_Breakdown.addItems", Erl
        Resume Next
        '</EhFooter>
End Sub

Sub Compute()
        '<EhHeader>
        On Error GoTo Compute_Err
        TxtLog "Entered Compute"
        '</EhHeader>


        Dim sum As Double

        '<CsTrace>

100     AxCsTrace "Project1", "frm_Breakdown", "Compute", ProcEnter
        '</CsTrace>
        
102     If txtTotalthousand.Text > 0# Or txtTotalfivehundred.Text > 0# Or _
                txtTotaltwohundred.Text > 0# Or txtTotalhundred.Text > 0# Then
104         sum = Val(txtTotalthousand.Text) + Val(txtTotalfivehundred.Text) + Val( _
                    txtTotaltwohundred.Text) + Val(txtTotalhundred.Text) + Val( _
                    txtTotalfifty.Text) + Val(txtTotaltwenty.Text) + Val( _
                    txtTotalten.Text) + Val(txtTotalfive.Text) + Val(txtTotalone.Text)
106         txtTotal.Text = Format$(Val(sum), "###,###,##0.00")
        End If

        '<CsTrace>
108     AxCsTrace "Project1", "frm_Breakdown", "Compute", ProcExit

        '</CsTrace>


        '<EhFooter>
        TxtLog "Exited Compute"
        Exit Sub

Compute_Err:
        ErrReport Err.Description, "LendingClient.frm_Breakdown.Compute", Erl
        Resume Next
        '</EhFooter>
End Sub

Private Sub btnAdd_Click()
        '<EhHeader>
        On Error GoTo btnAdd_Click_Err
        TxtLog "Entered btnAdd_Click"
        '</EhHeader>


        '<CsTrace>

100     AxCsTrace "Project1", "frm_Breakdown", "btnAdd_Click", ProcEnter
        '</CsTrace>

102     If btnAdd.Caption = "&Add" Then
104         btnAdd.Caption = "&Save"
106         txtThousand.Enabled = True
108         txtFiveHundred.Enabled = True
110         txtTwoHundred.Enabled = True
112         txtOneHundred.Enabled = True
114         txtFifty.Enabled = True
116         txtTwenty.Enabled = True
118         txtTen.Enabled = True
120         txtfive.Enabled = True
122         txtOne.Enabled = True
        
124         txtThousand.SetFocus
126     ElseIf btnAdd.Caption = "&Save" Then

128         If cbCollector.Text = "" Then
130             MsgBox "Collector field must not be blank", vbInformation, _
                        "Webplus Lending Corporation"
132             cbCollector.SetFocus
134         ElseIf txtThousand.Text = "" Or txtFiveHundred.Text = "" Or _
                    txtTwoHundred.Text = "" Or txtOneHundred.Text = "" Or txtFifty.Text _
                    = "" Or txtTwenty.Text = "" Or txtTen.Text = "" Or txtfive.Text = _
                    "" Or txtOne.Text = "" Then
136             MsgBox "All fields should not be blank", vbInformation, _
                        "Webplus Lending Corporation."
            
            Else

138             If MsgBox("Are you sure you want to add this record?", vbQuestion + _
                        vbYesNo) = vbYes Then

140                 If rsBreak.State = 1 Then rsBreak.Close
    
142                 rsBreak.Open "Select * from tblBreakdown "
       
144                 With rsBreak
146                     .AddNew
148                     !OneThousand = txtThousand.Text
150                     !FiveHundred = txtFiveHundred.Text
152                     !TwoHundred = txtTwoHundred.Text
154                     !OneHundred = txtOneHundred.Text
156                     !Fifty = txtFifty.Text
158                     !Twenty = txtTwenty.Text
160                     !Ten = txtTen.Text
162                     !Five = txtfive.Text
164                     !One = txtOne.Text
166                     !TotalThousand = txtTotalthousand.Text
168                     !TotalFiveHundred = txtTotalfivehundred.Text
170                     !TotalTwoHundred = txtTotaltwohundred.Text
172                     !TotalOneHundred = txtTotalhundred.Text
174                     !TotalFifty = txtTotalfifty.Text
176                     !TotalTwenty = txtTotaltwenty.Text
178                     !TotalTen = txtTotalten.Text
180                     !TotalFive = txtTotalfive.Text
182                     !TOtalOne = txtTotalone.Text
184                     !TodayDate = txtDate.Text
186                     !Time = txtTime.Text
188                     !Collector = cbCollector.Text
190                     !User = lblUser.Caption
192                     .Update
                    End With

194                 If rsTrail.State = 1 Then rsTrail.Close
196                 rsTrail.Open "Select * from tblTrail where Username = '" & _
                            lblUser.Caption & "'"

198                 With rsTrail
200                     .AddNew
202                     !UserName = lblUser.Caption
204                     !userlevel = lblUserlevel.Caption
206                     !Activity = "Add Breakdown Record"
208                     !Time = txtTime.Text
210                     !Date = txtDate.Text
212                     .Update
                    End With

214                 MsgBox "Money Breakdown has been saved.", vbInformation
216                 Unload Me
218                 frm_Breakdown.lblUser.Caption = MDIForm1.lblusername.Caption
220                 frm_Breakdown.lblUserlevel.Caption = MDIForm1.lblUserlevel.Caption
222                 Me.Show
                End If
            End If
        End If

        '<CsTrace>
224     AxCsTrace "Project1", "frm_Breakdown", "btnAdd_Click", ProcExit

        '</CsTrace>


        '<EhFooter>
        TxtLog "Exited btnAdd_Click"
        Exit Sub

btnAdd_Click_Err:
        ErrReport Err.Description, "LendingClient.frm_Breakdown.btnAdd_Click", Erl
        Resume Next
        '</EhFooter>
End Sub

Private Sub cbCollector_KeyPress(KeyAscii As Integer)
        '<EhHeader>
        On Error GoTo cbCollector_KeyPress_Err
        TxtLog "Entered cbCollector_KeyPress"
        '</EhHeader>


        '<CsTrace>
        Dim sCodeSMARTParams As String

100     sCodeSMARTParams = AxCsDumpParamValue("KeyAscii", KeyAscii)

102     AxCsTrace "Project1", "frm_Breakdown", "cbCollector_KeyPress (" & _
                sCodeSMARTParams & ")", ProcEnter
        '</CsTrace>
104     KeyAscii = 0

        '<CsTrace>
106     AxCsTrace "Project1", "frm_Breakdown", "cbCollector_KeyPress", ProcExit

        '</CsTrace>


        '<EhFooter>
        TxtLog "Exited cbCollector_KeyPress"
        Exit Sub

cbCollector_KeyPress_Err:
        ErrReport Err.Description, "LendingClient.frm_Breakdown.cbCollector_KeyPress", Erl
        Resume Next
        '</EhFooter>
End Sub

Private Sub Command2_Click()
        '<EhHeader>
        On Error GoTo Command2_Click_Err
        TxtLog "Entered Command2_Click"
        '</EhHeader>


        '<CsTrace>

100     AxCsTrace "Project1", "frm_Breakdown", "Command2_Click", ProcEnter
        '</CsTrace>
102     Unload Me

        '<CsTrace>
104     AxCsTrace "Project1", "frm_Breakdown", "Command2_Click", ProcExit

        '</CsTrace>


        '<EhFooter>
        TxtLog "Exited Command2_Click"
        Exit Sub

Command2_Click_Err:
        ErrReport Err.Description, "LendingClient.frm_Breakdown.Command2_Click", Erl
        Resume Next
        '</EhFooter>
End Sub

Private Sub Form_Load()
        '<EhHeader>
        On Error GoTo Form_Load_Err
        TxtLog "Entered Form_Load"
        '</EhHeader>


        '<CsTrace>

100     AxCsTrace "Project1", "frm_Breakdown", "Form_Load", ProcEnter
        '</CsTrace>
102     Call connect
104     Call Break
106     Call Collector

108     Call Compute
110     Call addItems
        '<CsTrace>
112     AxCsTrace "Project1", "frm_Breakdown", "Form_Load", ProcExit

        '</CsTrace>


        '<EhFooter>
        TxtLog "Exited Form_Load"
        Exit Sub

Form_Load_Err:
        ErrReport Err.Description, "LendingClient.frm_Breakdown.Form_Load", Erl
        Resume Next
        '</EhFooter>
End Sub

Private Sub Timer1_Timer()
    '<EhHeader>
    On Error Resume Next
    '</EhHeader>


    txtDate.Text = Date
    txtTime.Text = Time
End Sub

Private Sub txtFifty_Change()
        '<EhHeader>
        On Error GoTo txtFifty_Change_Err
        TxtLog "Entered txtFifty_Change"
        '</EhHeader>

        
        '<CsTrace>

100     AxCsTrace "Project1", "frm_Breakdown", "txtFifty_Change", ProcEnter

        '</CsTrace>
        Dim total As Double
        
102     total = Val(txtFifty.Text) * Val(50)
104     txtTotalfifty.Text = Val(total)
        '<CsTrace>
106     AxCsTrace "Project1", "frm_Breakdown", "txtFifty_Change", ProcExit

        '</CsTrace>


        '<EhFooter>
        TxtLog "Exited txtFifty_Change"
        Exit Sub

txtFifty_Change_Err:
        ErrReport Err.Description, "LendingClient.frm_Breakdown.txtFifty_Change", Erl
        Resume Next
        '</EhFooter>
End Sub

Private Sub txtFifty_KeyPress(KeyAscii As Integer)
        '<EhHeader>
        On Error GoTo txtFifty_KeyPress_Err
        TxtLog "Entered txtFifty_KeyPress"
        '</EhHeader>


        '<CsTrace>
        Dim sCodeSMARTParams As String

100     sCodeSMARTParams = AxCsDumpParamValue("KeyAscii", KeyAscii)

102     AxCsTrace "Project1", "frm_Breakdown", "txtFifty_KeyPress (" & sCodeSMARTParams _
                & ")", ProcEnter
        '</CsTrace>

        Dim strvalid As String

104     strvalid = "0987654321"

106     If InStr(1, strvalid, Chr$(KeyAscii)) Then
  
108     ElseIf KeyAscii = 8 Then
110         KeyAscii = 8
112     ElseIf KeyAscii = 13 Then
114         txtTwenty.SetFocus
    
        Else
116         KeyAscii = 0
        End If

        '<CsTrace>
118     AxCsTrace "Project1", "frm_Breakdown", "txtFifty_KeyPress", ProcExit

        '</CsTrace>


        '<EhFooter>
        TxtLog "Exited txtFifty_KeyPress"
        Exit Sub

txtFifty_KeyPress_Err:
        ErrReport Err.Description, "LendingClient.frm_Breakdown.txtFifty_KeyPress", Erl
        Resume Next
        '</EhFooter>
End Sub

Private Sub txtFifty_LostFocus()
        '<EhHeader>
        On Error GoTo txtFifty_LostFocus_Err
        TxtLog "Entered txtFifty_LostFocus"
        '</EhHeader>


        '<CsTrace>

100     AxCsTrace "Project1", "frm_Breakdown", "txtFifty_LostFocus", ProcEnter
        '</CsTrace>
102     Call Compute
        '<CsTrace>
104     AxCsTrace "Project1", "frm_Breakdown", "txtFifty_LostFocus", ProcExit

        '</CsTrace>


        '<EhFooter>
        TxtLog "Exited txtFifty_LostFocus"
        Exit Sub

txtFifty_LostFocus_Err:
        ErrReport Err.Description, "LendingClient.frm_Breakdown.txtFifty_LostFocus", Erl
        Resume Next
        '</EhFooter>
End Sub

Private Sub txtfive_Change()
        '<EhHeader>
        On Error GoTo txtfive_Change_Err
        TxtLog "Entered txtfive_Change"
        '</EhHeader>


        '<CsTrace>

100     AxCsTrace "Project1", "frm_Breakdown", "txtfive_Change", ProcEnter

        '</CsTrace>
        Dim total As Double

102     total = Val(txtfive.Text) * Val(5)
104     txtTotalfive.Text = Val(total)
        '<CsTrace>
106     AxCsTrace "Project1", "frm_Breakdown", "txtfive_Change", ProcExit

        '</CsTrace>


        '<EhFooter>
        TxtLog "Exited txtfive_Change"
        Exit Sub

txtfive_Change_Err:
        ErrReport Err.Description, "LendingClient.frm_Breakdown.txtfive_Change", Erl
        Resume Next
        '</EhFooter>
End Sub

Private Sub txtfive_KeyPress(KeyAscii As Integer)
        '<EhHeader>
        On Error GoTo txtfive_KeyPress_Err
        TxtLog "Entered txtfive_KeyPress"
        '</EhHeader>


        '<CsTrace>
        Dim sCodeSMARTParams As String

100     sCodeSMARTParams = AxCsDumpParamValue("KeyAscii", KeyAscii)

102     AxCsTrace "Project1", "frm_Breakdown", "txtfive_KeyPress (" & sCodeSMARTParams _
                & ")", ProcEnter
        '</CsTrace>

        Dim strvalid As String

104     strvalid = "0987654321"

106     If InStr(1, strvalid, Chr$(KeyAscii)) Then
  
108     ElseIf KeyAscii = 8 Then
110         KeyAscii = 8
112     ElseIf KeyAscii = 13 Then
114         txtOne.SetFocus
    
        Else
116         KeyAscii = 0
        End If

        '<CsTrace>
118     AxCsTrace "Project1", "frm_Breakdown", "txtfive_KeyPress", ProcExit

        '</CsTrace>


        '<EhFooter>
        TxtLog "Exited txtfive_KeyPress"
        Exit Sub

txtfive_KeyPress_Err:
        ErrReport Err.Description, "LendingClient.frm_Breakdown.txtfive_KeyPress", Erl
        Resume Next
        '</EhFooter>
End Sub

Private Sub txtfive_LostFocus()
        '<EhHeader>
        On Error GoTo txtfive_LostFocus_Err
        TxtLog "Entered txtfive_LostFocus"
        '</EhHeader>


        '<CsTrace>

100     AxCsTrace "Project1", "frm_Breakdown", "txtfive_LostFocus", ProcEnter
        '</CsTrace>
102     Call Compute
        '<CsTrace>
104     AxCsTrace "Project1", "frm_Breakdown", "txtfive_LostFocus", ProcExit

        '</CsTrace>


        '<EhFooter>
        TxtLog "Exited txtfive_LostFocus"
        Exit Sub

txtfive_LostFocus_Err:
        ErrReport Err.Description, "LendingClient.frm_Breakdown.txtfive_LostFocus", Erl
        Resume Next
        '</EhFooter>
End Sub

Private Sub txtFiveHundred_Change()
        '<EhHeader>
        On Error GoTo txtFiveHundred_Change_Err
        TxtLog "Entered txtFiveHundred_Change"
        '</EhHeader>


        '<CsTrace>

100     AxCsTrace "Project1", "frm_Breakdown", "txtFiveHundred_Change", ProcEnter

        '</CsTrace>
        Dim total As Double

102     total = Val(txtFiveHundred.Text) * Val(500)
104     txtTotalfivehundred.Text = Val(total)
        '<CsTrace>
106     AxCsTrace "Project1", "frm_Breakdown", "txtFiveHundred_Change", ProcExit

        '</CsTrace>


        '<EhFooter>
        TxtLog "Exited txtFiveHundred_Change"
        Exit Sub

txtFiveHundred_Change_Err:
        ErrReport Err.Description, "LendingClient.frm_Breakdown.txtFiveHundred_Change", Erl
        Resume Next
        '</EhFooter>
End Sub

Private Sub txtFiveHundred_KeyPress(KeyAscii As Integer)
        '<EhHeader>
        On Error GoTo txtFiveHundred_KeyPress_Err
        TxtLog "Entered txtFiveHundred_KeyPress"
        '</EhHeader>


        '<CsTrace>
        Dim sCodeSMARTParams As String

100     sCodeSMARTParams = AxCsDumpParamValue("KeyAscii", KeyAscii)

102     AxCsTrace "Project1", "frm_Breakdown", "txtFiveHundred_KeyPress (" & _
                sCodeSMARTParams & ")", ProcEnter
        '</CsTrace>

        Dim strvalid As String

104     strvalid = "0987654321"

106     If InStr(1, strvalid, Chr$(KeyAscii)) Then
  
108     ElseIf KeyAscii = 8 Then
110         KeyAscii = 8
112     ElseIf KeyAscii = 13 Then
114         txtTwoHundred.SetFocus
        Else
116         KeyAscii = 0
        End If

        '<CsTrace>
118     AxCsTrace "Project1", "frm_Breakdown", "txtFiveHundred_KeyPress", ProcExit

        '</CsTrace>


        '<EhFooter>
        TxtLog "Exited txtFiveHundred_KeyPress"
        Exit Sub

txtFiveHundred_KeyPress_Err:
        ErrReport Err.Description, "LendingClient.frm_Breakdown.txtFiveHundred_KeyPress", Erl
        Resume Next
        '</EhFooter>
End Sub

Private Sub txtFiveHundred_LostFocus()
        '<EhHeader>
        On Error GoTo txtFiveHundred_LostFocus_Err
        TxtLog "Entered txtFiveHundred_LostFocus"
        '</EhHeader>


        '<CsTrace>

100     AxCsTrace "Project1", "frm_Breakdown", "txtFiveHundred_LostFocus", ProcEnter
        '</CsTrace>
102     Call Compute
        '<CsTrace>
104     AxCsTrace "Project1", "frm_Breakdown", "txtFiveHundred_LostFocus", ProcExit

        '</CsTrace>


        '<EhFooter>
        TxtLog "Exited txtFiveHundred_LostFocus"
        Exit Sub

txtFiveHundred_LostFocus_Err:
        ErrReport Err.Description, "LendingClient.frm_Breakdown.txtFiveHundred_LostFocus", Erl
        Resume Next
        '</EhFooter>
End Sub

Private Sub txtOne_Change()
        '<EhHeader>
        On Error GoTo txtOne_Change_Err
        TxtLog "Entered txtOne_Change"
        '</EhHeader>


        '<CsTrace>

100     AxCsTrace "Project1", "frm_Breakdown", "txtOne_Change", ProcEnter

        '</CsTrace>
        Dim total As Double

102     total = Val(txtOne.Text) * Val(1)
104     txtTotalone.Text = Val(total)
        '<CsTrace>
106     AxCsTrace "Project1", "frm_Breakdown", "txtOne_Change", ProcExit

        '</CsTrace>


        '<EhFooter>
        TxtLog "Exited txtOne_Change"
        Exit Sub

txtOne_Change_Err:
        ErrReport Err.Description, "LendingClient.frm_Breakdown.txtOne_Change", Erl
        Resume Next
        '</EhFooter>
End Sub

Private Sub txtOne_KeyPress(KeyAscii As Integer)
        '<EhHeader>
        On Error GoTo txtOne_KeyPress_Err
        TxtLog "Entered txtOne_KeyPress"
        '</EhHeader>


        '<CsTrace>
        Dim sCodeSMARTParams As String

100     sCodeSMARTParams = AxCsDumpParamValue("KeyAscii", KeyAscii)

102     AxCsTrace "Project1", "frm_Breakdown", "txtOne_KeyPress (" & sCodeSMARTParams & _
                ")", ProcEnter
        '</CsTrace>

104     If KeyAscii = 13 Then
106         Call btnAdd_Click 'btnSave_Click
        End If

        '<CsTrace>
108     AxCsTrace "Project1", "frm_Breakdown", "txtOne_KeyPress", ProcExit

        '</CsTrace>


        '<EhFooter>
        TxtLog "Exited txtOne_KeyPress"
        Exit Sub

txtOne_KeyPress_Err:
        ErrReport Err.Description, "LendingClient.frm_Breakdown.txtOne_KeyPress", Erl
        Resume Next
        '</EhFooter>
End Sub

Private Sub txtOne_LostFocus()
        '<EhHeader>
        On Error GoTo txtOne_LostFocus_Err
        TxtLog "Entered txtOne_LostFocus"
        '</EhHeader>


        '<CsTrace>

100     AxCsTrace "Project1", "frm_Breakdown", "txtOne_LostFocus", ProcEnter
        '</CsTrace>
102     Call Compute
        '<CsTrace>
104     AxCsTrace "Project1", "frm_Breakdown", "txtOne_LostFocus", ProcExit

        '</CsTrace>


        '<EhFooter>
        TxtLog "Exited txtOne_LostFocus"
        Exit Sub

txtOne_LostFocus_Err:
        ErrReport Err.Description, "LendingClient.frm_Breakdown.txtOne_LostFocus", Erl
        Resume Next
        '</EhFooter>
End Sub

Private Sub txtOneHundred_Change()
        '<EhHeader>
        On Error GoTo txtOneHundred_Change_Err
        TxtLog "Entered txtOneHundred_Change"
        '</EhHeader>


        '<CsTrace>

100     AxCsTrace "Project1", "frm_Breakdown", "txtOneHundred_Change", ProcEnter

        '</CsTrace>
        Dim total As Double

102     total = Val(txtOneHundred.Text) * Val(100)
104     txtTotalhundred.Text = Val(total)

        '<CsTrace>
106     AxCsTrace "Project1", "frm_Breakdown", "txtOneHundred_Change", ProcExit

        '</CsTrace>


        '<EhFooter>
        TxtLog "Exited txtOneHundred_Change"
        Exit Sub

txtOneHundred_Change_Err:
        ErrReport Err.Description, "LendingClient.frm_Breakdown.txtOneHundred_Change", Erl
        Resume Next
        '</EhFooter>
End Sub

Private Sub txtOneHundred_KeyPress(KeyAscii As Integer)
        '<EhHeader>
        On Error GoTo txtOneHundred_KeyPress_Err
        TxtLog "Entered txtOneHundred_KeyPress"
        '</EhHeader>


        '<CsTrace>
        Dim sCodeSMARTParams As String

100     sCodeSMARTParams = AxCsDumpParamValue("KeyAscii", KeyAscii)

102     AxCsTrace "Project1", "frm_Breakdown", "txtOneHundred_KeyPress (" & _
                sCodeSMARTParams & ")", ProcEnter
        '</CsTrace>

        Dim strvalid As String

104     strvalid = "0987654321"

106     If InStr(1, strvalid, Chr$(KeyAscii)) Then
  
108     ElseIf KeyAscii = 8 Then
110         KeyAscii = 8
112     ElseIf KeyAscii = 13 Then
114         txtFifty.SetFocus
    
        Else
116         KeyAscii = 0
        End If

        '<CsTrace>
118     AxCsTrace "Project1", "frm_Breakdown", "txtOneHundred_KeyPress", ProcExit

        '</CsTrace>


        '<EhFooter>
        TxtLog "Exited txtOneHundred_KeyPress"
        Exit Sub

txtOneHundred_KeyPress_Err:
        ErrReport Err.Description, "LendingClient.frm_Breakdown.txtOneHundred_KeyPress", Erl
        Resume Next
        '</EhFooter>
End Sub

Private Sub txtOneHundred_LostFocus()
        '<EhHeader>
        On Error GoTo txtOneHundred_LostFocus_Err
        TxtLog "Entered txtOneHundred_LostFocus"
        '</EhHeader>


        '<CsTrace>

100     AxCsTrace "Project1", "frm_Breakdown", "txtOneHundred_LostFocus", ProcEnter
        '</CsTrace>
102     Call Compute
        '<CsTrace>
104     AxCsTrace "Project1", "frm_Breakdown", "txtOneHundred_LostFocus", ProcExit

        '</CsTrace>


        '<EhFooter>
        TxtLog "Exited txtOneHundred_LostFocus"
        Exit Sub

txtOneHundred_LostFocus_Err:
        ErrReport Err.Description, "LendingClient.frm_Breakdown.txtOneHundred_LostFocus", Erl
        Resume Next
        '</EhFooter>
End Sub

Private Sub txtTen_Change()
        '<EhHeader>
        On Error GoTo txtTen_Change_Err
        TxtLog "Entered txtTen_Change"
        '</EhHeader>


        '<CsTrace>

100     AxCsTrace "Project1", "frm_Breakdown", "txtTen_Change", ProcEnter

        '</CsTrace>
        Dim total As Double

102     total = Val(txtTen.Text) * Val(10)
104     txtTotalten.Text = Val(total)
        '<CsTrace>
106     AxCsTrace "Project1", "frm_Breakdown", "txtTen_Change", ProcExit

        '</CsTrace>


        '<EhFooter>
        TxtLog "Exited txtTen_Change"
        Exit Sub

txtTen_Change_Err:
        ErrReport Err.Description, "LendingClient.frm_Breakdown.txtTen_Change", Erl
        Resume Next
        '</EhFooter>
End Sub

Private Sub txtTen_KeyPress(KeyAscii As Integer)
        '<EhHeader>
        On Error GoTo txtTen_KeyPress_Err
        TxtLog "Entered txtTen_KeyPress"
        '</EhHeader>


        '<CsTrace>
        Dim sCodeSMARTParams As String

100     sCodeSMARTParams = AxCsDumpParamValue("KeyAscii", KeyAscii)

102     AxCsTrace "Project1", "frm_Breakdown", "txtTen_KeyPress (" & sCodeSMARTParams & _
                ")", ProcEnter
        '</CsTrace>

        Dim strvalid As String

104     strvalid = "0987654321"

106     If InStr(1, strvalid, Chr$(KeyAscii)) Then
  
108     ElseIf KeyAscii = 8 Then
110         KeyAscii = 8
112     ElseIf KeyAscii = 13 Then
114         txtfive.SetFocus
    
        Else
116         KeyAscii = 0
        End If

        '<CsTrace>
118     AxCsTrace "Project1", "frm_Breakdown", "txtTen_KeyPress", ProcExit

        '</CsTrace>


        '<EhFooter>
        TxtLog "Exited txtTen_KeyPress"
        Exit Sub

txtTen_KeyPress_Err:
        ErrReport Err.Description, "LendingClient.frm_Breakdown.txtTen_KeyPress", Erl
        Resume Next
        '</EhFooter>
End Sub

Private Sub txtTen_LostFocus()
        '<EhHeader>
        On Error GoTo txtTen_LostFocus_Err
        TxtLog "Entered txtTen_LostFocus"
        '</EhHeader>


        '<CsTrace>

100     AxCsTrace "Project1", "frm_Breakdown", "txtTen_LostFocus", ProcEnter
        '</CsTrace>
102     Call Compute
        '<CsTrace>
104     AxCsTrace "Project1", "frm_Breakdown", "txtTen_LostFocus", ProcExit

        '</CsTrace>


        '<EhFooter>
        TxtLog "Exited txtTen_LostFocus"
        Exit Sub

txtTen_LostFocus_Err:
        ErrReport Err.Description, "LendingClient.frm_Breakdown.txtTen_LostFocus", Erl
        Resume Next
        '</EhFooter>
End Sub

Private Sub txtThousand_Change()
        '<EhHeader>
        On Error GoTo txtThousand_Change_Err
        TxtLog "Entered txtThousand_Change"
        '</EhHeader>


        '<CsTrace>

100     AxCsTrace "Project1", "frm_Breakdown", "txtThousand_Change", ProcEnter

        '</CsTrace>
        Dim total As Double

102     total = Val(txtThousand.Text) * Val(1000)
104     txtTotalthousand.Text = Val(total)

        '<CsTrace>
106     AxCsTrace "Project1", "frm_Breakdown", "txtThousand_Change", ProcExit

        '</CsTrace>


        '<EhFooter>
        TxtLog "Exited txtThousand_Change"
        Exit Sub

txtThousand_Change_Err:
        ErrReport Err.Description, "LendingClient.frm_Breakdown.txtThousand_Change", Erl
        Resume Next
        '</EhFooter>
End Sub

Private Sub txtThousand_KeyPress(KeyAscii As Integer)
        '<EhHeader>
        On Error GoTo txtThousand_KeyPress_Err
        TxtLog "Entered txtThousand_KeyPress"
        '</EhHeader>


        '<CsTrace>
        Dim sCodeSMARTParams As String

100     sCodeSMARTParams = AxCsDumpParamValue("KeyAscii", KeyAscii)

102     AxCsTrace "Project1", "frm_Breakdown", "txtThousand_KeyPress (" & _
                sCodeSMARTParams & ")", ProcEnter
        '</CsTrace>

        Dim strvalid As String

104     strvalid = "0987654321"

106     If InStr(1, strvalid, Chr$(KeyAscii)) Then
  
108     ElseIf KeyAscii = 8 Then
110         KeyAscii = 8
112     ElseIf KeyAscii = 13 Then
114         txtFiveHundred.SetFocus
    
        Else
116         KeyAscii = 0
        End If

        '<CsTrace>
118     AxCsTrace "Project1", "frm_Breakdown", "txtThousand_KeyPress", ProcExit

        '</CsTrace>


        '<EhFooter>
        TxtLog "Exited txtThousand_KeyPress"
        Exit Sub

txtThousand_KeyPress_Err:
        ErrReport Err.Description, "LendingClient.frm_Breakdown.txtThousand_KeyPress", Erl
        Resume Next
        '</EhFooter>
End Sub

Private Sub txtThousand_LostFocus()
        '<EhHeader>
        On Error GoTo txtThousand_LostFocus_Err
        TxtLog "Entered txtThousand_LostFocus"
        '</EhHeader>


        '<CsTrace>

100     AxCsTrace "Project1", "frm_Breakdown", "txtThousand_LostFocus", ProcEnter
        '</CsTrace>
102     Call Compute
        '<CsTrace>
104     AxCsTrace "Project1", "frm_Breakdown", "txtThousand_LostFocus", ProcExit

        '</CsTrace>


        '<EhFooter>
        TxtLog "Exited txtThousand_LostFocus"
        Exit Sub

txtThousand_LostFocus_Err:
        ErrReport Err.Description, "LendingClient.frm_Breakdown.txtThousand_LostFocus", Erl
        Resume Next
        '</EhFooter>
End Sub

Private Sub txtTwenty_Change()
        '<EhHeader>
        On Error GoTo txtTwenty_Change_Err
        TxtLog "Entered txtTwenty_Change"
        '</EhHeader>


        '<CsTrace>

100     AxCsTrace "Project1", "frm_Breakdown", "txtTwenty_Change", ProcEnter

        '</CsTrace>
        Dim total As Double

102     total = Val(txtTwenty.Text) * Val(20)
104     txtTotaltwenty.Text = Val(total)

        '<CsTrace>
106     AxCsTrace "Project1", "frm_Breakdown", "txtTwenty_Change", ProcExit

        '</CsTrace>


        '<EhFooter>
        TxtLog "Exited txtTwenty_Change"
        Exit Sub

txtTwenty_Change_Err:
        ErrReport Err.Description, "LendingClient.frm_Breakdown.txtTwenty_Change", Erl
        Resume Next
        '</EhFooter>
End Sub

Private Sub txtTwenty_KeyPress(KeyAscii As Integer)
        '<EhHeader>
        On Error GoTo txtTwenty_KeyPress_Err
        TxtLog "Entered txtTwenty_KeyPress"
        '</EhHeader>


        '<CsTrace>
        Dim sCodeSMARTParams As String

100     sCodeSMARTParams = AxCsDumpParamValue("KeyAscii", KeyAscii)

102     AxCsTrace "Project1", "frm_Breakdown", "txtTwenty_KeyPress (" & _
                sCodeSMARTParams & ")", ProcEnter
        '</CsTrace>

        Dim strvalid As String

104     strvalid = "0987654321"

106     If InStr(1, strvalid, Chr$(KeyAscii)) Then
  
108     ElseIf KeyAscii = 8 Then
110         KeyAscii = 8
112     ElseIf KeyAscii = 13 Then
114         txtTen.SetFocus
    
        Else
116         KeyAscii = 0
        End If

        '<CsTrace>
118     AxCsTrace "Project1", "frm_Breakdown", "txtTwenty_KeyPress", ProcExit

        '</CsTrace>


        '<EhFooter>
        TxtLog "Exited txtTwenty_KeyPress"
        Exit Sub

txtTwenty_KeyPress_Err:
        ErrReport Err.Description, "LendingClient.frm_Breakdown.txtTwenty_KeyPress", Erl
        Resume Next
        '</EhFooter>
End Sub

Private Sub txtTwenty_LostFocus()
        '<EhHeader>
        On Error GoTo txtTwenty_LostFocus_Err
        TxtLog "Entered txtTwenty_LostFocus"
        '</EhHeader>


        '<CsTrace>

100     AxCsTrace "Project1", "frm_Breakdown", "txtTwenty_LostFocus", ProcEnter
        '</CsTrace>
102     Call Compute
        '<CsTrace>
104     AxCsTrace "Project1", "frm_Breakdown", "txtTwenty_LostFocus", ProcExit

        '</CsTrace>


        '<EhFooter>
        TxtLog "Exited txtTwenty_LostFocus"
        Exit Sub

txtTwenty_LostFocus_Err:
        ErrReport Err.Description, "LendingClient.frm_Breakdown.txtTwenty_LostFocus", Erl
        Resume Next
        '</EhFooter>
End Sub

Private Sub txtTwoHundred_Change()
        '<EhHeader>
        On Error GoTo txtTwoHundred_Change_Err
        TxtLog "Entered txtTwoHundred_Change"
        '</EhHeader>


        '<CsTrace>

100     AxCsTrace "Project1", "frm_Breakdown", "txtTwoHundred_Change", ProcEnter

        '</CsTrace>
        Dim total As Double

102     total = Val(txtTwoHundred) * Val(200)
104     txtTotaltwohundred.Text = Val(total)
        '<CsTrace>
106     AxCsTrace "Project1", "frm_Breakdown", "txtTwoHundred_Change", ProcExit

        '</CsTrace>


        '<EhFooter>
        TxtLog "Exited txtTwoHundred_Change"
        Exit Sub

txtTwoHundred_Change_Err:
        ErrReport Err.Description, "LendingClient.frm_Breakdown.txtTwoHundred_Change", Erl
        Resume Next
        '</EhFooter>
End Sub

Private Sub txtTwoHundred_KeyPress(KeyAscii As Integer)
        '<EhHeader>
        On Error GoTo txtTwoHundred_KeyPress_Err
        TxtLog "Entered txtTwoHundred_KeyPress"
        '</EhHeader>


        '<CsTrace>
        Dim sCodeSMARTParams As String

100     sCodeSMARTParams = AxCsDumpParamValue("KeyAscii", KeyAscii)

102     AxCsTrace "Project1", "frm_Breakdown", "txtTwoHundred_KeyPress (" & _
                sCodeSMARTParams & ")", ProcEnter
        '</CsTrace>

        Dim strvalid As String

104     strvalid = "0987654321"

106     If InStr(1, strvalid, Chr$(KeyAscii)) Then
  
108     ElseIf KeyAscii = 8 Then
110         KeyAscii = 8
112     ElseIf KeyAscii = 13 Then
114         txtOneHundred.SetFocus
    
        Else
116         KeyAscii = 0
        End If

        '<CsTrace>
118     AxCsTrace "Project1", "frm_Breakdown", "txtTwoHundred_KeyPress", ProcExit

        '</CsTrace>


        '<EhFooter>
        TxtLog "Exited txtTwoHundred_KeyPress"
        Exit Sub

txtTwoHundred_KeyPress_Err:
        ErrReport Err.Description, "LendingClient.frm_Breakdown.txtTwoHundred_KeyPress", Erl
        Resume Next
        '</EhFooter>
End Sub

Private Sub txtTwoHundred_LostFocus()
        '<EhHeader>
        On Error GoTo txtTwoHundred_LostFocus_Err
        TxtLog "Entered txtTwoHundred_LostFocus"
        '</EhHeader>


        '<CsTrace>

100     AxCsTrace "Project1", "frm_Breakdown", "txtTwoHundred_LostFocus", ProcEnter
        '</CsTrace>
102     Call Compute
        '<CsTrace>
104     AxCsTrace "Project1", "frm_Breakdown", "txtTwoHundred_LostFocus", ProcExit

        '</CsTrace>


        '<EhFooter>
        TxtLog "Exited txtTwoHundred_LostFocus"
        Exit Sub

txtTwoHundred_LostFocus_Err:
        ErrReport Err.Description, "LendingClient.frm_Breakdown.txtTwoHundred_LostFocus", Erl
        Resume Next
        '</EhFooter>
End Sub
