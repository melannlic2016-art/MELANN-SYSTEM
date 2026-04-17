VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDatGrd.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frm_Adjustment 
   Caption         =   "frm_Adjustment"
   ClientHeight    =   7380
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   9930
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   ScaleHeight     =   7380
   ScaleWidth      =   9930
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame frm_Adjustment 
      Caption         =   "Adjustment"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   7215
      Left            =   120
      TabIndex        =   0
      Top             =   0
      Width           =   9495
      Begin VB.CommandButton btnClose 
         Caption         =   "&Close"
         Height          =   840
         Left            =   5280
         TabIndex        =   15
         Top             =   6120
         Width           =   2055
      End
      Begin VB.CommandButton btnAdd 
         Caption         =   "&Add"
         Height          =   720
         Left            =   360
         TabIndex        =   10
         Top             =   6240
         Width           =   1935
      End
      Begin VB.ComboBox cbAccount 
         Enabled         =   0   'False
         Height          =   315
         Left            =   1680
         Style           =   2  'Dropdown List
         TabIndex        =   9
         Top             =   4320
         Width           =   2415
      End
      Begin VB.TextBox txtParticular 
         Enabled         =   0   'False
         Height          =   495
         Left            =   1680
         TabIndex        =   8
         Top             =   5400
         Width           =   2415
      End
      Begin VB.TextBox txtAccountID 
         BackColor       =   &H0080FFFF&
         Enabled         =   0   'False
         Height          =   405
         Left            =   1680
         TabIndex        =   7
         Top             =   3840
         Width           =   1815
      End
      Begin VB.TextBox txtAmount 
         Alignment       =   1  'Right Justify
         Enabled         =   0   'False
         Height          =   495
         Left            =   1680
         TabIndex        =   6
         Top             =   4800
         Width           =   2415
      End
      Begin MSComCtl2.DTPicker DTPicker1 
         Height          =   375
         Left            =   1680
         TabIndex        =   5
         Top             =   3360
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   661
         _Version        =   393216
         Format          =   325451777
         CurrentDate     =   41892
      End
      Begin VB.Timer Timer1 
         Left            =   4320
         Top             =   3480
      End
      Begin MSDataGridLib.DataGrid DataGrid1 
         Height          =   2415
         Left            =   120
         TabIndex        =   3
         Top             =   840
         Width           =   9135
         _ExtentX        =   16113
         _ExtentY        =   4260
         _Version        =   393216
         HeadLines       =   1
         RowHeight       =   15
         BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ColumnCount     =   2
         BeginProperty Column00 
            DataField       =   ""
            Caption         =   ""
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1033
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column01 
            DataField       =   ""
            Caption         =   ""
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1033
               SubFormatType   =   0
            EndProperty
         EndProperty
         SplitCount      =   1
         BeginProperty Split0 
            BeginProperty Column00 
            EndProperty
            BeginProperty Column01 
            EndProperty
         EndProperty
      End
      Begin VB.TextBox txtSearch 
         Height          =   375
         Left            =   4680
         TabIndex        =   1
         Top             =   360
         Width           =   3975
      End
      Begin VB.Label lblParticular 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Particular   :"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   240
         TabIndex        =   14
         Top             =   5400
         Width           =   1305
      End
      Begin VB.Label lblAccount 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Account     :"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   240
         TabIndex        =   13
         Top             =   4320
         Width           =   1320
      End
      Begin VB.Label lblAmount 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Amount     :"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   240
         TabIndex        =   12
         Top             =   4800
         Width           =   1320
      End
      Begin VB.Label lblAccountID 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Account ID :"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   240
         TabIndex        =   11
         Top             =   3840
         Width           =   1350
      End
      Begin VB.Line Line1 
         X1              =   0
         X2              =   9480
         Y1              =   6000
         Y2              =   6000
      End
      Begin VB.Label lblDate 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Date          :"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   240
         TabIndex        =   4
         Top             =   3360
         Width           =   1320
      End
      Begin VB.Label lblSearchHere 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Search Here:"
         Height          =   195
         Left            =   3600
         TabIndex        =   2
         Top             =   480
         Width           =   945
      End
   End
   Begin VB.Label lblUser 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Height          =   195
      Left            =   9840
      TabIndex        =   16
      Top             =   3720
      Width           =   45
   End
End
Attribute VB_Name = "frm_Adjustment"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub btnAdd_Click()
        '<EhHeader>
        On Error GoTo btnAdd_Click_Err
        TxtLog "Entered btnAdd_Click"
        '</EhHeader>


100     If btnAdd.Caption = "&Add" Then
    
102         btnAdd.Caption = "&Update"
104         btnClose.Caption = "&Cancel"
106         DTPicker1.Enabled = True
108         txtAccountID.Enabled = True
110         txtAmount.Enabled = True
112         cbAccount.Enabled = True
114         txtParticular.Enabled = True
116         DataGrid1.EditActive = True
118         txtAmount.SetFocus
        Else

120         If MsgBox("Are you sure you want to Add this record?", vbQuestion + _
                    vbYesNo, "Webplus") = vbYes Then

122             If rsAdjustment.State = 1 Then rsAdjustment.Close
124             rsAdjustment.Open "Select * from tblAdjustment where AccountID = '" & _
                        txtAccountID.Text & "'"

126             If rsAdjustment.RecordCount = 0 Then

128                 With rsAdjustment
130                     .AddNew
132                     !AccountID = txtAccountID.Text
134                     !DateEncoded = DTPicker1.Value
136                     !AccountName = cbAccount.Text
138                     !Amount = txtAmount.Text
140                     !Particular = txtParticular.Text
142                     .Update
                    End With

144                 Unload Me
146                 Me.Show
                End If
            End If
        End If


        '<EhFooter>
        TxtLog "Exited btnAdd_Click"
        Exit Sub

btnAdd_Click_Err:
        ErrReport Err.Description, "LendingClient.frm_Adjustment.btnAdd_Click", Erl
        Resume Next
    '</EhFooter>
End Sub

Private Sub btnClose_Click()
        '<EhHeader>
        On Error GoTo btnClose_Click_Err
        TxtLog "Entered btnClose_Click"
        '</EhHeader>


100     If btnClose.Caption = "&Close" Then
102         Unload Me
        Else
104         btnClose.Caption = "&Close"
        End If


        '<EhFooter>
        TxtLog "Exited btnClose_Click"
        Exit Sub

btnClose_Click_Err:
        ErrReport Err.Description, "LendingClient.frm_Adjustment.btnClose_Click", Erl
        Resume Next
        '</EhFooter>
End Sub

Private Sub DataGrid1_Click()
        '<EhHeader>
        On Error GoTo DataGrid1_Click_Err
        TxtLog "Entered DataGrid1_Click"
        '</EhHeader>


100     If rsAdjustment.RecordCount = 0 Then
        Else
102         txtAccountID.Text = rsAdjustment!AccountID
104         txtAmount.Text = rsAdjustment!Amount
106         cbAccount.Text = rsAdjustment!AccountName
108         txtParticular.Text = rsAdjustment!Particular
        End If


        '<EhFooter>
        TxtLog "Exited DataGrid1_Click"
        Exit Sub

DataGrid1_Click_Err:
        ErrReport Err.Description, "LendingClient.frm_Adjustment.DataGrid1_Click", Erl
        Resume Next
        '</EhFooter>
End Sub

Private Sub Form_Load()
        '<EhHeader>
        On Error GoTo Form_Load_Err
        TxtLog "Entered Form_Load"
        '</EhHeader>


100     Call connect
102     Call Adjustment
104     Call Chart
106     Call Deposit

108     Set DataGrid1.DataSource = rsAdjustment

110     Call autoNumber
112     Call addItems


        '<EhFooter>
        TxtLog "Exited Form_Load"
        Exit Sub

Form_Load_Err:
        ErrReport Err.Description, "LendingClient.frm_Adjustment.Form_Load", Erl
        Resume Next
        '</EhFooter>
End Sub

Sub addItems()
        '<EhHeader>
        On Error GoTo addItems_Err
        TxtLog "Entered addItems"
        '</EhHeader>


100     If rsChart.State = 1 Then rsChart.Close
102     rsChart.Open _
                "Select distinct AccountName from tblChartOfAccounts  where Type = '" & _
                "Other Income" & "'"
104     cbAccount.Clear

106     If rsChart.RecordCount <> 0 Then

108         Do While Not rsChart.EOF
110             cbAccount.AddItem rsChart!AccountName
112             rsChart.MoveNext
            Loop

        End If


        '<EhFooter>
        TxtLog "Exited addItems"
        Exit Sub

addItems_Err:
        ErrReport Err.Description, "LendingClient.frm_Adjustment.addItems", Erl
        Resume Next
        '</EhFooter>
End Sub

Sub autoNumber()
        '<EhHeader>
        On Error GoTo autoNumber_Err
        TxtLog "Entered autoNumber"
        '</EhHeader>


100     If rsAdjustment.RecordCount = 0 Then
102         txtAccountID.Text = "A00001"
        Else
104         rsAdjustment.MoveLast
106         txtAccountID.Text = "A" & Format$(Right$(rsAdjustment!AccountID, 5) + 1, _
                    "00000")
        End If


        '<EhFooter>
        TxtLog "Exited autoNumber"
        Exit Sub

autoNumber_Err:
        ErrReport Err.Description, "LendingClient.frm_Adjustment.autoNumber", Erl
        Resume Next
        '</EhFooter>
End Sub

Private Sub Timer1_Timer()
    '<EhHeader>
    On Error Resume Next
    '</EhHeader>


    DTPicker1.Value = Date
    Timer1.Enabled = False
End Sub

