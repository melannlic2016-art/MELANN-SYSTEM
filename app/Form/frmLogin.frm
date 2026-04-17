VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmLogin 
   Appearance      =   0  'Flat
   AutoRedraw      =   -1  'True
   BackColor       =   &H00FFC0FF&
   Caption         =   "Login"
   ClientHeight    =   3990
   ClientLeft      =   7035
   ClientTop       =   3570
   ClientWidth     =   6840
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "MS Sans Serif"
      Size            =   12
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmLogin.frx":0000
   LinkTopic       =   "Form1"
   Picture         =   "frmLogin.frx":08CA
   ScaleHeight     =   3990
   ScaleWidth      =   6840
   StartUpPosition =   2  'CenterScreen
   Begin VB.Timer Timer1 
      Interval        =   1
      Left            =   7080
      Top             =   4080
   End
   Begin MSComCtl2.DTPicker DTPicker1 
      Height          =   375
      Left            =   5280
      TabIndex        =   8
      Top             =   4200
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   661
      _Version        =   393216
      Format          =   303235073
      CurrentDate     =   41886
   End
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   615
      Left            =   1800
      Top             =   4080
      Width           =   2775
      _ExtentX        =   4895
      _ExtentY        =   1085
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   8
      CursorOptions   =   0
      CacheSize       =   50
      MaxRecords      =   0
      BOFAction       =   0
      EOFAction       =   0
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=C:\Users\user\Desktop\New T\DB\JCashdb.mdb;Persist Security Info=False"
      OLEDBString     =   "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=C:\Users\user\Desktop\New T\DB\JCashdb.mdb;Persist Security Info=False"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   ""
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin VB.Frame frame1 
      BackColor       =   &H00FFC0C0&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3615
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   6615
      Begin VB.CommandButton btnClose 
         Caption         =   "&Close"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   3480
         TabIndex        =   6
         Top             =   2760
         Width           =   2175
      End
      Begin VB.CommandButton btnLogin 
         Caption         =   "&Login"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   360
         TabIndex        =   5
         Top             =   2760
         Width           =   2175
      End
      Begin VB.TextBox txtPassword 
         Alignment       =   2  'Center
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   555
         IMEMode         =   3  'DISABLE
         Left            =   2280
         PasswordChar    =   "*"
         TabIndex        =   2
         Top             =   1920
         Width           =   3375
      End
      Begin VB.TextBox txtUsername 
         Alignment       =   2  'Center
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   2280
         TabIndex        =   1
         Top             =   1080
         Width           =   3375
      End
      Begin VB.Label lblVersion 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Label4"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   17.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   435
         Left            =   1560
         TabIndex        =   10
         Top             =   600
         Width           =   1200
      End
      Begin VB.Label Label3 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "LENDING CORPPORATION"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0000C000&
         Height          =   435
         Left            =   1395
         TabIndex        =   7
         Top             =   120
         Width           =   3900
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Password   :"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   435
         Left            =   360
         TabIndex        =   4
         Top             =   1920
         Width           =   1800
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Username  :"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   435
         Left            =   360
         TabIndex        =   3
         Top             =   1080
         Width           =   1815
      End
      Begin VB.Image Image1 
         Height          =   18000
         Left            =   0
         Picture         =   "frmLogin.frx":2F80F
         Top             =   0
         Width           =   28800
      End
   End
   Begin VB.Label lblTime 
      Height          =   255
      Left            =   6960
      TabIndex        =   9
      Top             =   1680
      Width           =   375
   End
End
Attribute VB_Name = "frmLogin"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
'<CSCC>
'--------------------------------------------------------------------------------
'    Component  : frmLogin
'    Project    : Project1
'
'    Description: [type_description_here]
'
'    Modified   :
'--------------------------------------------------------------------------------
'</CSCC>

Private Sub btnClose_Click()

        '<EhHeader>
        On Error GoTo btnClose_Click_Err

        'TxtLog "Entered btnClose_Click"
        '</EhHeader>

100     Unload Me

        '<EhFooter>
        'TxtLog "Exited btnClose_Click"
        Exit Sub

btnClose_Click_Err:
        ErrReport Err.Description, _
            "LendingClientV2.frmLogin.btnClose_Click", _
            Erl

        Resume Next

        '</EhFooter>

End Sub

Private Sub btnLogin_Click()

        '<EhHeader>
        On Error GoTo btnLogin_Click_Err

        'TxtLog "Entered btnLogin_Click"
        '</EhHeader>
        Dim userlevel As String

100     If txtUsername.Text = "" Or txtPassword.Text = "" Then
102         MsgBox "Username or password is empty. Please fill all required.", vbInformation, "Webplus Lending Corporation"
104         txtUsername.Text = ""
106         txtPassword.Text = ""
108         txtUsername.SetFocus
        Else

110         If rsUser.State = 1 Then rsUser.Close
112         rsUser.Open "select * from tblUser where Username = '" & Trim$(txtUsername.Text) & "' and Password = '" & Trim$(txtPassword.Text) & "'"

114         If rsUser.recordCount <> 0 Then
116             userlevel = rsUser!userlevel
118             rsUser!Status = "Log-in"
120             rsUser.Update
122             MDIform1.lblUserName.Caption = txtUsername.Text
124             frm_ChangePassword.lblpassword.Caption = rsUser!Password

126             If userlevel = "User" Then
128                 MDIform1.users.Enabled = True 'False
                    MDIform1.File.Enabled = True 'False
                    MDIform1.Edit.Enabled = True ' False
                    MDIform1.payment.Enabled = False ' False
                    MDIform1.transaction.Enabled = True ' False
                    MDIform1.Inquiry.Enabled = True 'False
                    MDIform1.reports.Enabled = True  'False
                    MDIform1.Toolbar1.Visible = True 'False
                    MDIform1.Toolbar1.Buttons(3).Visible = False
                    MDIform1.Picture1.Visible = True 'False
                    frm_Customer.Visible = True
                    frm_Customer.btnAdd.Visible = True 'False
                    frm_Customer.btnEdit.Visible = True ' False
                    frm_Customer.btnReverse.Visible = True 'False
                    frm_Customer.btnClose.Visible = True 'False
                    'frm_Collectors.btnDelete.Visible = False
                    '130                 rsTrail.AddNew
                    '132                 rsTrail!userlevel = userlevel
                    '134                 rsTrail!UserName = Trim$(txtUsername.Text)
                    '136                 rsTrail!Activity = "Logged In"
                    '138                 rsTrail!Time = lblTime.Caption
                    '140                 rsTrail!Date = DTPicker1.Value
                    '142                 rsTrail!Status = "Log-in"
                    '144                 rsTrail.Update
146                 MDIform1.lblDate.Caption = DTPicker1.Value
148                 MDIform1.lblUserlevel.Caption = userlevel
                    'frm_Collectors.btnDelete.Visible = False
150                 Unload Me
152                 MDIform1.Show
154                 Load MDIform1
                Else
                    '156                 rsTrail.AddNew
                    '158                 rsTrail!userlevel = userlevel
                    '160                 rsTrail!UserName = Trim$(txtUsername.Text)
                    '162                 rsTrail!Activity = "Logged In"
                    '164                 rsTrail!Time = lblTime.Caption
                    '166                 rsTrail!Date = DTPicker1.Value
                    '168                 rsTrail!Status = "Log-in"
                    '170                 rsTrail.Update
172                 MDIform1.lblDate.Caption = DTPicker1.Value
174                 MDIform1.lblUserlevel.Caption = userlevel
176                 MDIform1.lblUserName.Caption = Trim$(txtUsername.Text)
                    'fm_Collectors.rbtnDelete.Visible = False
178                 Unload Me
180                 Load MDIform1
182                 MDIform1.Show
                End If

            Else
184             MsgBox "Invalid Username or password", vbInformation, "Webplus Lending Corporation"
186             txtUsername.Text = ""
188             txtPassword.Text = ""
190             txtUsername.SetFocus
            End If
        End If

        '<EhFooter>
        'TxtLog "Exited btnLogin_Click"
        Exit Sub

btnLogin_Click_Err:
        ErrReport Err.Description, "LendingClientV2.frmLogin.btnLogin_Click", Erl

        Resume Next

        '</EhFooter>

End Sub

Private Sub Form_Load()

        '<EhHeader>
        On Error GoTo Form_Load_Err

        'TxtLog "Entered Form_Load"
        '</EhHeader>

100     Call connect
102     Call User
104     'Call Trail
106     lblVersion = "Version: " & App.Major & "." & App.Minor & "." & App.Revision
        backupAll

        '<EhFooter>
        'TxtLog "Exited Form_Load"
        Exit Sub

Form_Load_Err:
        ErrReport Err.Description, "LendingClientV2.frmLogin.Form_Load", Erl

        Resume Next

        '</EhFooter>

End Sub

Private Sub Timer1_Timer()

    '<EhHeader>
    On Error Resume Next

    '</EhHeader>

    DTPicker1.Value = Date
    lblTime.Caption = Time
End Sub

Private Sub txtPassword_KeyPress(KeyAscii As Integer)

        '<EhHeader>
        On Error GoTo txtPassword_KeyPress_Err

        'TxtLog "Entered txtPassword_KeyPress"
        '</EhHeader>
100     If KeyAscii = 13 Then
102         btnLogin_Click
            'btnLogin.SetFocus
        End If

        '<EhFooter>
        'TxtLog "Exited txtPassword_KeyPress"
        Exit Sub

txtPassword_KeyPress_Err:
        ErrReport Err.Description, "LendingClientV2.frmLogin.txtPassword_KeyPress", Erl

        Resume Next

        '</EhFooter>

End Sub

Private Sub txtUsername_KeyPress(KeyAscii As Integer)

        '<EhHeader>
        On Error GoTo txtUsername_KeyPress_Err

        'TxtLog "Entered txtUsername_KeyPress"
        '</EhHeader>
100     If KeyAscii = 13 Then
102         txtPassword.SetFocus
        End If

        '<EhFooter>
        'TxtLog "Exited txtUsername_KeyPress"
        Exit Sub

txtUsername_KeyPress_Err:
        ErrReport Err.Description, "LendingClientV2.frmLogin.txtUsername_KeyPress", Erl

        Resume Next

        '</EhFooter>

End Sub
