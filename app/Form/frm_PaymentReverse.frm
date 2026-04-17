VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frm_PaymentReverse 
   Caption         =   "frmPaymentReverse"
   ClientHeight    =   10725
   ClientLeft      =   1425
   ClientTop       =   1620
   ClientWidth     =   20370
   LinkTopic       =   "Form1"
   ScaleHeight     =   10725
   ScaleWidth      =   20370
   StartUpPosition =   1  'CenterOwner
   WindowState     =   2  'Maximized
   Begin VB.Frame Frame1 
      Caption         =   "Payment Reverse Form"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   10335
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   20295
      Begin VB.TextBox txtFCollector 
         BackColor       =   &H0080FFFF&
         Enabled         =   0   'False
         Height          =   375
         Left            =   4680
         TabIndex        =   55
         Top             =   1200
         Width           =   2655
      End
      Begin VB.TextBox txtNewOR 
         BackColor       =   &H0080FFFF&
         Enabled         =   0   'False
         Height          =   375
         Left            =   6720
         TabIndex        =   52
         Top             =   720
         Width           =   2415
      End
      Begin VB.TextBox txtLoanID 
         BackColor       =   &H0080FFFF&
         Enabled         =   0   'False
         Height          =   375
         Left            =   4800
         TabIndex        =   47
         Top             =   1680
         Width           =   1575
      End
      Begin VB.TextBox txtSearch 
         Height          =   375
         Left            =   2280
         TabIndex        =   43
         Top             =   5160
         Width           =   3375
      End
      Begin MSDataGridLib.DataGrid DataGrid1 
         Height          =   3735
         Left            =   240
         TabIndex        =   42
         Top             =   5760
         Width           =   16335
         _ExtentX        =   28813
         _ExtentY        =   6588
         _Version        =   393216
         HeadLines       =   1
         RowHeight       =   15
         BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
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
      Begin VB.TextBox txtR 
         BackColor       =   &H0080FFFF&
         Enabled         =   0   'False
         Height          =   525
         Left            =   1800
         TabIndex        =   38
         Text            =   "OR"
         Top             =   570
         Width           =   615
      End
      Begin VB.Timer Timer1 
         Interval        =   1
         Left            =   7920
         Top             =   3000
      End
      Begin VB.TextBox txtTodayDate 
         BackColor       =   &H00C0FFFF&
         Enabled         =   0   'False
         Height          =   375
         Left            =   6840
         TabIndex        =   34
         Top             =   240
         Width           =   3255
      End
      Begin VB.CommandButton btnClose 
         Caption         =   "&Close"
         Height          =   615
         Left            =   2760
         TabIndex        =   32
         Top             =   9600
         Width           =   2055
      End
      Begin VB.CommandButton btnReverse 
         Caption         =   "&Reverse Payment"
         Height          =   615
         Left            =   120
         TabIndex        =   31
         Top             =   9600
         Width           =   2055
      End
      Begin VB.Frame Frame3 
         Caption         =   "Section"
         Height          =   2895
         Left            =   10680
         TabIndex        =   13
         Top             =   2760
         Width           =   6255
         Begin VB.TextBox txtDatePayment 
            BackColor       =   &H0080FFFF&
            Enabled         =   0   'False
            Height          =   375
            Left            =   2640
            TabIndex        =   48
            Top             =   2280
            Width           =   2775
         End
         Begin VB.TextBox txtNBalance 
            Alignment       =   1  'Right Justify
            BackColor       =   &H0080FFFF&
            Enabled         =   0   'False
            Height          =   375
            Left            =   2640
            TabIndex        =   16
            Text            =   "0"
            Top             =   1560
            Width           =   2775
         End
         Begin VB.TextBox txtAmountPaid 
            Alignment       =   1  'Right Justify
            BackColor       =   &H0080FFFF&
            Enabled         =   0   'False
            Height          =   375
            Left            =   2640
            TabIndex        =   15
            Text            =   "0"
            Top             =   960
            Width           =   2775
         End
         Begin VB.TextBox txtOutBalance 
            Alignment       =   1  'Right Justify
            BackColor       =   &H0080FFFF&
            Enabled         =   0   'False
            Height          =   375
            Left            =   2640
            TabIndex        =   14
            Text            =   "0"
            Top             =   240
            Width           =   2775
         End
         Begin VB.Label Label16 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Date Paid:"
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
            Left            =   120
            TabIndex        =   49
            Top             =   2280
            Width           =   1110
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "Outstanding Balance  :"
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
            Left            =   120
            TabIndex        =   19
            Top             =   240
            Width           =   2415
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "Amount paid                 :"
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
            Left            =   120
            TabIndex        =   18
            Top             =   960
            Width           =   2430
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Total Balance               :"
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
            Left            =   120
            TabIndex        =   17
            Top             =   1560
            Width           =   2415
         End
         Begin VB.Line Line5 
            X1              =   2520
            X2              =   5400
            Y1              =   2040
            Y2              =   2040
         End
         Begin VB.Line Line4 
            X1              =   2520
            X2              =   5400
            Y1              =   1440
            Y2              =   1440
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "Balance Info"
         Height          =   2295
         Left            =   10680
         TabIndex        =   9
         Top             =   360
         Width           =   5895
         Begin VB.TextBox txtTotaltBalance 
            Alignment       =   1  'Right Justify
            BackColor       =   &H0080FFFF&
            Enabled         =   0   'False
            Height          =   375
            Left            =   2040
            TabIndex        =   12
            Text            =   "0"
            Top             =   1320
            Width           =   3735
         End
         Begin VB.TextBox txtPaymentmade 
            Alignment       =   1  'Right Justify
            BackColor       =   &H0080FFFF&
            Enabled         =   0   'False
            Height          =   375
            Left            =   2040
            TabIndex        =   11
            Text            =   "0"
            Top             =   720
            Width           =   3735
         End
         Begin VB.TextBox txtTotaltAmortization 
            Alignment       =   1  'Right Justify
            BackColor       =   &H0080FFFF&
            Enabled         =   0   'False
            Height          =   375
            Left            =   2040
            TabIndex        =   10
            Text            =   "0"
            Top             =   240
            Width           =   3735
         End
         Begin VB.Label Label14 
            AutoSize        =   -1  'True
            Caption         =   "Total Balance     :"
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
            Left            =   120
            TabIndex        =   30
            Top             =   1320
            Width           =   1815
         End
         Begin VB.Label Label13 
            AutoSize        =   -1  'True
            Caption         =   "Payment              :"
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
            Left            =   120
            TabIndex        =   29
            Top             =   720
            Width           =   1830
         End
         Begin VB.Label Label12 
            AutoSize        =   -1  'True
            Caption         =   "Balance               :"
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
            Left            =   120
            TabIndex        =   28
            Top             =   240
            Width           =   1830
         End
         Begin VB.Line Line3 
            X1              =   1800
            X2              =   5760
            Y1              =   1920
            Y2              =   1920
         End
         Begin VB.Line Line2 
            X1              =   1800
            X2              =   5760
            Y1              =   1800
            Y2              =   1800
         End
         Begin VB.Line Line1 
            X1              =   0
            X2              =   5760
            Y1              =   1200
            Y2              =   1200
         End
      End
      Begin VB.TextBox txtMaturity 
         BackColor       =   &H0080FFFF&
         Enabled         =   0   'False
         Height          =   375
         Left            =   1800
         TabIndex        =   8
         Top             =   4080
         Width           =   2775
      End
      Begin VB.TextBox txtDateRelease 
         BackColor       =   &H0080FFFF&
         Enabled         =   0   'False
         Height          =   375
         Left            =   1800
         TabIndex        =   7
         Top             =   3600
         Width           =   2775
      End
      Begin VB.TextBox txtAmortization 
         Alignment       =   1  'Right Justify
         BackColor       =   &H0080FFFF&
         Enabled         =   0   'False
         Height          =   375
         Left            =   1800
         TabIndex        =   6
         Text            =   "0"
         Top             =   3120
         Width           =   2415
      End
      Begin VB.TextBox txtPrincipal 
         Alignment       =   1  'Right Justify
         BackColor       =   &H0080FFFF&
         Enabled         =   0   'False
         Height          =   375
         Left            =   1800
         TabIndex        =   5
         Text            =   "0"
         Top             =   2640
         Width           =   2415
      End
      Begin VB.TextBox txtCustomer 
         BackColor       =   &H0080FFFF&
         Enabled         =   0   'False
         Height          =   375
         Left            =   1800
         TabIndex        =   4
         Top             =   2160
         Width           =   3015
      End
      Begin VB.TextBox txtCode 
         BackColor       =   &H0080FFFF&
         Enabled         =   0   'False
         Height          =   375
         Left            =   1800
         TabIndex        =   3
         Top             =   1680
         Width           =   1935
      End
      Begin VB.TextBox txtCollector 
         BackColor       =   &H0080FFFF&
         Enabled         =   0   'False
         Height          =   375
         Left            =   1800
         TabIndex        =   2
         Top             =   1200
         Width           =   2655
      End
      Begin VB.TextBox txtOR 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   525
         Left            =   2400
         TabIndex        =   1
         Top             =   570
         Width           =   1815
      End
      Begin VB.Label lblTotalBalance 
         Caption         =   "o"
         Height          =   255
         Left            =   8760
         TabIndex        =   61
         Top             =   2160
         Visible         =   0   'False
         Width           =   975
      End
      Begin VB.Label lblPaOR 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "lblPaOR"
         Height          =   195
         Left            =   5760
         TabIndex        =   60
         Top             =   3720
         Visible         =   0   'False
         Width           =   585
      End
      Begin VB.Label terwe 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "*"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   300
         Left            =   4320
         TabIndex        =   59
         Top             =   840
         Width           =   90
      End
      Begin VB.Label lblLabel18 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "SEARCH USING CUSTOMER, LOANID OR DATE"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   5880
         TabIndex        =   58
         Top             =   5160
         Width           =   4485
      End
      Begin VB.Label lblCount 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "count"
         Height          =   195
         Left            =   5400
         TabIndex        =   57
         Top             =   2880
         Visible         =   0   'False
         Width           =   405
      End
      Begin VB.Label lblCollectorCode 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Height          =   195
         Left            =   10080
         TabIndex        =   56
         Top             =   1080
         Visible         =   0   'False
         Width           =   45
      End
      Begin VB.Label lblTotalPayment 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Label17"
         Height          =   195
         Left            =   16680
         TabIndex        =   54
         Top             =   1560
         Visible         =   0   'False
         Width           =   570
      End
      Begin VB.Label lblLabel17 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "New ORNumber  :"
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
         Left            =   4560
         TabIndex        =   53
         Top             =   720
         Width           =   1905
      End
      Begin VB.Label lbl 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "*"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   300
         Left            =   1080
         TabIndex        =   51
         Top             =   360
         Width           =   90
      End
      Begin VB.Label lblNoteOR 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Note: OR Number must be typed by numbers only"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   1320
         TabIndex        =   50
         Top             =   360
         Width           =   4410
      End
      Begin VB.Label lblLoanID 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "LoanID:"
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
         Left            =   3840
         TabIndex        =   46
         Top             =   1680
         Width           =   855
      End
      Begin VB.Label lblSearchHere 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Search Here      :"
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
         Left            =   480
         TabIndex        =   44
         Top             =   5160
         Width           =   1770
      End
      Begin VB.Label Label15 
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
         Left            =   6120
         TabIndex        =   33
         Top             =   240
         Width           =   585
      End
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         Caption         =   "Maturity          :"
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
         Left            =   240
         TabIndex        =   27
         Top             =   4080
         Width           =   1500
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "Date Release:"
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
         Left            =   240
         TabIndex        =   26
         Top             =   3600
         Width           =   1530
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         Caption         =   "Amortization  :"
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
         Left            =   240
         TabIndex        =   25
         Top             =   3120
         Width           =   1515
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         Caption         =   "Principal         :"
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
         Left            =   240
         TabIndex        =   24
         Top             =   2640
         Width           =   1485
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         Caption         =   "Customer       :"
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
         Left            =   240
         TabIndex        =   23
         Top             =   2160
         Width           =   1515
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Code               :"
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
         Left            =   240
         TabIndex        =   22
         Top             =   1680
         Width           =   1530
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Collector         : "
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
         Left            =   240
         TabIndex        =   21
         Top             =   1200
         Width           =   1590
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "OR Number   : "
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
         Left            =   240
         TabIndex        =   20
         Top             =   720
         Width           =   1560
      End
   End
   Begin VB.Label lblStatus 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   " "
      Height          =   195
      Left            =   12840
      TabIndex        =   45
      Top             =   6840
      Width           =   45
   End
   Begin VB.Label lblPaymentMade 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Height          =   195
      Left            =   11400
      TabIndex        =   41
      Top             =   1800
      Width           =   45
   End
   Begin VB.Label lblminus 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "-"
      Height          =   195
      Left            =   11400
      TabIndex        =   40
      Top             =   4800
      Width           =   45
   End
   Begin VB.Label lblOR 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Height          =   195
      Left            =   11280
      TabIndex        =   39
      Top             =   5280
      Width           =   45
   End
   Begin VB.Label lblTime 
      Height          =   135
      Left            =   20280
      TabIndex        =   37
      Top             =   4920
      Width           =   255
   End
   Begin VB.Label lblUserlevel 
      AutoSize        =   -1  'True
      Height          =   195
      Left            =   12840
      TabIndex        =   36
      Top             =   4320
      Width           =   45
   End
   Begin VB.Label lblUser 
      AutoSize        =   -1  'True
      Caption         =   "Label16"
      Height          =   195
      Left            =   20280
      TabIndex        =   35
      Top             =   3120
      Width           =   570
   End
End
Attribute VB_Name = "frm_PaymentReverse"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
'<CSCC>
'--------------------------------------------------------------------------------
'    Component  : frm_PaymentReverse
'    Project    : Project1
'
'    Description: [This Module will reverse the existing payment of the customer.]
'
'    Modified   :
'--------------------------------------------------------------------------------
'</CSCC>

Sub autoNumber()

        '<EhHeader>
        On Error GoTo autoNumber_Err

        'TxtLog "Entered autoNumber"
        '</EhHeader>

100     Call payment1

102     If rsPayment1.State = 1 Then _
            rsPayment1.Close
104     rsPayment1.Open _
            "Select Max(ID) from tblPayment"
106     txtNewOR.Text = rsPayment1(0)

108     If txtNewOR.Text = "" Then
110         txtNewOR.Text = ""
112         btnReverse.Enabled = False
        Else

            Dim newOR As Double

114         newOR = rsPayment1(0) + 1
116         txtNewOR.Text = newOR
        End If

        '<EhFooter>
        'TxtLog "Exited autoNumber"
        Exit Sub

autoNumber_Err:
        ErrReport Err.Description, _
            "LendingClientV2.frm_PaymentReverse.autoNumber", _
            Erl

        Resume Next

        '</EhFooter>

End Sub
'
'Sub setgrid2()
'
'        '<EhHeader>
'        On Error GoTo setgrid2_Err
'
'        'TxtLog "Entered setgrid2"
'        '</EhHeader>
'100     If rsPayment.State = 1 Then rsPayment.Close
'102     rsPayment.Open "Select TOP 1 * from tblPayment Order By ID desc"
'104     Set DataGrid1.DataSource = rsPayment
'106     DataGrid1.Width = Me.Width - 800
'108     DataGrid1.Columns(0).Width = 0
'110     DataGrid1.Columns(1).Width = 1000
'112     DataGrid1.Columns(3).Width = 900
'114     DataGrid1.Columns(4).Width = 900
'116     DataGrid1.Columns(6).Width = 1200
'118     DataGrid1.Columns(7).Width = 1000
'120     DataGrid1.Columns(8).Width = 1000
'122     DataGrid1.Columns(9).Width = 1100
'124     DataGrid1.Columns(10).Width = 1100
'126     DataGrid1.Columns(12).Width = 1100
'128     DataGrid1.Columns(15).Width = 1100
'
'        '<EhFooter>
'        'TxtLog "Exited setgrid2"
'        Exit Sub
'
'setgrid2_Err:
'        ErrReport Err.Description, "LendingClientV2.frm_PaymentReverse.setgrid2", Erl
'
'        Resume Next
'
'        '</EhFooter>
'
'End Sub

'by BenJun 03-11-2015 10:00PM
'mao neh ang mo subract sa tblCOll_data!COlletion and tblColl_Data!YTDCollection
Public Sub Subtract_Coll(x As Double)

        '<EhHeader>
        On Error GoTo Subtract_Coll_Err

        'TxtLog "Entered Subtract_Coll"
        '</EhHeader>
100     If rsCollData2.State = 1 Then _
            rsCollData2.Close
102     rsCollData2.Open _
            "Select * from tblColl_Data where Code = " _
            & x & ""

104     If rsCollData2.RecordCount = 0 Then
        Else
106         rsCollData2!Collection = Val( _
                rsCollData2!Collection) - Val( _
                txtAmountPaid.Text)
108         rsCollData2!YTDCollection = Val( _
                rsCollData2!YTDCollection) - _
                Val(txtAmountPaid.Text)
110         rsCollData2.Update
        End If

        '<EhFooter>
        'TxtLog "Exited Subtract_Coll"
        Exit Sub

Subtract_Coll_Err:
        ErrReport Err.Description, _
            "LendingClientV2.frm_PaymentReverse.Subtract_Coll", _
            Erl

        Resume Next

        '</EhFooter>

End Sub

Private Sub btnClose_Click()

        '<EhHeader>
        On Error GoTo btnClose_Click_Err

        'TxtLog "Entered btnClose_Click"
        '</EhHeader>
100     If btnClose.Caption = "&Close" Then
102         Unload Me
        Else
104         txtSearch.Enabled = True
106         txtOR.Enabled = False
108         btnClose.Caption = "&Close"
110         btnReverse.Caption = _
                "&Reverse Payment"
112         txtOR.Text = ""
114         txtCollector.Text = ""
116         txtFCollector.Text = ""
118         txtCode.Text = ""
120         txtCustomer.Text = ""
122         txtPrincipal.Text = "0"
124         txtAmortization.Text = "0"
126         txtDateRelease.Text = ""
128         txtMaturity.Text = ""
130         txtLoanID.Text = ""
132         txtTotaltAmortization.Text = "0"
134         txtPaymentmade.Text = "0"
136         txtTotaltBalance.Text = "0"
138         txtOutBalance.Text = "0"
140         txtAmountPaid.Text = "0"
142         txtNBalance.Text = "0"
144         txtDatePayment.Text = ""
            '146         If rsPayment.State = 1 Then rsPayment.Close
            '148         rsPayment.Open "Select TOP 1 * from tblPayment Order By ID desc"
            '150         Set DataGrid1.DataSource = rsPayment
            '152         DataGrid1.Width = Me.Width
            '154         DataGrid1.Columns(0).Width = 0
            '156         DataGrid1.Columns(1).Width = 1100
            '158         DataGrid1.Columns(3).Width = 900
            '160         DataGrid1.Columns(4).Width = 900
            '162         DataGrid1.Columns(6).Width = 1200
            '164         DataGrid1.Columns(7).Width = 1000
            '166         DataGrid1.Columns(8).Width = 1000
            '168         DataGrid1.Columns(9).Width = 1100
            '170         DataGrid1.Columns(10).Width = 1100
            '172         DataGrid1.Columns(12).Width = 1100
            '174         DataGrid1.Columns(15).Width = 1100
        End If

        '<EhFooter>
        'TxtLog "Exited btnClose_Click"
        Exit Sub

btnClose_Click_Err:
        ErrReport Err.Description, _
            "LendingClientV2.frm_PaymentReverse.btnClose_Click", _
            Erl

        Resume Next

        '</EhFooter>

End Sub

Private Sub btnReverse_Click()

        '<EhHeader>
        On Error GoTo btnReverse_Click_Err

        '</EhHeader>
        Dim LoanID      As Long

        'Begin: benjack 3-1-15
        Dim txtcode_ben As String

100     txtcode_ben = txtCode.Text
        'End: benjack 3-1-15
102     LoanID = 0
104     txtSearch.Enabled = False

        'Set DataGrid1.DataSource = rsPayment
        'Call setgrid2
106     If btnReverse.Caption = _
            "&Reverse Payment" Then
108         btnReverse.Caption = "&Update"
110         btnClose.Caption = " &Cancel"
112         txtOR.Enabled = True
114         txtOR.SetFocus
116     ElseIf txtcode_ben = "" Then ' check if blank ID
118         MsgBox _
                "Press enter key first before you can click the update button"
120         txtOR.SetFocus
122     ElseIf btnReverse.Caption = "&Update" _
            Then ' save

            'get the loanID base on payment ID
124         If rsPayment.State = 1 Then _
                rsPayment.Close
126         rsPayment.Open _
                "Select * from tblPayment where ID = " _
                & txtOR & _
                " and (Status = 'Good' or Status = 'Full Paid')"

            Dim LoanIdToBeCheckedTypeOfLoan As _
                Long

            'LoanID to be Check later if Highest and check type if regular or emergency
128         LoanIdToBeCheckedTypeOfLoan = _
                rsPayment!LoanID

            'check number of good loans and type
130         If rsLoan1.State = 1 Then _
                rsLoan1.Close
132         rsLoan1.Open _
                "Select * from tblLoan where code = " _
                & txtCode.Text & _
                " and (Status = 'Good') Order By LoanID desc"

            ' more than 1 loans possible with regular and emergency
134         If rsLoan1.RecordCount > 0 Then

                'if more than 1 loan possible with emergency loan then check loan type by looping
                Dim Index As Integer

136             Index = 1
138             rsLoan1.MoveFirst

                Dim GoodLoan As Long 'hold loanid

140             For Index = 1 To _
                    rsLoan1.RecordCount

                    'get loan type
142                 Select Case rsLoan1!Loantype

                        Case 1  'regular

                            'check if payment  is from active REGULAR loan or active Emergency loan by comparing allowed LoanID Active to LoanIdToBeCheckedTypeOfLoan
                            'Get highest Loan ID Allowed to be reversed
144                         If rsLoan.State = 1 _
                                Then _
                                rsLoan.Close
146                         rsLoan.Open _
                                "Select max(LoanID) from tblLoan where code = " _
                                & txtCode.Text _
                                & _
                                " and (Status = 'Good') and Loantype <>2"

                            Dim _
                                AllowedLoanIDReversed _
                                As Long

148                         AllowedLoanIDReversed _
                                = rsLoan(0)

                            'compare if same as Allowed Loan ID or Active Loan
                            Dim _
                                YesAllowedCounterReverse _
                                As Boolean

150                         If _
                                AllowedLoanIDReversed _
                                = _
                                LoanIdToBeCheckedTypeOfLoan _
                                Then
                                'marker Yes for reversing
152                             YesAllowedCounterReverse _
                                    = True
154                             GoodLoan = _
                                    AllowedLoanIDReversed
                            End If

156                     Case 3  ' recon

                            'check if payment  is from active REGULAR loan or active Emergency loan by comparing allowed LoanID Active to LoanIdToBeCheckedTypeOfLoan
                            'Get highest Loan ID Allowed to be reversed
158                         If rsLoan.State = 1 _
                                Then _
                                rsLoan.Close
160                         rsLoan.Open _
                                "Select max(LoanID) from tblLoan where code = " _
                                & txtCode.Text _
                                & _
                                " and (Status = 'Good') and Loantype <>2"
162                         AllowedLoanIDReversed _
                                = rsLoan(0)

                            'compare if same as Allowed Loan ID or Active Loan
164                         If _
                                AllowedLoanIDReversed _
                                = _
                                LoanIdToBeCheckedTypeOfLoan _
                                Then
                                'marker Yes for reversing
166                             YesAllowedCounterReverse _
                                    = True
168                             GoodLoan = _
                                    AllowedLoanIDReversed
                            End If

170                     Case 4 '  new

                            'check if payment  is from active REGULAR loan or active Emergency loan by comparing allowed LoanID Active to LoanIdToBeCheckedTypeOfLoan
                            'Get highest Loan ID Allowed to be reversed
172                         If rsLoan.State = 1 _
                                Then _
                                rsLoan.Close
174                         rsLoan.Open _
                                "Select max(LoanID) from tblLoan where code = " _
                                & txtCode.Text _
                                & _
                                " and (Status = 'Good') and Loantype <>2"
176                         AllowedLoanIDReversed _
                                = rsLoan(0)

                            'compare if same as Allowed Loan ID or Active Loan
178                         If _
                                AllowedLoanIDReversed _
                                = _
                                LoanIdToBeCheckedTypeOfLoan _
                                Then
                                'marker Yes for reversing
180                             YesAllowedCounterReverse _
                                    = True
182                             GoodLoan = _
                                    AllowedLoanIDReversed
                            End If

184                     Case 2 'emergency

                            'MsgBox "FOR CLARIFICATION THIS IS EMERGENCY LOAN PAYMENT"
                            'Get highest Loan ID Allowed to be reversed
186                         If rsLoan.State = 1 _
                                Then _
                                rsLoan.Close
188                         rsLoan.Open _
                                "Select max(LoanID) from tblLoan where code = " _
                                & txtCode.Text _
                                & _
                                " and (Status = 'Good') and Loantype = 2"
190                         AllowedLoanIDReversed _
                                = rsLoan(0)

                            'compare if same as Allowed Loan ID or Active Loan
192                         If _
                                AllowedLoanIDReversed _
                                = _
                                LoanIdToBeCheckedTypeOfLoan _
                                Then
194                             YesAllowedCounterReverse _
                                    = True
196                             GoodLoan = _
                                    AllowedLoanIDReversed
                            End If

                    End Select

198                 rsLoan1.MoveNext
                Next

                '---------------------------------------------------------------------------------
200         ElseIf rsLoan1.RecordCount = 1 Then

202             If rsLoan1!LoanID <> "" Then
204                 GoodLoan = rsLoan!LoanID
206                 YesAllowedCounterReverse = _
                        True
                Else
                    'GoodLoan = rsLoan1!LoanID
                End If

208         ElseIf rsLoan1.RecordCount = 0 Then

                ' no Good loan all fullpaid
210             If rsPayment.State = 1 Then _
                    rsPayment.Close
212             rsPayment.Open _
                    "Select * from tblPayment where ID = " _
                    & lblOR.Caption & _
                    " and (Status = 'Good' or Status = 'Full Paid')"
214             GoodLoan = rsPayment!LoanID
                'changes add for all fullpaid no good loan or active loan
                'for testing
216             YesAllowedCounterReverse = True
            End If

            ' 'Check value of txtCode if valid
218         If txtCode.Text = "" Then
220             MsgBox "No record found.", _
                    vbInformation, _
                    "Webplus Lending Corporation"

222             If rsPayment.State = 1 Then _
                    rsPayment.Close
224             rsPayment.Open _
                    "Select * from tblPayment Order By ID desc"
226             Set DataGrid1.DataSource = _
                    rsPayment
228             txtCode.Text = ""
                'pero what if wala sya past na loan?
230         ElseIf txtCode.Text = "Over" Then
232             MsgBox _
                    "Invalid transaction for reversing OR number"
234         ElseIf (YesAllowedCounterReverse = _
                False) Then
236             MsgBox _
                    "This payment is not of the customer's current/active loan. Please recheck."
238         ElseIf (YesAllowedCounterReverse = _
                True) Then

240             If MsgBox( _
                    "Are you sure you want to Reverse this Payment for this customer?", _
                    vbQuestion + vbYesNo, _
                    "Lending Corporation") = _
                    vbYes Then
242                 If rsPayment.State = 1 Then _
                        rsPayment.Close
244                 rsPayment.Open _
                        "Select * from tblPayment where ID = " _
                        & lblPaOR.Caption & " "
246                 LoanID = rsPayment!LoanID

248                 If rsPayment.RecordCount <> _
                        0 Then
250                     If rsPayment!Status = _
                            "Full Paid" Then

252                         With rsPayment
254                             !Status = _
                                    "Reversed"
256                             Call autoNumber
258                             .AddNew
260                             !ID = _
                                    txtNewOR.Text
262                             !LoanID = _
                                    txtLoanID.Text
264                             !Date = _
                                    txtTodayDate.Text
266                             !Collector = _
                                    txtCollector.Text
268                             !code = _
                                    txtCode.Text
270                             !Customer = _
                                    txtCustomer.Text
272                             !Principal = _
                                    txtPrincipal.Text
274                             !DateRelease = _
                                    txtDateRelease.Text

276                             If _
                                    txtMaturity.Text _
                                    = "" Then
                                    '!Maturity = " "
                                Else
278                                 !Maturity = _
                                        txtMaturity.Text _
                                        ' make condition for emergency l;oan
                                End If

                                '!Maturity = txtMaturity.Text
280                             !Amortization = _
                                    txtTotaltAmortization.Text
282                             !paymentsMade = _
                                    txtPaymentmade.Text
284                             !TotalBalance = _
                                    txtTotaltBalance.Text
286                             !NewBalance = _
                                    Val( _
                                    lblTotalBalance.Caption)
288                             !TotalPayment = _
                                    Val( _
                                    lblTotalPayment.Caption) _
                                    - Val( _
                                    txtAmountPaid.Text)
290                             !DateEncoded = _
                                    txtTodayDate.Text
                                '!Over = "0"
292                             !CollectorFname _
                                    = _
                                    txtFCollector.Text
294                             !CollectorCode _
                                    = _
                                    lblCollectorCode.Caption
296                             !Status = _
                                    "Reversing"
298                             !User = _
                                    lblUser.Caption
300                             .Update
                            End With

                            'by benJun 3-11-2015 10:28 PM
                            'call subtract_Coll to excute sa pag minus sa tblCOll_Data collection ug YTD collection kung rspayment!status kay Good
302                         Call Subtract_Coll( _
                                rsPayment!CollectorCode)
304                     ElseIf rsPayment!Status _
                            = "Good" Then

306                         With rsPayment
                                'test = lblPaOR.Caption
308                             !Status = _
                                    "Reversed"
310                             Call autoNumber
312                             .AddNew ' NEW OR payment TO REVERSE ORIGINAL PAYMENT
314                             !ID = _
                                    txtNewOR.Text
316                             !LoanID = _
                                    txtLoanID.Text
318                             !Date = _
                                    txtTodayDate.Text
320                             !Collector = _
                                    txtCollector.Text
322                             !code = _
                                    txtCode.Text
324                             !Customer = _
                                    txtCustomer.Text
326                             !Principal = _
                                    txtPrincipal.Text
328                             !DateRelease = _
                                    txtDateRelease.Text

330                             If _
                                    txtMaturity.Text _
                                    = "" Then
                                    '!Maturity = " "
                                Else
332                                 !Maturity = _
                                        txtMaturity.Text _
                                        ' make condition for emergency l;oan
                                End If

334                             !Amortization = _
                                    txtTotaltAmortization.Text
336                             !paymentsMade = _
                                    txtPaymentmade.Text
338                             !TotalBalance = _
                                    txtTotaltBalance.Text
340                             !NewBalance = _
                                    Val( _
                                    txtTotaltBalance.Text)
342                             !TotalPayment = _
                                    Val( _
                                    lblTotalPayment.Caption) _
                                    - Val( _
                                    txtAmountPaid.Text)
344                             !DateEncoded = _
                                    txtTodayDate.Text
                                '!Over = "0"
346                             !CollectorFname _
                                    = _
                                    txtFCollector.Text
348                             !CollectorCode _
                                    = _
                                    lblCollectorCode.Caption
350                             !Status = _
                                    "Reversing"
352                             !User = _
                                    lblUser.Caption
354                             .Update
                            End With

                            'by benJun 3-11-2015 10:28 PM
                            'call subtract_Coll to excute sa pag minus sa tblCOll_Data collection ug YTD collection kung rspayment!status kay Full Paid
356                         Call Subtract_Coll( _
                                rsPayment!CollectorCode)
                        End If

358                     If rsLoan.State = 1 _
                            Then rsLoan.Close
360                     rsLoan.Open _
                            "Select * from tblLoan where LoanID = " _
                            & txtLoanID.Text & _
                            ""
362                     rsLoan!TotalAmortization _
                            = _
                            rsPayment!NewBalance
364                     rsLoan!Status = "Good"
366                     rsLoan!TotalPayment = _
                            Val( _
                            lblTotalPayment.Caption) _
                            - Val( _
                            txtAmountPaid.Text)
368                     rsLoan.Update

370                     If rsCustomer.State = 1 _
                            Then _
                            rsCustomer.Close
372                     rsCustomer.Open _
                            "Select * from tblCustomer where Code = " _
                            & txtCode.Text & ""

374                     Select Case _
                            rsLoan!Loantype

                            Case 1 Or 3 Or 4
376                             rsCustomer!Balance _
                                    = _
                                    rsPayment!NewBalance

378                         Case 2
380                             rsCustomer!EMERGENCYBalance _
                                    = _
                                    rsPayment!NewBalance
                        End Select

382                     rsCustomer.Update

384                     If rsPayment.State = 1 _
                            Then rsPayment.Close
386                     rsPayment.Open _
                            "Select * from tblPayment where LoanID = " _
                            & txtLoanID.Text & _
                            " and Status = 'Full Paid' "

                        ' if fully paid update last payment from fully paid status to good
388                     If _
                            rsPayment.RecordCount _
                            <> 0 Then
390                         rsPayment!Status = _
                                "Good"
392                         rsPayment.Update
                        End If

394                     MsgBox _
                            "Record Successfully Reversed", _
                            vbInformation, _
                            "Webplus Lending Corporation"
                        'TODO: fix auditpayment
                        ' Call auditPayment(LoanID)
396                     frm_PaymentReverse.lblUser.Caption _
                            = _
                            MDIform1.lblusername.Caption
398                     Unload Me
400                     Load Me
402                     Me.Show
                    End If

                    'TODO: fix later auditpayments
                    'Call auditPayment(LoanID)
404                 txtSearch.Enabled = True
                End If
            End If
        End If

        'Call setgrid2
        '<EhFooter>
        Exit Sub

btnReverse_Click_Err:
        ErrReport Err.Description, _
            "Please call brayan immediately 0915-891-8530 LendingClientV2.frm_PaymentReverse.btnReverse_Click", _
            Erl

        Resume Next

        '</EhFooter>

End Sub

Private Sub btnReverse_KeyPress(KeyAscii As _
    Integer)

        '<EhHeader>
        On Error GoTo btnReverse_KeyPress_Err

        'TxtLog "Entered btnReverse_KeyPress"
        '</EhHeader>

100     KeyAscii = 0

        '<EhFooter>
        'TxtLog "Exited btnReverse_KeyPress"
        Exit Sub

btnReverse_KeyPress_Err:
        ErrReport Err.Description, _
            "LendingClientV2.frm_PaymentReverse.btnReverse_KeyPress", _
            Erl

        Resume Next

        '</EhFooter>

End Sub

Private Sub DataGrid1_KeyPress(KeyAscii As _
    Integer)

        '<EhHeader>
        On Error GoTo DataGrid1_KeyPress_Err

        'TxtLog "Entered DataGrid1_KeyPress"
        '</EhHeader>

100     KeyAscii = 0

        '<EhFooter>
        'TxtLog "Exited DataGrid1_KeyPress"
        Exit Sub

DataGrid1_KeyPress_Err:
        ErrReport Err.Description, _
            "LendingClientV2.frm_PaymentReverse.DataGrid1_KeyPress", _
            Erl

        Resume Next

        '</EhFooter>

End Sub

Private Sub Form_Load()

        '<EhHeader>
        On Error GoTo Form_Load_Err

        'TxtLog "Entered Form_Load"
        '</EhHeader>

100     Call connect
102     Call payment
104     Call CollData
106     Call Loan
108     Call Loan1
110     Call Customer
        'to create new OR for reverse
112     Call autoNumber
114     Me.Show

116     If rsPayment.State = 1 Then _
            rsPayment.Close
118     rsPayment.Open _
            "Select TOP 1 * from tblPayment"
120     Set DataGrid1.DataSource = rsPayment
122     DataGrid1.Width = Me.Width - 1000
124     DataGrid1.Columns(0).Width = 800
126     DataGrid1.Columns(1).Width = 1100

        '126     DataGrid1.Columns(3).Width = 900
        '128     DataGrid1.Columns(4).Width = 900
        '130     DataGrid1.Columns(6).Width = 1200
        '132     DataGrid1.Columns(7).Width = 1000
        '134     DataGrid1.Columns(8).Width = 1000
        '136     DataGrid1.Columns(9).Width = 1100
        '138     DataGrid1.Columns(10).Width = 1100
        '140     DataGrid1.Columns(12).Width = 1100
        '142     DataGrid1.Columns(15).Width = 1100
        '<EhFooter>
        'TxtLog "Exited Form_Load"
        Exit Sub

Form_Load_Err:
        ErrReport Err.Description, _
            "LendingClientV2.frm_PaymentReverse.Form_Load", _
            Erl

        Resume Next

        '</EhFooter>

End Sub

Private Sub Timer1_Timer()

    '<EhHeader>
    On Error Resume Next

    '</EhHeader>

    txtTodayDate.Text = Now
    lblTime.Caption = Time
End Sub

Private Sub txtCode_KeyPress(KeyAscii As Integer)

        '<EhHeader>
        On Error GoTo txtCode_KeyPress_Err

        'TxtLog "Entered txtCode_KeyPress"
        '</EhHeader>
        Dim strvalid As String

100     strvalid = "0987654321"

102     If InStr(1, strvalid, Chr$(KeyAscii)) Then
104     ElseIf KeyAscii = 8 Then
106         KeyAscii = 8
108     ElseIf KeyAscii = 13 Then

110         If rsPayment.State = 1 Then _
                rsPayment.Close
112         rsPayment.Open _
                "Select * from tblPayment where Code = '" _
                & txtCode.Text & "'"

114         If rsPayment.RecordCount = 0 Then
116             MsgBox "No Record Found", _
                    vbInformation, _
                    "Webplus Lending Corporation"
118             txtCode.Text = ""
120             txtCode.SetFocus
            Else

122             With rsPayment
124                 txtCode.Text = !code
126                 txtCollector.Text = !Collector
128                 txtCustomer.Text = !Customer
130                 txtPrincipal.Text = !Principal
132                 txtAmortization.Text = _
                        !Amortization
134                 txtDateRelease.Text = _
                        !DateRelease
136                 txtMaturity.Text = !Maturity
138                 txtTotaltAmortization.Text _
                        = !TotalBalance
140                 txtOutBalance.Text = _
                        !TotalBalance
142                 txtPaymentmade.Text = _
                        !paymentsMade
144                 txtAmountPaid.Text = _
                        !paymentsMade
146                 txtNBalance.Text = !NewBalance
148                 txtTotaltBalance.Text = _
                        !NewBalance
                End With

            End If

        Else
150         KeyAscii = 0
        End If

        '<EhFooter>
        'TxtLog "Exited txtCode_KeyPress"
        Exit Sub

txtCode_KeyPress_Err:
        ErrReport Err.Description, _
            "LendingClientV2.frm_PaymentReverse.txtCode_KeyPress", _
            Erl

        Resume Next

        '</EhFooter>

End Sub

Private Sub txtOR_KeyPress(KeyAscii As Integer)

        '<EhHeader>
        On Error GoTo txtOR_KeyPress_Err

        'TxtLog "Entered txtOR_KeyPress"
        '</EhHeader>
        Dim strvalid As String

100     strvalid = "0123456789"

102     If InStr(1, strvalid, Chr$(KeyAscii)) Then
104     ElseIf KeyAscii = 8 Then
106         KeyAscii = 8
108     ElseIf KeyAscii = 13 Then
110         lblOR.Caption = txtOR.Text

112         If rsPayment.State = 1 Then _
                rsPayment.Close
114         rsPayment.Open _
                "Select * from tblPayment where ID = " _
                & lblOR.Caption & _
                " and (Status = 'Good' or Status = 'Full Paid')"

116         If rsPayment.RecordCount <> 0 Then

118             With rsPayment
120                 txtLoanID.Text = !LoanID
122                 txtCode.Text = !code
124                 txtCollector.Text = !Collector
126                 txtFCollector.Text = _
                        !CollectorFname
128                 txtCustomer.Text = !Customer
130                 txtPrincipal.Text = !Principal
132                 txtAmortization.Text = _
                        !Amortization
134                 txtDateRelease.Text = _
                        !DateRelease

                    ' emergency loan if maturity is empty
136                 If IsNull(!Maturity) Then
138                     txtMaturity.Text = ""
                    Else
140                     txtMaturity.Text = _
                            !Maturity
                    End If

142                 txtPaymentmade.Text = _
                        !paymentsMade
144                 lblPaymentMade.Caption = _
                        !paymentsMade
146                 txtAmountPaid.Text = _
                        !paymentsMade
148                 lblTotalBalance.Caption = _
                        !TotalBalance
150                 txtNBalance.Text = !NewBalance
152                 txtTotaltBalance.Text = _
                        !NewBalance
154                 lblCollectorCode.Caption = _
                        !CollectorCode
156                 lblTotalPayment.Caption = _
                        !TotalPayment
158                 lblPaOR.Caption = _
                        lblOR.Caption
                End With

160             If rsLoan.State = 1 Then _
                    rsLoan.Close
162             rsLoan.Open _
                    "Select * from tblLoan where LoanID = " _
                    & txtLoanID.Text & " "

164             If rsLoan.RecordCount <> 0 Then
166                 txtTotaltAmortization.Text _
                        = _
                        rsLoan!TotalAmortization
168                 txtOutBalance.Text = _
                        rsLoan!TotalAmortization
170                 lblTotalPayment.Caption = _
                        rsLoan!TotalPayment
                End If

172             txtTotaltBalance.Text = Val( _
                    txtTotaltAmortization.Text) _
                    + Val(txtPaymentmade.Text)
174             txtNBalance.Text = _
                    txtTotaltBalance.Text
176             txtPaymentmade.Text = _
                    lblminus.Caption + _
                    txtPaymentmade.Text
            Else
178             MsgBox _
                    "Payment Already  Reversed or No Record Found", _
                    vbInformation, _
                    "Webplus Lending Corporation"
            End If

        Else
180         KeyAscii = 0
        End If

        '<EhFooter>
        'TxtLog "Exited txtOR_KeyPress"
        Exit Sub

txtOR_KeyPress_Err:
        ErrReport Err.Description, _
            "LendingClientV2.frm_PaymentReverse.txtOR_KeyPress", _
            Erl

        Resume Next

        '</EhFooter>

End Sub

Private Sub txtsearch_Change()

    '<EhHeader>
    On Error GoTo txtsearch_Change_Err

    'TxtLog "Entered txtsearch_Change"
    '</EhHeader>
    '100     If rsPayment.State = 1 Then rsPayment.Close
    '102     rsPayment.Open "Select * from tblPayment where Customer like '" & _
    '                txtSearch.Text & "%' or LoanID like '" & txtSearch.Text & _
    '                "%' or ID like '" & txtSearch.Text & "%' or DateEncoded like '" & _
    '                txtSearch.Text & "%' or Code like '" & txtSearch.Text & _
    '                "%' Order By ID desc"
    '104     Set DataGrid1.DataSource = rsPayment
    '106     DataGrid1.Width = Me.Width
    '108     DataGrid1.Columns(0).Width = 0
    '110     DataGrid1.Columns(1).Width = 1100
    '112     DataGrid1.Columns(3).Width = 900
    '114     DataGrid1.Columns(4).Width = 900
    '116     DataGrid1.Columns(6).Width = 1200
    '118     DataGrid1.Columns(7).Width = 1000
    '120     DataGrid1.Columns(8).Width = 1000
    '122     DataGrid1.Columns(9).Width = 1100
    '124     DataGrid1.Columns(10).Width = 1100
    '126     DataGrid1.Columns(12).Width = 1100
    '128     DataGrid1.Columns(15).Width = 1100
    '<EhFooter>
    'TxtLog "Exited txtsearch_Change"
    Exit Sub

txtsearch_Change_Err:
    ErrReport Err.Description, _
        "LendingClientV2.frm_PaymentReverse.txtsearch_Change", _
        Erl

    Resume Next

    '</EhFooter>

End Sub

Private Sub txtSearch_KeyPress(KeyAscii As _
    Integer)

        '<EhHeader>
        On Error GoTo txtSearch_KeyPress_Err

        'TxtLog "Entered txtSearch_KeyPress"
        '</EhHeader>
100     Select Case KeyAscii

            Case 13

102             If rsPayment.State = 1 Then _
                    rsPayment.Close
104             rsPayment.Open _
                    "Select  * from tblPayment where status = 'Good' and status = 'Full Paid' and Customer like '" _
                    & txtSearch.Text & _
                    "%' or LoanID like '" & _
                    txtSearch.Text & _
                    "%' or ID like '" & _
                    txtSearch.Text & _
                    "%' or DateEncoded like '" _
                    & txtSearch.Text & _
                    "%' or Code like '" & _
                    txtSearch.Text & _
                    "%' Order By ID desc"
106             Set DataGrid1.DataSource = _
                    rsPayment
108             DataGrid1.Width = Me.Width
110             DataGrid1.Columns(0).Width = 800
112             DataGrid1.Columns(1).Width = 1100
114             DataGrid1.Columns(3).Width = 900
116             DataGrid1.Columns(4).Width = 900
118             DataGrid1.Columns(6).Width = 1200
120             DataGrid1.Columns(7).Width = 1000
122             DataGrid1.Columns(8).Width = 1000
124             DataGrid1.Columns(9).Width = 1100
126             DataGrid1.Columns(10).Width = 1100
128             DataGrid1.Columns(12).Width = 1100
130             DataGrid1.Columns(15).Width = 1100
        End Select

        '<EhFooter>
        'TxtLog "Exited txtSearch_KeyPress"
        Exit Sub

txtSearch_KeyPress_Err:
        ErrReport Err.Description, _
            "LendingClientV2.frm_PaymentReverse.txtSearch_KeyPress", _
            Erl

        Resume Next

        '</EhFooter>

End Sub
