VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frm_Customer 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   Caption         =   "frmCustomer"
   ClientHeight    =   10935
   ClientLeft      =   29505
   ClientTop       =   3390
   ClientWidth     =   20250
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   Picture         =   "frm_Customer.frx":0000
   ScaleHeight     =   10935
   ScaleWidth      =   20250
   WindowState     =   2  'Maximized
   Begin VB.CommandButton cmdClear1 
      Caption         =   "Clear"
      Height          =   585
      Left            =   10320
      TabIndex        =   157
      Top             =   4830
      Width           =   480
   End
   Begin VB.Frame Frame1 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFC0C0&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   13455
      Left            =   15
      TabIndex        =   0
      Top             =   -105
      Width           =   21735
      Begin VB.CommandButton cmdClear 
         Caption         =   "Clear"
         Height          =   585
         Left            =   10290
         TabIndex        =   156
         Top             =   4155
         Width           =   480
      End
      Begin VB.ComboBox ComID2Type 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   465
         Left            =   7320
         Style           =   2  'Dropdown List
         TabIndex        =   155
         Top             =   5010
         Width           =   2895
      End
      Begin VB.ComboBox ComID1Type 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   465
         Left            =   7320
         Style           =   2  'Dropdown List
         TabIndex        =   154
         Top             =   4185
         Width           =   2895
      End
      Begin VB.TextBox txtID2IssuedBy 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   465
         Left            =   7320
         Locked          =   -1  'True
         TabIndex        =   152
         Text            =   "txtID2IssuedBy"
         Top             =   6615
         Width           =   2895
      End
      Begin VB.TextBox txtID2ExpiryDate 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   465
         Left            =   7320
         Locked          =   -1  'True
         TabIndex        =   150
         Text            =   "txtID2ExpiryDate"
         Top             =   6210
         Width           =   2895
      End
      Begin VB.TextBox txtID2IssuedDate 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   465
         Left            =   7320
         Locked          =   -1  'True
         TabIndex        =   148
         Text            =   "txtID2IssueDate"
         Top             =   5820
         Width           =   2895
      End
      Begin VB.TextBox txtID2Number 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   465
         Left            =   7320
         Locked          =   -1  'True
         TabIndex        =   146
         Text            =   "txtID2Number"
         Top             =   5400
         Width           =   2895
      End
      Begin VB.TextBox txtID1Number 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   465
         Left            =   7320
         Locked          =   -1  'True
         TabIndex        =   143
         Text            =   "txtID1Number"
         Top             =   4605
         Width           =   2895
      End
      Begin VB.CommandButton cmdAdditionalCIC 
         Caption         =   "Generate CIC Reporting Data"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   660
         Left            =   5820
         TabIndex        =   140
         Top             =   7560
         Width           =   4515
      End
      Begin VB.CheckBox chkForCIC 
         BackColor       =   &H00FFC0C0&
         Caption         =   "for CIC reporting"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   2160
         TabIndex        =   139
         Top             =   4365
         Value           =   1  'Checked
         Width           =   3255
      End
      Begin VB.CommandButton cmdComputeCredit 
         Caption         =   "Compute Credit Score for current Customer"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   15960
         TabIndex        =   132
         Top             =   8730
         Width           =   4335
      End
      Begin VB.CommandButton cmdMarkLateFullyPaid 
         Caption         =   "Mark Late Payments Fully Paid Loans"
         Height          =   495
         Left            =   13890
         TabIndex        =   112
         Top             =   10050
         Visible         =   0   'False
         Width           =   1935
      End
      Begin VB.CommandButton cmdInitializeLatePaymentsPoints 
         Caption         =   "Initialize LatePaymentsPoints in customer table"
         Height          =   480
         Left            =   9600
         TabIndex        =   109
         Top             =   9360
         Visible         =   0   'False
         Width           =   5895
      End
      Begin VB.CommandButton cmdMarkLate 
         Caption         =   "Mark Late Payments active loans"
         Height          =   495
         Left            =   11790
         TabIndex        =   100
         Top             =   10080
         Visible         =   0   'False
         Width           =   1935
      End
      Begin VB.CommandButton cmdMarkPastdueLoans 
         Caption         =   "Mark Pastdue Loans"
         Height          =   495
         Left            =   9825
         TabIndex        =   99
         Top             =   10110
         Visible         =   0   'False
         Width           =   1935
      End
      Begin VB.TextBox txtCollateral 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   7320
         Locked          =   -1  'True
         TabIndex        =   96
         Text            =   "Collateral"
         Top             =   3795
         Width           =   2895
      End
      Begin VB.TextBox txtPurpose 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   7320
         Locked          =   -1  'True
         TabIndex        =   94
         Text            =   "Purpose"
         Top             =   3390
         Width           =   2895
      End
      Begin VB.TextBox txtCFirstname 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFC0&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   390
         Left            =   2160
         Locked          =   -1  'True
         TabIndex        =   93
         Top             =   3390
         Width           =   1935
      End
      Begin VB.TextBox txtExpenses 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   12480
         Locked          =   -1  'True
         TabIndex        =   92
         Top             =   3060
         Width           =   3375
      End
      Begin MSComCtl2.DTPicker dtBirthday 
         CausesValidation=   0   'False
         Height          =   375
         Left            =   7320
         TabIndex        =   76
         Top             =   960
         Width           =   2895
         _ExtentX        =   5106
         _ExtentY        =   661
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Calibri"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   109641729
         CurrentDate     =   45114
      End
      Begin VB.TextBox txtAge 
         Alignment       =   2  'Center
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   12480
         TabIndex        =   74
         Text            =   "Age"
         Top             =   2640
         Width           =   3375
      End
      Begin VB.TextBox txtMarital 
         Alignment       =   2  'Center
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   12480
         TabIndex        =   73
         Text            =   "Marity"
         Top             =   2220
         Width           =   3375
      End
      Begin VB.TextBox txtNationality 
         Alignment       =   2  'Center
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   12480
         TabIndex        =   72
         Text            =   "Nationality"
         Top             =   1800
         Width           =   3375
      End
      Begin VB.TextBox txtID 
         Alignment       =   2  'Center
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   12480
         TabIndex        =   71
         Text            =   "ID"
         Top             =   1380
         Width           =   3375
      End
      Begin VB.TextBox txtPhone 
         Alignment       =   2  'Center
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   7320
         TabIndex        =   70
         Text            =   "Phone"
         Top             =   1770
         Width           =   2895
      End
      Begin VB.TextBox txtGender 
         Alignment       =   2  'Center
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   7320
         TabIndex        =   69
         Text            =   "Gender"
         Top             =   1365
         Width           =   2895
      End
      Begin VB.TextBox txtFBAccount 
         Alignment       =   2  'Center
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   12480
         TabIndex        =   68
         Text            =   "txtFBAccount"
         Top             =   960
         Width           =   3375
      End
      Begin VB.TextBox txtEmail 
         Alignment       =   2  'Center
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   7320
         TabIndex        =   67
         Text            =   "txtEmail"
         Top             =   2580
         Width           =   2895
      End
      Begin VB.TextBox txtBusiness 
         Alignment       =   2  'Center
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   7320
         TabIndex        =   66
         Text            =   "Business"
         Top             =   2175
         Width           =   2895
      End
      Begin VB.CommandButton cmdZero 
         Caption         =   "Zero"
         Height          =   360
         Left            =   600
         TabIndex        =   55
         Top             =   9600
         Visible         =   0   'False
         Width           =   2295
      End
      Begin VB.CommandButton cmdStatementOf 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Statement of Account"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   6960
         Style           =   1  'Graphical
         TabIndex        =   54
         Top             =   8640
         Width           =   2655
      End
      Begin VB.TextBox txtIncome 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   7320
         Locked          =   -1  'True
         TabIndex        =   46
         Top             =   2985
         Width           =   2895
      End
      Begin VB.TextBox txtCLastname 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFC0&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   390
         Left            =   2160
         Locked          =   -1  'True
         TabIndex        =   45
         Top             =   2955
         Width           =   1935
      End
      Begin VB.CommandButton btnReverse 
         Caption         =   "&Reverse"
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   3675
         TabIndex        =   40
         Top             =   8640
         Width           =   1455
      End
      Begin VB.TextBox txtUser 
         Appearance      =   0  'Flat
         BackColor       =   &H0080FFFF&
         BorderStyle     =   0  'None
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   10290
         TabIndex        =   35
         Top             =   8745
         Width           =   1335
      End
      Begin VB.TextBox txtSearch 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Left            =   2160
         TabIndex        =   27
         Top             =   4980
         Width           =   3255
      End
      Begin MSDataGridLib.DataGrid DataGrid1 
         Height          =   3150
         Left            =   360
         TabIndex        =   26
         Top             =   5400
         Width           =   5130
         _ExtentX        =   9049
         _ExtentY        =   5556
         _Version        =   393216
         AllowUpdate     =   0   'False
         BackColor       =   16777152
         HeadLines       =   1
         RowHeight       =   23
         BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Calibri"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Calibri"
            Size            =   12
            Charset         =   0
            Weight          =   700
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
            ScrollBars      =   3
            BeginProperty Column00 
            EndProperty
            BeginProperty Column01 
            EndProperty
         EndProperty
      End
      Begin VB.CommandButton btnEdit 
         Caption         =   "&Edit"
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   2085
         TabIndex        =   25
         Top             =   8640
         Width           =   1455
      End
      Begin VB.CommandButton btnClose 
         Caption         =   "&Close"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   5280
         TabIndex        =   18
         Top             =   8640
         Width           =   1455
      End
      Begin VB.CommandButton btnAdd 
         Caption         =   "&Add"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   480
         TabIndex        =   17
         Top             =   8640
         Width           =   1455
      End
      Begin VB.TextBox txtRemarks 
         Alignment       =   2  'Center
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Left            =   2160
         Locked          =   -1  'True
         TabIndex        =   16
         Top             =   3810
         Width           =   3255
      End
      Begin VB.TextBox txtBalance 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFC0&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   24
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   630
         Left            =   12480
         Locked          =   -1  'True
         TabIndex        =   14
         Text            =   "0"
         Top             =   240
         Width           =   3375
      End
      Begin VB.ComboBox cbCollector 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   30
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   855
         Left            =   4080
         Locked          =   -1  'True
         Sorted          =   -1  'True
         TabIndex        =   11
         Text            =   "cbCollector"
         Top             =   2940
         Width           =   1335
      End
      Begin VB.TextBox txtAddress 
         Alignment       =   2  'Center
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   14.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   735
         Left            =   2160
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         TabIndex        =   10
         Top             =   2175
         Width           =   3255
      End
      Begin VB.TextBox txtMI 
         Alignment       =   2  'Center
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   2160
         Locked          =   -1  'True
         MaxLength       =   20
         TabIndex        =   8
         Top             =   1770
         Width           =   3255
      End
      Begin VB.TextBox txtFirstname 
         Alignment       =   2  'Center
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   2160
         Locked          =   -1  'True
         TabIndex        =   6
         Top             =   1365
         Width           =   3255
      End
      Begin VB.TextBox txtLastname 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   2160
         Locked          =   -1  'True
         TabIndex        =   5
         Top             =   960
         Width           =   3255
      End
      Begin VB.TextBox txtCode 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFC0&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   26.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   630
         Left            =   7320
         Locked          =   -1  'True
         TabIndex        =   4
         Top             =   240
         Width           =   2895
      End
      Begin VB.Frame FraCICData 
         Caption         =   "CIC data"
         Height          =   3630
         Left            =   570
         TabIndex        =   141
         Top             =   9330
         Visible         =   0   'False
         Width           =   20130
      End
      Begin VB.Label lblID1IssuedBy 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ID2 Issued By"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   285
         Left            =   5385
         TabIndex        =   153
         Top             =   6615
         Width           =   1815
         WordWrap        =   -1  'True
      End
      Begin VB.Label lblID1Expiry 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ID2 Expiry Date"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   285
         Left            =   5385
         TabIndex        =   151
         Top             =   6210
         Width           =   1815
         WordWrap        =   -1  'True
      End
      Begin VB.Label lblID1Issue 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ID2 Issue Date"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   285
         Left            =   5385
         TabIndex        =   149
         Top             =   5805
         Width           =   1815
         WordWrap        =   -1  'True
      End
      Begin VB.Label lblID1Number 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ID2 Number"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   285
         Left            =   5385
         TabIndex        =   147
         Top             =   5400
         Width           =   1815
         WordWrap        =   -1  'True
      End
      Begin VB.Label lblID1Type 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ID2 Type"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   285
         Left            =   5385
         TabIndex        =   145
         Top             =   4995
         Width           =   1815
         WordWrap        =   -1  'True
      End
      Begin VB.Label lblIdentification1Number 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ID1 Number"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   285
         Left            =   5385
         TabIndex        =   144
         Top             =   4590
         Width           =   1815
         WordWrap        =   -1  'True
      End
      Begin VB.Label lblIdentification1Type 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ID1 Type"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   285
         Left            =   5385
         TabIndex        =   142
         Top             =   4185
         Width           =   1815
         WordWrap        =   -1  'True
      End
      Begin VB.Label lblmonthlyincomepoints 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "170"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   285
         Index           =   0
         Left            =   19650
         TabIndex        =   138
         Top             =   7320
         Width           =   615
         WordWrap        =   -1  'True
      End
      Begin VB.Label lblMonthlyIncome 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Monthly Income 20%"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   570
         Index           =   2
         Left            =   16080
         TabIndex        =   137
         Top             =   7185
         Width           =   1995
         WordWrap        =   -1  'True
      End
      Begin VB.Label lblIncome 
         Alignment       =   2  'Center
         BorderStyle     =   1  'Fixed Single
         Caption         =   "170"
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
         Left            =   18120
         TabIndex        =   136
         Top             =   7200
         Width           =   1335
      End
      Begin VB.Label lblPercentageAvailableValue 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Percentage Available/Paid"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   11040
         TabIndex        =   135
         Top             =   8160
         Width           =   3555
         WordWrap        =   -1  'True
      End
      Begin VB.Label lblPercentageAvailable 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFC0&
         BackStyle       =   0  'Transparent
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00400000&
         Height          =   495
         Left            =   14640
         TabIndex        =   134
         Top             =   8040
         Width           =   1215
      End
      Begin VB.Image Image1sssss 
         Height          =   2220
         Left            =   16050
         Picture         =   "frm_Customer.frx":27A95
         Stretch         =   -1  'True
         Top             =   720
         Width           =   4455
      End
      Begin VB.Label lblCSDrate 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         BorderStyle     =   1  'Fixed Single
         Caption         =   "CSDrate"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   26.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   16200
         TabIndex        =   133
         Top             =   1080
         Width           =   2070
      End
      Begin VB.Label lblPercentageBalance 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFC0&
         BackStyle       =   0  'Transparent
         BorderStyle     =   1  'Fixed Single
         Caption         =   "0"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00400000&
         Height          =   495
         Left            =   14640
         TabIndex        =   131
         Top             =   7440
         Width           =   1215
      End
      Begin VB.Label lblCheckerPaymentHistory1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Percentage Balance"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   11040
         TabIndex        =   130
         Top             =   7560
         Width           =   3555
         WordWrap        =   -1  'True
      End
      Begin VB.Label lblNoteYou 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Note : You can click on the point factor to get overview of each factor."
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   645
         Left            =   16200
         TabIndex        =   124
         Top             =   7920
         Width           =   4020
         WordWrap        =   -1  'True
      End
      Begin VB.Label lblCREDITSCORE444 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "CREDIT SCORE DETAILS"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   525
         Index           =   1
         Left            =   10440
         TabIndex        =   121
         Top             =   3840
         Width           =   3555
      End
      Begin VB.Label lbl51 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "17"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   285
         Index           =   2
         Left            =   19650
         TabIndex        =   120
         Top             =   6105
         Width           =   615
         WordWrap        =   -1  'True
      End
      Begin VB.Label lblBalance 
         Alignment       =   2  'Center
         BackColor       =   &H000040C0&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "51"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   495
         Left            =   18120
         TabIndex        =   119
         Top             =   6615
         Width           =   1335
      End
      Begin VB.Label lblBalance7 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Balance 6%"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   285
         Index           =   2
         Left            =   16200
         TabIndex        =   118
         Top             =   6720
         Width           =   1755
         WordWrap        =   -1  'True
      End
      Begin VB.Label lblAgeAccount 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "136"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   285
         Index           =   1
         Left            =   19605
         TabIndex        =   117
         Top             =   4920
         Width           =   705
         WordWrap        =   -1  'True
      End
      Begin VB.Label lblAvailableCredit 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "51"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   285
         Index           =   1
         Left            =   19650
         TabIndex        =   116
         Top             =   6720
         Width           =   615
         WordWrap        =   -1  'True
      End
      Begin VB.Label lblNewCredit 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "93.5"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   285
         Index           =   1
         Left            =   19620
         TabIndex        =   115
         Top             =   5520
         Width           =   675
         WordWrap        =   -1  'True
      End
      Begin VB.Label lblPOINTmAX 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "382.5"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   285
         Index           =   1
         Left            =   19680
         TabIndex        =   114
         Top             =   4320
         Width           =   555
         WordWrap        =   -1  'True
      End
      Begin VB.Label lblPOINTSMAX 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "POINT FACTOR /MAX"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   285
         Left            =   17880
         TabIndex        =   113
         Top             =   3840
         Width           =   2355
         WordWrap        =   -1  'True
      End
      Begin VB.Label lblLatePayments277777 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Late Payments More Than Maturity Date"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   855
         Left            =   11550
         TabIndex        =   111
         Top             =   6120
         Width           =   3045
         WordWrap        =   -1  'True
      End
      Begin VB.Label lblLatePaymentFullPaid 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFC0&
         BackStyle       =   0  'Transparent
         BorderStyle     =   1  'Fixed Single
         Caption         =   "1"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00400000&
         Height          =   495
         Left            =   14640
         TabIndex        =   110
         Top             =   6165
         Width           =   1215
      End
      Begin VB.Label lblPOINTmAX 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Payment History 45%"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   285
         Index           =   0
         Left            =   15720
         TabIndex        =   108
         Top             =   4320
         Width           =   2355
         WordWrap        =   -1  'True
      End
      Begin VB.Label lblNewCredit 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "New Credit 11%"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   285
         Index           =   0
         Left            =   16440
         TabIndex        =   107
         Top             =   5505
         Width           =   1635
         WordWrap        =   -1  'True
      End
      Begin VB.Label lblAvailableCredit 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Available Credit 2%"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   285
         Index           =   0
         Left            =   16080
         TabIndex        =   106
         Top             =   6105
         Width           =   1995
         WordWrap        =   -1  'True
      End
      Begin VB.Label lblCreditAvailable 
         Alignment       =   2  'Center
         BackColor       =   &H0080C0FF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "85"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   495
         Left            =   18120
         TabIndex        =   105
         Top             =   6000
         Width           =   1335
      End
      Begin VB.Label lblAgeAccount 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Age Account 16%"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   285
         Index           =   0
         Left            =   16080
         TabIndex        =   104
         Top             =   4920
         Width           =   1995
         WordWrap        =   -1  'True
      End
      Begin VB.Label lblAgeLoan 
         Alignment       =   2  'Center
         BackColor       =   &H00C00000&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "204"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   495
         Left            =   18120
         TabIndex        =   103
         Top             =   4815
         Width           =   1335
      End
      Begin VB.Label lblLatePoints 
         Alignment       =   2  'Center
         BackColor       =   &H00800080&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "382.5"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   495
         Left            =   18120
         TabIndex        =   102
         Top             =   4215
         Width           =   1335
      End
      Begin VB.Label lblNewLoans 
         Alignment       =   2  'Center
         BackColor       =   &H0080FF80&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "127"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   495
         Left            =   18120
         TabIndex        =   101
         Top             =   5400
         Width           =   1335
      End
      Begin VB.Label lblCollateral 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Collateral"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   285
         Left            =   5640
         TabIndex        =   97
         Top             =   3840
         Width           =   1560
      End
      Begin VB.Label lblPurpose 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Purpose"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   285
         Left            =   5640
         TabIndex        =   95
         Top             =   3435
         Width           =   1560
      End
      Begin VB.Label lblLate 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFC0&
         BackStyle       =   0  'Transparent
         BorderStyle     =   1  'Fixed Single
         Caption         =   "2"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00400000&
         Height          =   495
         Left            =   14640
         TabIndex        =   91
         Top             =   5460
         Width           =   1215
      End
      Begin VB.Label lblOfLate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Late Payments Missing Based on Schedule"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   615
         Left            =   11790
         TabIndex        =   90
         Top             =   5430
         Width           =   2805
         WordWrap        =   -1  'True
      End
      Begin VB.Label lblGrade 
         Alignment       =   2  'Center
         BorderStyle     =   1  'Fixed Single
         Caption         =   "A"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   26.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   16035
         TabIndex        =   89
         Top             =   3000
         Width           =   2145
      End
      Begin VB.Label lblOfOn 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "On-Date"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   13470
         TabIndex        =   88
         Top             =   4920
         Width           =   1125
         WordWrap        =   -1  'True
      End
      Begin VB.Label lblAOnDate 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFC0&
         BackStyle       =   0  'Transparent
         BorderStyle     =   1  'Fixed Single
         Caption         =   "7"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00400000&
         Height          =   495
         Left            =   14640
         TabIndex        =   87
         Top             =   4815
         Width           =   1215
      End
      Begin VB.Label lblOfPastdue 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Pastdue"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   13440
         TabIndex        =   86
         Top             =   6945
         Width           =   1155
         WordWrap        =   -1  'True
      End
      Begin VB.Label lblPastdue 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFC0&
         BackStyle       =   0  'Transparent
         BorderStyle     =   1  'Fixed Single
         Caption         =   "2"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00400000&
         Height          =   495
         Left            =   14640
         TabIndex        =   85
         Top             =   6840
         Width           =   1215
      End
      Begin VB.Label lblFullyPaid 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFC0&
         BackStyle       =   0  'Transparent
         BorderStyle     =   1  'Fixed Single
         Caption         =   "9"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   495
         Left            =   12435
         TabIndex        =   84
         Top             =   4815
         Width           =   1215
      End
      Begin VB.Label lblActiveLoan 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         BorderStyle     =   1  'Fixed Single
         Caption         =   "1"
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
         Left            =   14640
         TabIndex        =   83
         Top             =   4215
         Width           =   1215
      End
      Begin VB.Label lblLoanCount 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFC0&
         BackStyle       =   0  'Transparent
         BorderStyle     =   1  'Fixed Single
         Caption         =   "10"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   495
         Left            =   12435
         TabIndex        =   82
         Top             =   4215
         Width           =   1215
      End
      Begin VB.Label lblFullyPaid1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Fully Paid"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   330
         Index           =   0
         Left            =   11070
         TabIndex        =   81
         Top             =   4897
         Width           =   1275
         WordWrap        =   -1  'True
      End
      Begin VB.Label lblActive 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Active "
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   13680
         TabIndex        =   80
         Top             =   4320
         Width           =   915
      End
      Begin VB.Label lblNumberOf 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "# of Loans"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   360
         Left            =   11160
         TabIndex        =   79
         Top             =   4282
         Width           =   1185
      End
      Begin VB.Label lblCreditScore 
         Alignment       =   2  'Center
         BorderStyle     =   1  'Fixed Single
         Caption         =   "720"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   26.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   18285
         TabIndex        =   78
         Top             =   3000
         Width           =   2220
      End
      Begin VB.Label lblCreditScore1 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Credit Score"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C000C0&
         Height          =   405
         Index           =   0
         Left            =   16050
         TabIndex        =   77
         Top             =   240
         Width           =   4455
      End
      Begin VB.Label lblAge 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Age"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   285
         Left            =   11865
         TabIndex        =   75
         Top             =   2685
         Width           =   390
      End
      Begin VB.Label lblMaritalStatus 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Marital Status"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   285
         Left            =   10800
         TabIndex        =   65
         Top             =   2220
         Width           =   1455
      End
      Begin VB.Label lblNationality 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Nationality"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   285
         Left            =   11100
         TabIndex        =   64
         Top             =   1800
         Width           =   1155
      End
      Begin VB.Label lblIDDocument 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ID Document"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   285
         Left            =   10920
         TabIndex        =   63
         Top             =   1380
         Width           =   1335
      End
      Begin VB.Label lblFBAccount 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "FB Account"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   285
         Left            =   11100
         TabIndex        =   62
         Top             =   1005
         Width           =   1155
      End
      Begin VB.Label lblPurposeOf 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Email Address"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   285
         Left            =   5775
         TabIndex        =   61
         Top             =   2550
         Width           =   1425
      End
      Begin VB.Label lblBirthday 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Birthday"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   285
         Left            =   6315
         TabIndex        =   60
         Top             =   1005
         Width           =   885
      End
      Begin VB.Label lblBusiness 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Business"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   285
         Left            =   6345
         TabIndex        =   59
         Top             =   2175
         Width           =   855
      End
      Begin VB.Label lblPhoneNumber 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Phone Number"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   285
         Left            =   5640
         TabIndex        =   58
         Top             =   1770
         Width           =   1560
      End
      Begin VB.Label lblGender 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Gender"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   285
         Left            =   6450
         TabIndex        =   57
         Top             =   1410
         Width           =   750
      End
      Begin VB.Label KITA 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "clickdetector"
         Height          =   255
         Left            =   5520
         TabIndex        =   56
         Top             =   10320
         Visible         =   0   'False
         Width           =   1095
      End
      Begin VB.Label lblA 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "*"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   17.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   435
         Index           =   0
         Left            =   5760
         TabIndex        =   53
         Top             =   240
         Width           =   180
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "*"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   285
         Left            =   1920
         TabIndex        =   52
         Top             =   1485
         Width           =   120
      End
      Begin VB.Label lblLabel110 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Instructions: All required fields must not  be blank"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   480
         TabIndex        =   51
         Top             =   240
         Width           =   5145
      End
      Begin VB.Label lblLabel19 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "(SEARCH USING LAST NAME , FIRST NAME ,  OR CODE)"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   1950
         TabIndex        =   50
         Top             =   4770
         Width           =   3495
      End
      Begin VB.Label lblAuCode 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "vvvv"
         Height          =   315
         Left            =   4200
         TabIndex        =   49
         Top             =   10320
         Visible         =   0   'False
         Width           =   720
      End
      Begin VB.Label lblCollectorFirst 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Income/Month"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   285
         Left            =   5640
         TabIndex        =   48
         Top             =   3030
         Width           =   1560
      End
      Begin VB.Label lblccccccc 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Expense/Month"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   285
         Left            =   10620
         TabIndex        =   47
         Top             =   3105
         Width           =   1635
      End
      Begin VB.Label lblLName 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Height          =   195
         Left            =   13920
         TabIndex        =   44
         Top             =   840
         Width           =   45
      End
      Begin VB.Label lblCollectorFname 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Height          =   195
         Left            =   14040
         TabIndex        =   43
         Top             =   360
         Width           =   45
      End
      Begin VB.Label lblCollectorCode 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "coo"
         Height          =   195
         Left            =   3240
         TabIndex        =   42
         Top             =   10320
         Visible         =   0   'False
         Width           =   270
      End
      Begin VB.Label lblCustomerS 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Note : Customer's full name should only be typed by letters only. "
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   600
         TabIndex        =   41
         Top             =   600
         Width           =   5310
      End
      Begin VB.Label Label7 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "User : "
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   300
         Left            =   7080
         TabIndex        =   36
         Top             =   9360
         Width           =   690
      End
      Begin VB.Label Label16 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Search"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   20.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   495
         Left            =   960
         TabIndex        =   28
         Top             =   4920
         Width           =   1125
      End
      Begin VB.Label jdfjdf 
         BackStyle       =   0  'Transparent
         Caption         =   "*"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   375
         Index           =   1
         Left            =   1920
         TabIndex        =   23
         Top             =   3060
         Width           =   255
      End
      Begin VB.Label Label14 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "*"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   285
         Left            =   1920
         TabIndex        =   22
         Top             =   1845
         Width           =   120
      End
      Begin VB.Label Label13 
         BackStyle       =   0  'Transparent
         Caption         =   "*"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   255
         Left            =   1920
         TabIndex        =   21
         Top             =   2460
         Width           =   135
      End
      Begin VB.Label Label12 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "*"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   285
         Left            =   1920
         TabIndex        =   20
         Top             =   3930
         Width           =   240
      End
      Begin VB.Label Label11 
         BackStyle       =   0  'Transparent
         Caption         =   "*"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   255
         Left            =   1920
         TabIndex        =   19
         Top             =   1020
         Width           =   135
      End
      Begin VB.Label Label9 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Remarks"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   285
         Left            =   1035
         TabIndex        =   15
         Top             =   3870
         Width           =   870
      End
      Begin VB.Label Label8 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Balance"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C000C0&
         Height          =   345
         Left            =   11280
         TabIndex        =   13
         Top             =   360
         Width           =   930
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Collector"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   285
         Left            =   990
         TabIndex        =   12
         Top             =   3015
         Width           =   915
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Address"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   285
         Left            =   1095
         TabIndex        =   9
         Top             =   2415
         Width           =   810
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Middle Name"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   375
         Left            =   90
         TabIndex        =   7
         Top             =   1770
         Width           =   1815
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "First Name"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   285
         Left            =   810
         TabIndex        =   3
         Top             =   1365
         Width           =   1095
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Last Name"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   285
         Left            =   840
         TabIndex        =   2
         Top             =   1005
         Width           =   1065
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Code"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C000C0&
         Height          =   345
         Left            =   6600
         TabIndex        =   1
         Top             =   360
         Width           =   600
      End
      Begin VB.Image Image7 
         BorderStyle     =   1  'Fixed Single
         Height          =   4905
         Left            =   10800
         Picture         =   "frm_Customer.frx":327B3
         Stretch         =   -1  'True
         Top             =   3720
         Width           =   9705
      End
      Begin VB.Image Image1 
         Height          =   21600
         Left            =   21150
         Picture         =   "frm_Customer.frx":492D8
         Top             =   5430
         Width           =   38400
      End
   End
   Begin VB.Frame FraPointOverview 
      Caption         =   "Point Overview"
      Height          =   11175
      Left            =   11040
      TabIndex        =   127
      Top             =   240
      Visible         =   0   'False
      Width           =   10695
      Begin VB.Image Image1dddd 
         BorderStyle     =   1  'Fixed Single
         Height          =   2220
         Left            =   6000
         Picture         =   "frm_Customer.frx":730C3
         Stretch         =   -1  'True
         Top             =   8520
         Width           =   4455
      End
      Begin VB.Image Image65555 
         Height          =   2535
         Left            =   240
         Picture         =   "frm_Customer.frx":7DDE1
         Stretch         =   -1  'True
         Top             =   8400
         Width           =   5295
      End
      Begin VB.Label lblNoteStarting 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Note : Starting value of all customer for payment history is 382.50 maximum points. Then for every late payment less 1 point."
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1170
         Left            =   600
         TabIndex        =   129
         Top             =   7200
         Width           =   8565
         WordWrap        =   -1  'True
      End
      Begin VB.Image Image3 
         Height          =   4845
         Left            =   120
         Picture         =   "frm_Customer.frx":8742D
         Stretch         =   -1  'True
         Top             =   480
         Width           =   10605
      End
      Begin VB.Image Image4 
         Height          =   1020
         Left            =   480
         Picture         =   "frm_Customer.frx":99078
         Top             =   5640
         Width           =   6045
      End
      Begin VB.Label lblExample382 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Example : 382.50 points less number of late payments and pasdue loans"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   600
         TabIndex        =   128
         Top             =   6840
         Width           =   8700
         WordWrap        =   -1  'True
      End
   End
   Begin VB.Frame FraNewCredit 
      Caption         =   "New Credit"
      Height          =   11175
      Left            =   11280
      TabIndex        =   125
      Top             =   360
      Visible         =   0   'False
      Width           =   10695
      Begin VB.Image Image77 
         Height          =   3105
         Left            =   2880
         Picture         =   "frm_Customer.frx":9D63B
         Top             =   3960
         Width           =   4890
      End
      Begin VB.Label lblNewCredit22222 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "New Credit - based on the number of loan transactions please see table below for scoring."
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   27.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2025
         Left            =   960
         TabIndex        =   126
         Top             =   1200
         Width           =   8850
         WordWrap        =   -1  'True
      End
   End
   Begin MSComCtl2.DTPicker DTPicker1 
      Height          =   495
      Left            =   3960
      TabIndex        =   31
      Top             =   11280
      Visible         =   0   'False
      Width           =   2415
      _ExtentX        =   4260
      _ExtentY        =   873
      _Version        =   393216
      Format          =   109641729
      CurrentDate     =   41878
   End
   Begin VB.Timer Timer1 
      Interval        =   1
      Left            =   7440
      Top             =   10680
   End
   Begin VB.Frame FraAccountAge 
      Caption         =   "Account Age"
      Height          =   11175
      Left            =   10920
      TabIndex        =   122
      Top             =   240
      Visible         =   0   'False
      Width           =   10695
      Begin VB.Label lblAccountAge 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Account Age - Based on the number of years of a customer account from the first loan transaction made."
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   24
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2475
         Left            =   1440
         TabIndex        =   123
         Top             =   1560
         Width           =   7785
         WordWrap        =   -1  'True
      End
      Begin VB.Image Image7333 
         Height          =   3045
         Left            =   3120
         Picture         =   "frm_Customer.frx":A0E2A
         Top             =   4200
         Width           =   3900
      End
   End
   Begin VB.Label lblLEDGERCREDIT 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "LEDGER CREDIT SCORE"
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   345
      Left            =   15135
      TabIndex        =   98
      Top             =   13980
      Width           =   3255
   End
   Begin VB.Label lblCollector 
      Caption         =   "Label19"
      Height          =   255
      Left            =   10680
      TabIndex        =   39
      Top             =   7080
      Width           =   255
   End
   Begin VB.Label Label15 
      Caption         =   "Label15"
      Height          =   255
      Left            =   10800
      TabIndex        =   38
      Top             =   600
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.Label lblDate 
      Caption         =   "Label15"
      Height          =   15
      Left            =   10680
      TabIndex        =   37
      Top             =   480
      Width           =   135
   End
   Begin VB.Label lbluser 
      Caption         =   "lbluser"
      Height          =   375
      Left            =   10080
      TabIndex        =   24
      Top             =   5640
      Width           =   615
   End
   Begin VB.Label lblFirstname 
      AutoSize        =   -1  'True
      Caption         =   "FFF"
      Height          =   195
      Left            =   10680
      TabIndex        =   34
      Top             =   1920
      Visible         =   0   'False
      Width           =   270
   End
   Begin VB.Label lblLastname 
      AutoSize        =   -1  'True
      Caption         =   "Label7"
      Height          =   195
      Left            =   10680
      TabIndex        =   33
      Top             =   3000
      Width           =   480
   End
   Begin VB.Label lblUserlevel 
      Caption         =   "Label7"
      Height          =   255
      Left            =   10680
      TabIndex        =   32
      Top             =   5040
      Width           =   135
   End
   Begin VB.Label lblTime 
      Height          =   255
      Left            =   10680
      TabIndex        =   30
      Top             =   1080
      Width           =   135
   End
   Begin VB.Label lblCode 
      Caption         =   "lblCode"
      Height          =   255
      Left            =   10680
      TabIndex        =   29
      Top             =   3720
      Width           =   135
   End
End
Attribute VB_Name = "frm_Customer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
'<CSCC>
'--------------------------------------------------------------------------------
'    Component  : frm_Customer
'    Project    : Project1
'
'    Description: [This procedure will add a New Customer Record]
'
'    Modified   :
'--------------------------------------------------------------------------------
'</CSCC>

Sub addItems()

    '<EhHeader>
    On Error GoTo addItems_Err

    '</EhHeader>
    On Error GoTo addItems_Err

    If rsCollData.State = 1 Then rsCollData.Close
    rsCollData.Open "Select * from tblColl_Data"
    cbCollector.Clear

    If rsCollData.RecordCount <> 0 Then

        ' add colelctor code in combo box
        Do While Not rsCollData.EOF
            cbCollector.AddItem rsCollData!code
            rsCollData.MoveNext
        Loop

    End If

    Exit Sub

addItems_Err:
    ErrReport Err.Description, _
        "LendingClientV2.frm_Customer.addItems", _
        Erl

    Resume Next

    '</EhFooter>

End Sub

'<EhFooter>
Sub autoNumber()

        '<EhHeader>
        On Error GoTo autoNumber_Err

        '</EhHeader>
100     If rsCustomer.RecordCount = 0 Then
102         txtCode.Text = "00001"
104         lblAuCode.Caption = "00001"
        Else
106         DataGrid1.Refresh
108         rsCustomer.MoveFirst
110         txtCode.Text = "" & Format$(Right$( _
                rsCustomer!code, 5) + 1, _
                "00000")
112         DataGrid1.Refresh
114         lblAuCode.Caption = txtCode.Text
        End If

        '<EhFooter>
        Exit Sub

autoNumber_Err:
        ErrReport Err.Description, _
            "Please call brayan immediately 0915-891-8530 LendingClientV2.frm_Customer.autoNumber", _
            Erl

        Resume Next

        '</EhFooter>

End Sub

Private Sub btnAdd_Click()

        '<EhHeader>
        On Error GoTo btnAdd_Click_Err

        '</EhHeader>

100     txtSearch.Enabled = False

102     If btnAdd.Caption = "&Add" Then
            LoadDataComboID1Type
            LoadDataComboID2Type

104         If rsCustomer.State = 1 Then rsCustomer.Close
            'Sort records descending
106         rsCustomer.Open "Select * from tblCustomer Order By Code desc"
108         Call autoNumber
            'Set DataGrid1.DataSource = rsCustomer
            'Adjusting the width of Fields on Datagird
            '112         DataGrid1.Width = Me.Width
            '114         DataGrid1.Columns(0).Width = 0
            '116         DataGrid1.Columns(1).Width = 550
            '118         DataGrid1.Columns(4).Width = 950
            '120         DataGrid1.Columns(5).Width = 4000
            '122         DataGrid1.Columns(7).Width = 2000
            '124         DataGrid1.Columns(8).Width = 1100
110         ClearControls
112         dtBirthday.Visible = True ' birthday
114         btnAdd.Caption = "&Save"
116         btnClose.Caption = "&Cancel"
            txtID1Number.Locked = False
118         txtLastname.Locked = False
120         txtFirstname.Locked = False
122         txtMI.Locked = False
124         txtAddress.Locked = False
126         cbCollector.Locked = False
128         txtRemarks.Locked = False
130         txtFBAccount.Locked = False
132         txtEmail.Locked = False
134         txtBusiness.Locked = False
136         txtAge.Locked = False
138         dtBirthday.Enabled = True
140         txtGender.Locked = False
142         txtPhone.Locked = False
144         txtNationality.Locked = False
146         txtMarital.Locked = False
148         txtID.Locked = False
150         txtIncome.Locked = False
152         txtExpenses.Locked = False
154         txtPurpose.Locked = False
156         txtCollateral.Locked = False
158         cbCollector.Enabled = True
                            txtID1Number.Locked = False
                            txtID2Number.Locked = False
                            txtID2IssuedDate.Locked = False
                            txtID2ExpiryDate.Locked = False
                            txtID2IssuedBy.Locked = False
160         DataGrid1.Enabled = False
162         txtLastname.SetFocus
        Else

            'Check if any required fields is blank.
164         If Trim$(txtLastname.Text) = "" Or Trim$(txtFirstname.Text) = "" Or Trim$(txtMI.Text) = "" Or Trim$(txtAddress.Text) = "" Or cbCollector.Text = "" Or Trim$(txtRemarks.Text) = "" Then
                'If there is a blank in any required fields . This message box will display.
166             MsgBox "All fields are required.", vbInformation, "Webplus Lending Corporation"
            Else

                'Ask if the you are ready to save this record to database.
168             If rsCustomer.State = 1 Then rsCustomer.Close
170             rsCustomer.Open "Select * from tblCustomer where MiddleInitial = '" & txtMI.Text & "' and Lastname = '" & txtLastname.Text & "' and Firstname = '" & txtFirstname.Text & "'"

172             If rsCustomer.RecordCount <> 0 Then
                    'If there is a duplicate record. This message box will show
174                 MsgBox "Account already exist", vbInformation, "Webplus Lending Corporation"
176                 txtFirstname.SetFocus
                Else

                    'New Record is saved to database
178                 If rsCustomer.State = 1 Then rsCustomer.Close
                    'Sort records descending
180                 rsCustomer.Open "Select * from tblCustomer Order By Code desc"

182                 If MsgBox("Are you sure you want to add new Record?", vbQuestion + vbYesNo, "Webplus Lending Corporation") = vbYes Then
184                     DataGrid1.Refresh
186                     Call autoNumber

188                     With rsCustomer
190                         .AddNew
192                         !code = txtCode.Text
                            !MarkCICReporting = chkForCIC.Value
                            '!ID1Type = ComID1Type.ItemData(ComID1Type.ListIndex)
                            
                             ' Set ID1Type from ComID1Type combo box and ensure it is selected correctly.
                        Dim selectedValue As Variant

                        ' Get the selected value safely
                        selectedValue = ComID1Type.ListIndex

                        ' Check if a valid item is selected
                        If ComID1Type.ListIndex <> -1 Then

                            ' Check if the selected value is not null and not an empty string
                            If Not IsNull(selectedValue) And Trim(selectedValue) <> "" Then
                                !ID1Type = ComID1Type.ItemData(ComID1Type.ListIndex)
                            End If
                        End If
                            
                            !ID1Number = Trim$(txtID1Number.Text)
                            '!ID2Type = ComID2Type.ItemData(ComID2Type.ListIndex)
                            
                             selectedValue = ComID2Type.ListIndex

                        '= ComID2Type.ItemData(ComID2Type.ListIndex)
                        ' Check if a valid item is selected
                        If ComID2Type.ListIndex <> -1 Then

                            ' Check if the selected value is not null and not an empty string
                            If Not IsNull(selectedValue) And Trim(selectedValue) <> "" Then
                                !ID2Type = ComID2Type.ItemData(ComID2Type.ListIndex)
                            End If
                        End If
                            
                            
                            !ID2Number = Trim$(txtID2Number.Text)

' Check if the input in txtID2IssuedDate is a valid date
    If IsDate(txtID2IssuedDate.Text) Then
        ' If valid, convert it to a date and assign it to ID2IssuedDate
        !ID2IssuedDate = CDate(txtID2IssuedDate.Text)
    Else
        ' If not valid, assign an empty string or handle accordingly
        !ID2IssuedDate = Null ' or "" depending on your database field type
    End If
    
    If IsDate(txtID2ExpiryDate.Text) Then
        ' If valid, convert it to a date and assign it to ID2IssuedDate
        !ID2ExpiryDate = CDate(txtID2ExpiryDate.Text)
    Else
        ' If not valid, assign an empty string or handle accordingly
        !ID2ExpiryDate = Null ' or "" depending on your database field type
    End If
    
                            !ID2IssuedBy = Trim$(txtID2IssuedBy.Text)
                            
194                         !lastname = Trim$(txtLastname.Text)
196                         !firstname = Trim$(txtFirstname.Text)
198                         !middleinitial = txtMI.Text
200                         !Address = Trim$(txtAddress.Text)
202                         !CollectorCode = cbCollector.Text
204                         !Collector = txtCLastname.Text
206                         !Amortization = "0.00"
208                         !Balance = "0"
210                         !remarks = Trim$(txtRemarks.Text)
212                         !User = txtUser.Text
214                         !CollectorFirstname = txtCFirstname
216                         !FbAccount = txtFBAccount.Text
218                         !EmailAddress = txtEmail
220                         !business = txtBusiness
222                         !Age = txtAge
224                         !Birthday = dtBirthday
226                         !Gender = txtGender
228                         !PhoneNumber = (txtPhone)
230                         !Nationality = txtNationality
232                         !MaritalStatus = txtMarital
234                         !IdDocument = txtID
                            'TODO: changes new fields
236                         !Purpose = txtPurpose
238                         !Collateral = txtCollateral
240                         !income = Val(txtIncome.Text)
242                         !Expense = Val(txtExpenses)
                            !LatePaymentsCount = 0
                            !LatePaymentPoints = 382.5
244                         .Update
                        End With

246                     DataGrid1.Refresh

248                     If rsCustomer.State = 1 Then rsCustomer.Close
                        'Sort records descending
250                     rsCustomer.Open "Select * from tblCustomer Order By Code desc"
252                     Call autoNumber
254                     txtSearch.Enabled = True
                        '  Unload Me
256                     frm_Customer.lblUser.Caption = MDIform1.lblusername.Caption
258                     frm_Customer.txtUser.Text = MDIform1.lblusername.Caption
260                     Me.Show
262                     btnClose_Click
                    End If
                End If
            End If
        End If

        '<EhFooter>
        Exit Sub

btnAdd_Click_Err:
        ErrReport Err.Description, "Please call brayan immediately 0915-891-8530 LendingClientV2.frm_Customer.btnAdd_Click", Erl

        Resume Next

        '</EhFooter>

End Sub

Private Sub btnClose_Click()

        '<EhHeader>
        On Error GoTo btnClose_Click_Err

        'TxtLog "Entered btnClose_Click"
        '</EhHeader>

100     txtSearch.Enabled = True

102     If btnClose.Caption = "&Close" Then
104         Unload Me
106         MDIform1.Picture1.Visible = True
        Else
            ' txtCode.Text = ""
108         txtLastname = ""
110         txtFirstname = ""
112         txtMI.Text = ""
114         txtAddress.Text = ""
116         txtBalance.Text = ""
118         txtCLastname.Text = ""
120         txtIncome.Text = ""
122         cbCollector.Text = ""
140         txtRemarks.Text = ""
142         lblCode.Caption = ""
            txtFBAccount = ""
            txtEmail = ""
            txtBusiness = ""
            txtAge = ""
            txtPurpose = ""
            txtCollateral = ""
            txtIncome.Text = ""
            txtExpenses = ""
            txtGender = ""
            txtPhone = ""
            txtNationality = ""
            txtMarital = ""
            txtID = ""
144         txtBalance.Enabled = False
            '146         txtRemarks.Enabled = False
148         btnClose.Caption = "&Close"
150         btnEdit.Caption = "&Edit"
152         btnEdit.Enabled = False
154         btnAdd.Caption = "&Add"
156         btnAdd.Enabled = True
158         btnReverse.Enabled = False
160         DataGrid1.Enabled = True
162         DataGrid1.Refresh
164         txtCode.Text = lblAuCode.Caption
            '166         If rsCustomer.State = 1 Then rsCustomer.Close
            '            'Sort records descending
            '168         rsCustomer.Open "Select top 10 * from tblCustomer Order By Code desc"
            '170         Set DataGrid1.DataSource = rsCustomer
            '172         DataGrid1.Width = Me.Width
            '174         DataGrid1.Columns(0).Width = 0
            '176         DataGrid1.Columns(1).Width = 550
            '178         DataGrid1.Columns(4).Width = 950
            '180         DataGrid1.Columns(5).Width = 4000
            '182         DataGrid1.Columns(7).Width = 2000
            '184         DataGrid1.Columns(8).Width = 1100
        End If

        '<EhFooter>
        'TxtLog "Exited btnClose_Click"
        Exit Sub

btnClose_Click_Err:
        ErrReport Err.Description, _
            "LendingClientV2.frm_Customer.btnClose_Click", _
            Erl

        Resume Next

        '</EhFooter>

End Sub

Private Sub SelectStoredDataComboID1Type(ID1Type As String)
            '==================================================================
            ' Assuming you have a stored value for ID1Type
            Dim storedID1Type As String

            storedID1Type = rsCustomer!ID1Type ' Get the stored value from recordset

            ' Select the stored value in ComID1Type ComboBox
            With ComID1Type
                .ListIndex = -1 ' Reset selection first

                Dim i As Integer

                ' Loop through items to find and select the stored value
                For i = 0 To .ListCount - 1

                    If .ItemData(i) = _
                        Val(storedID1Type) Then
                        .ListIndex = i ' Set the index to the found item

                        Exit For

                    End If

                Next i

            End With

            '-------------------------------------------
            End Sub

Private Sub SelectStoredDataComboID2Type(ID2Type As String)
            '==================================================================
            ' Assuming you have a stored value for ID1Type
            Dim storedID2Type As String

            storedID2Type = rsCustomer!ID2Type ' Get the stored value from recordset

            ' Select the stored value in ComID1Type ComboBox
            With ComID2Type
                .ListIndex = -1 ' Reset selection first

                Dim i As Integer

                ' Loop through items to find and select the stored value
                For i = 0 To .ListCount - 1

                    If .ItemData(i) = _
                        Val(storedID2Type) Then
                        .ListIndex = i ' Set the index to the found item

                        Exit For

                    End If

                Next i

            End With

            '-------------------------------------------
            End Sub

Private Sub btnEdit_Click()

        '<EhHeader>
        On Error GoTo btnEdit_Click_Err

        '</EhHeader>

        txtSearch.Enabled = False

        If btnEdit.Caption = "&Edit" Then
            btnEdit.Caption = "&Update"
            'For ComID1Type
            '------------------------------------------------------
            ' Load data into ComID1Type and select stored value
            LoadDataComboID1Type

            If Not IsNull(rsCustomer!ID1Type) Then
                SelectStoredDataComboID1Type (rsCustomer!ID1Type)
            End If

            '------------------------------------------------------
            'For ComID2Type
            '------------------------------------------------------
            ' Load data into ComID1Type and select stored value
            LoadDataComboID2Type

            If Not IsNull(rsCustomer!ID2Type) Then
                SelectStoredDataComboID2Type (rsCustomer!ID2Type)
            End If

            '------------------------------------------------------
            ' Enable text boxes for editing
            'ClearControls dont use no need to clear data for editing
            txtLastname.Enabled = True
            txtFirstname.Enabled = True
            txtID1Number.Enabled = True
            txtID1Number.Locked = False
            txtMI.Enabled = True
            txtAddress.Enabled = True
            cbCollector.Enabled = True
            txtRemarks.Enabled = True
            ' Unlock fields for editing
            txtLastname.Locked = False
            txtFirstname.Locked = False
            txtMI.Locked = False
            txtAddress.Locked = False
            cbCollector.Locked = False
            txtRemarks.Locked = False
            txtFBAccount.Locked = False
            txtEmail.Locked = False
            txtBusiness.Locked = False
            txtAge.Locked = False
            dtBirthday.Enabled = True
            txtGender.Locked = False
            txtPhone.Locked = False
            txtNationality.Locked = False
            txtMarital.Locked = False
            txtID.Locked = False
            txtIncome.Locked = False
            txtExpenses.Locked = False
            txtPurpose.Locked = False
            txtCollateral.Locked = False
            cbCollector.Enabled = True
            txtID1Number.Locked = False
            txtID2Number.Locked = False
            txtID2IssuedDate.Locked = False
            txtID2ExpiryDate.Locked = False
            txtID2IssuedBy.Locked = False
            DataGrid1.Enabled = False
            dtBirthday.Visible = True ' Show birthday field
            ' Set focus to Last Name field for user convenience.
            txtLastname.SetFocus
        Else

            If rsCustomer.State = 1 Then rsCustomer.Close
            rsCustomer.Open "Select * from tblCustomer where Code = " & txtCode.Text & ""

            If IsEmpty(txtLastname.Text) Or IsEmpty(txtFirstname.Text) Or IsEmpty(txtMI.Text) Or IsEmpty(txtAddress.Text) Or IsEmpty(cbCollector.Text) Or IsEmpty(txtRemarks.Text) Then
                MsgBox "All fields are required!", vbInformation, "Webplus Lending Corporation"
                Call Customer
                Set DataGrid1.DataSource = rsCustomer
            ElseIf txtCode.Text = lblCode.Caption Then

                If MsgBox("Are you sure you want to update this record?", vbQuestion + vbYesNo, "Webplus Lending Corporation") = vbYes Then

                    ' Updates the desired customer record to database.
                    With rsCustomer
                        !lastname = txtLastname.Text
                        !MarkCICReporting = chkForCIC.Value

                        ' Set ID1Type from ComID1Type combo box and ensure it is selected correctly.
                        Dim selectedValue As Variant

                        ' Get the selected value safely
                        selectedValue = ComID1Type.ListIndex

                        ' Check if a valid item is selected
                        If ComID1Type.ListIndex = -1 Then
                            !ID1Type = ""
                        Else
                            ' Check if the selected value is not null and not an empty string
                           If Not IsNull(selectedValue) And Trim(selectedValue) <> "" Then
                                !ID1Type = ComID1Type.ItemData(ComID1Type.ListIndex)
                            End If
                        End If

                     'If ComID1Type.ListIndex <> 1 Then

                            ' Check if the selected value is not null and not an empty string
                          ' If Not IsNull(selectedValue) And Trim(selectedValue) <> "" Then
                              '  !ID1Type = ComID1Type.ItemData(ComID1Type.ListIndex)
                         '   End If
                      '  End If

                        !ID1Number = (txtID1Number.Text)
                        
                        selectedValue = ComID2Type.ListIndex

                        '= ComID2Type.ItemData(ComID2Type.ListIndex)
                        ' Check if a valid item is selected
                        If ComID2Type.ListIndex = -1 Then
                                 !ID2Type = ""
                        Else
                            ' Check if the selected value is not null and not an empty string
                            If Not IsNull(selectedValue) And Trim(selectedValue) <> "" Then
                                !ID2Type = ComID2Type.ItemData(ComID2Type.ListIndex)
                            End If
                        End If

                        !ID2Number = (txtID2Number.Text)

                        ' Check if the input in txtID2IssuedDate is a valid date
                        If IsDate(txtID2IssuedDate.Text) Then
                            ' If valid, convert it to a date and assign it to ID2IssuedDate
                            !ID2IssuedDate = CDate(txtID2IssuedDate.Text)
                        Else
                            ' If not valid, assign an empty string or handle accordingly
                            !ID2IssuedDate = Null ' or "" depending on your database field type
                        End If

                        If IsDate(txtID2ExpiryDate.Text) Then
                            ' If valid, convert it to a date and assign it to ID2IssuedDate
                            !ID2ExpiryDate = CDate(txtID2ExpiryDate.Text)
                        Else
                            ' If not valid, assign an empty string or handle accordingly
                            !ID2ExpiryDate = Null ' or "" depending on your database field type
                        End If

                        !ID2IssuedBy = Trim$(txtID2IssuedBy.Text)
                        !firstname = txtFirstname.Text
                        !middleinitial = txtMI.Text
                        !Address = txtAddress.Text
192                     !Collector = txtCLastname.Text
194                     !remarks = txtRemarks.Text
196                     !CollectorFirstname = txtCFirstname
198                     !CollectorCode = cbCollector.Text
                        !FbAccount = txtFBAccount.Text
                        !EmailAddress = Trim$(txtEmail.Text) ' Ensure .Text is used for string values.
                        !business = Trim$(txtBusiness.Text)
                        !Age = Val(txtAge.Text)
                        !Birthday = dtBirthday.Value ' Use .Value for date fields.
                        !Gender = Trim$(txtGender.Text)
                        !PhoneNumber = Trim$(txtPhone.Text)
                        !Nationality = Trim$(txtNationality.Text)
                        !MaritalStatus = Trim$(txtMarital.Text)
                        !IdDocument = Trim$(txtID.Text)
                        ' TODO: changes new fields.
                        !Purpose = Trim$(txtPurpose.Text)
                        !Collateral = Trim$(txtCollateral.Text)
                        ' Convert income and expenses to numeric values.
                        !income = Val(txtIncome.Text)
                        !Expense = Val(txtExpenses.Text)
                        .Update ' Commit changes to database.
                    End With

                    dtBirthday.Enabled = False ' Disable birthday field after update.

                    ' Updating records of Customer on table Loans based on Customer Code.
                    If rsLoan.State = 1 Then rsLoan.Close
                    rsLoan.Open "Select * from tblLoan where Code= " & rsCustomer!code & " and (Status='Good' or Status='Full Paid') order by LoanID ASC"

                    If rsLoan.RecordCount <> 0 Then
                        rsLoan.MoveLast

                        With rsLoan
                            !Customer = txtLastname.Text
                            !firstname = txtFirstname.Text
                            !CollectorCode = cbCollector.Text
                            !Collector = txtCLastname.Text
                            !CollectorFname = txtCFirstname
                            .Update
                            .MoveNext
                        End With

                    End If

                    ' Re-enable search functionality and close form after update.
                    txtSearch.Enabled = True
                    Me.Show
                    btnClose_Click
                    'ClearControls
                End If
            End If
        End If

        '<EhFooter>
        Exit Sub

btnEdit_Click_Err:
        ErrReport Err.Description, "Please call brayan immediately 0915-891-8530 LendingClientV2.frm_Customer.btnEdit_Click", Erl

        Resume Next

        '</EhFooter>

End Sub
'Private Sub btnEdit_Click()
'
'        '<EhHeader>
'        On Error GoTo btnEdit_Click_Err
'
'        '</EhHeader>
'
'100     txtSearch.Enabled = False
'
'102     If btnEdit.Caption = "&Edit" Then
'104         btnEdit.Caption = "&Update"
'            LoadDataComboID1Type
'106         txtLastname.Enabled = True
'108         txtFirstname.Enabled = True
'            txtIdentification1Number.Enabled = True
'            txtIdentification1Number.Locked = False
'110         txtMI.Enabled = True
'112         txtAddress.Enabled = True
'114         cbCollector.Enabled = True
'116         txtRemarks.Enabled = True
'118         txtLastname.Locked = False
'120         txtFirstname.Locked = False
'122         txtMI.Locked = False
'124         txtAddress.Locked = False
'126         cbCollector.Locked = False
'128         txtRemarks.Locked = False
'130         txtFBAccount.Locked = False
'132         txtEmail.Locked = False
'134         txtBusiness.Locked = False
'136         txtAge.Locked = False
'138         dtBirthday.Enabled = True
'140         txtGender.Locked = False
'142         txtPhone.Locked = False
'144         txtNationality.Locked = False
'146         txtMarital.Locked = False
'148         txtID.Locked = False
'150         txtIncome.Locked = False
'152         txtExpenses.Locked = False
'154         txtPurpose.Locked = False
'156         txtCollateral.Locked = False
'            'cbCollector.Locked = False
'158         cbCollector.Enabled = True
'160         DataGrid1.Enabled = False
'            dtBirthday.Visible = True ' birthday
'162         txtLastname.SetFocus
'164         DataGrid1.Enabled = False
'        Else
'
'166         If rsCustomer.State = 1 Then _
'                rsCustomer.Close
'168         rsCustomer.Open _
'                "Select * from tblCustomer where Code = " _
'                & txtCode.Text & ""
'
'170         If txtLastname.Text = "" Or _
'                txtFirstname.Text = "" Or _
'                txtMI.Text = "" Or _
'                txtAddress.Text = "" Or _
'                cbCollector.Text = "" Or _
'                txtRemarks.Text = "" Then
'172             MsgBox _
'                    "All fields are required!", _
'                    vbInformation, _
'                    "Webplus Lending Corporation"
'174             Call Customer
'176             Set DataGrid1.DataSource = _
'                    rsCustomer
'178         ElseIf txtCode.Text = _
'                lblCode.Caption Then
'
'180             If MsgBox( _
'                    "Are you sure you want to update this record?", _
'                    vbQuestion + vbYesNo, _
'                    "Webplus Lending Corporation") _
'                    = vbYes Then
'LoadDataComboID1Type
'                    'Updates the desired customer record to database
'182                 With rsCustomer
'184                     !lastname = _
'                            txtLastname.Text
'                        !MarkCICReporting = chkForCIC.Value
'                        !ID1Type = ComID1Type.ItemData(ComID1Type.ListIndex)
'                        !ID1Number = Trim$(txtIdentification1Number.Text)
'186                     !firstname = _
'                            txtFirstname.Text
'188                     !middleinitial = _
'                            txtMI.Text
'190                     !Address = txtAddress.Text
'192                     !Collector = _
'                            txtCLastname.Text
'194                     !remarks = txtRemarks.Text
'196                     !CollectorFirstname = _
'                            txtIncome.Text
'198                     !CollectorCode = _
'                            cbCollector.Text
'200                     !FbAccount = _
'                            txtFBAccount.Text
'202                     !EmailAddress = txtEmail
'204                     !business = txtBusiness
'206                     !Age = txtAge
'208                     !Birthday = dtBirthday
'210                     !Gender = txtGender
'212                     !PhoneNumber = (txtPhone)
'214                     !Nationality = _
'                            txtNationality
'216                     !MaritalStatus = _
'                            txtMarital
'218                     !IdDocument = txtID
'                        'TODO: changes new fields
'220                     !Purpose = txtPurpose
'222                     !Collateral = _
'                            txtCollateral
'224                     !income = Val( _
'                            txtIncome.Text)
'226                     !Expense = Val( _
'                            txtExpenses)
'228                     .Update
'                    End With
'
'                    dtBirthday.Enabled = False ' birthday
'
'                    'Updating records of Customer on table Loans based on Customer Code
'230                 If rsLoan.State = 1 Then _
'                        rsLoan.Close
'232                 rsLoan.Open _
'                        "Select * from tblLoan where Code =  " _
'                        & rsCustomer!code & _
'                        "  and (Status = 'Good' or Status = 'Full Paid') order by LoanID ASC"
'
'234                 If rsLoan.recordCount <> 0 _
'                        Then
'236                     rsLoan.MoveLast
'238                     rsLoan!Customer = _
'                            txtLastname.Text
'240                     rsLoan!firstname = _
'                            txtFirstname.Text
'242                     rsLoan!CollectorCode = _
'                            cbCollector.Text
'244                     rsLoan!Collector = _
'                            txtCLastname.Text
'246                     rsLoan!CollectorFname = _
'                            txtIncome.Text
'248                     rsLoan.Update
'250                     rsLoan.MoveNext
'                    End If
'
'252                 txtSearch.Enabled = True
'254                 Me.Show
'256                 btnClose_Click
'                End If
'
'            Else
'            End If
'        End If
'
'        '<EhFooter>
'        Exit Sub
'
'btnEdit_Click_Err:
'        ErrReport Err.Description, _
'            "Please call brayan immediately 0915-891-8530 LendingClientV2.frm_Customer.btnEdit_Click", _
'            Erl
'
'        Resume Next
'
'        '</EhFooter>
'
'End Sub

Private Sub btnReverse_Click()

        '<EhHeader>
        On Error GoTo btnReverse_Click_Err

        'TxtLog "Entered btnReverse_Click"
        '</EhHeader>

100     txtSearch.Enabled = False

102     If btnReverse.Caption = "&Edit" Then
104         btnReverse.Caption = "&Update"
106         txtLastname.Enabled = True
108         txtFirstname.Enabled = True
110         txtMI.Enabled = True
112         txtAddress.Enabled = True
114         cbCollector.Enabled = True
116         txtRemarks.Enabled = True
118         DataGrid1.Enabled = False
        Else

            'reverse save
120         If rsCustomer.State = 1 Then _
                rsCustomer.Close
122         rsCustomer.Open _
                "Select * from tblCustomer where Code =" _
                & Val(txtCode.Text) & ""

            'check pud ani kung naa pa bay active loan ang customer?
            'possible ba kaha na ma zero ang iyaha balance bisag naa pa siyay active loan?
124         If txtLastname.Text = "" Or _
                txtFirstname.Text = "" Or _
                txtMI.Text = "" Or _
                txtAddress.Text = "" Or _
                cbCollector.Text = "" Or _
                txtRemarks.Text = "" Then
126             MsgBox _
                    "All fields are required!", _
                    vbInformation, _
                    "Webplus Lending Corporation"
128             Call Customer
130             Set DataGrid1.DataSource = _
                    rsCustomer
132         ElseIf rsCustomer!Balance <> 0 Then
134             MsgBox _
                    "This customer has remaining balance.Unable to reverse this customer record", _
                    vbInformation, _
                    "Webplus Lending Corporation"
136             Call Customer
138             Set DataGrid1.DataSource = _
                    rsCustomer
140         ElseIf rsCustomer!Status = _
                "Reversed" Then
142             MsgBox _
                    "This Customer is already reversed"
144             Call Customer
146             Set DataGrid1.DataSource = _
                    rsCustomer
148         ElseIf txtCode.Text = _
                lblCode.Caption Then

150             If MsgBox( _
                    "Are you sure to Reverse this record?", _
                    vbQuestion + vbYesNo, _
                    "Webplus Lending Corporation") _
                    = vbYes Then

152                 With rsCustomer
                        '!lastname = txtLastName.Text
                        '!firstname = txtFirstName.Text
                        '!MiddleInitial = txtMI.Text
                        '!Address = txtAddress.Text
                        '!Collector = cbCollector.Text
154                     !remarks = txtRemarks.Text
156                     !Status = "Reversed"
158                     .Update
                    End With

160                 txtSearch.Enabled = True
162                 frm_Customer.lblUser.Caption _
                        = _
                        MDIform1.lblusername.Caption
164                 frm_Customer.txtUser.Text = _
                        MDIform1.lblusername.Caption
166                 Me.Show
168                 btnClose_Click
                End If
            End If
        End If

        '<EhFooter>
        'TxtLog "Exited btnReverse_Click"
        Exit Sub

btnReverse_Click_Err:
        ErrReport Err.Description, _
            "LendingClientV2.frm_Customer.btnReverse_Click", _
            Erl

        Resume Next

        '</EhFooter>

End Sub

Private Sub cbCollector_Click()

        '<EhHeader>
        On Error GoTo cbCollector_Click_Err

        'TxtLog "Entered cbCollector_Click"
        '</EhHeader>
100     If rsCollector.State = 1 Then _
            rsCollector.Close
102     rsCollector.Open _
            "Select * from tblCollector where Code = " _
            & cbCollector.Text & " "

104     If rsCollector.RecordCount <> 0 Then
            'txtCLastname.Text = rsCollData!lastname & "," & rsCollData!firstname
106         txtCLastname.Text = _
                rsCollector!lastname
108         txtCFirstname.Text = _
                rsCollector!firstname
        End If

110     If rsCollData.State = 1 Then _
            rsCollData.Close
112     rsCollData.Open _
            "Select * from tblColl_Data where Code = " _
            & cbCollector.Text & _
            " order by DateEmployed DESC"

114     If rsCollData.RecordCount <> 0 Then
116         rsCollData.MoveFirst
118         txtCLastname.Text = _
                rsCollector!lastname
            'txtCLastname.Text = rsCollData!lastname & "," & rsCollData!firstname
120         txtCFirstname.Text = _
                rsCollector!firstname
        Else
122         txtCLastname.Text = ""
124         txtIncome.Text = ""
        End If

        '<EhFooter>
        'TxtLog "Exited cbCollector_Click"
        Exit Sub

cbCollector_Click_Err:
        ErrReport Err.Description, _
            "LendingClientV2.frm_Customer.cbCollector_Click", _
            Erl

        Resume Next

        '</EhFooter>

End Sub

Private Sub cbCollector_KeyDown(KeyCode As _
    Integer, Shift As Integer)

        '<EhHeader>
        On Error GoTo cbCollector_KeyDown_Err

        'TxtLog "Entered cbCollector_KeyDown"
        '</EhHeader>
        '  KeyCode = 0
100     If KeyCode = 13 Then
            'Call additems
        End If

        '<EhFooter>
        'TxtLog "Exited cbCollector_KeyDown"
        Exit Sub

cbCollector_KeyDown_Err:
        ErrReport Err.Description, _
            "LendingClientV2.frm_Customer.cbCollector_KeyDown", _
            Erl

        Resume Next

        '</EhFooter>

End Sub

Private Sub cbCollector_KeyPress(KeyAscii As _
    Integer)

        '<EhHeader>
        On Error GoTo cbCollector_KeyPress_Err

        'TxtLog "Entered cbCollector_KeyPress"
        '</EhHeader>
100     If KeyAscii = 13 Then
            ' Call additems
102         txtRemarks.SetFocus
104     ElseIf KeyAscii = 40 Then

            ' txtRemarks.SetFocus
106         If rsCollector.State = 1 Then _
                rsCollector.Close
108         rsCollector.Open _
                "Select * from tblCollector "
110         cbCollector.Clear

112         If rsCollector.RecordCount <> 0 Then

114             Do While Not rsCollector.EOF
116                 cbCollector.AddItem _
                        rsCollector!lastname
118                 rsCollector.MoveNext
                Loop

            End If

        Else
120         KeyAscii = 0
        End If

        '<EhFooter>
        'TxtLog "Exited cbCollector_KeyPress"
        Exit Sub

cbCollector_KeyPress_Err:
        ErrReport Err.Description, _
            "LendingClientV2.frm_Customer.cbCollector_KeyPress", _
            Erl

        Resume Next

        '</EhFooter>

End Sub
'Sub Search()
'If rsCustomer.State = 1 Then rsCustomer.Close
'rsCustomer.Open "Select * from tblCustomer where Code = '" & lblCode.Caption & "'"
    '         Set DataGrid1.DataSource = rsCustomer
'End Sub

Private Sub cmdAdditionalCIC_Click()
    frmCICMain.Show
End Sub

Private Sub cmdClear_Click()
ComID1Type.Clear

End Sub

Private Sub cmdClear1_Click()
    ComID2Type.Clear
End Sub

Private Sub cmdComputeCredit_Click()

        '<EhHeader>
        On Error GoTo cmdComputeCredit_Click_Err

        '</EhHeader>
        'Get code customer
        Dim CustomerCode As Integer

        cmdComputeCredit.Enabled = False
100     CustomerCode = txtCode
        'search in loans
102     Call Customer
104     Call Loan
106     Call payment

        'Call AmortizationSchedule
        'Soloution Marking late payments version 2 to make it faster
        '-------------------------------
108     If rsCustomer.State = 1 Then _
            rsCustomer.Close
        'all records in loan table
110     rsCustomer.Open _
            "  UPDATE tblCustomer SET tblCustomer.LatePaymentPoints = 382.5, tblCustomer!LatePaymentsCount = 0 WHERE code = " _
            & CustomerCode & "  ;"

        'mark late payments ALL by maturity
112     If rsPayment.State = 1 Then _
            rsPayment.Close
114     rsPayment.Open _
            " UPDATE tblPayment SET tblPayment.late = True WHERE (tblPayment.Date)>([tblPayment]![Maturity]) and [tblPayment]![Maturity] IS NOT NULL;"

        Dim ctr As Currency

        ' Access Loan Table Status Good
116     If rsLoan.State = 1 Then rsLoan.Close
        'all records in loan table that are active
118     rsLoan.Open _
            " Select * from tblLoan where loantype <>2 and (status = 'Good' or status = 'Full Paid') and code = " _
            & CustomerCode & _
            " order by loanid ASC  "

        'rsLoan.Open "Select * from tblLoan where code = 3344"
        ' data 1796 total loans good status
120     If rsLoan.RecordCount = 0 Then
122         MsgBox " no loans found pls. check."
            cmdComputeCredit.Enabled = True

            Exit Sub

        End If

124     rsLoan.MoveFirst

        Dim PauseTime, Start, Finish, TotalTime

126     Start = Timer

128     For ctr = 1 To rsLoan.RecordCount

            'frm_Customer.Print ctr & "=" & rsLoan.RecordCount
            Dim LoanID As Long

            '130         frm_Customer.Print ctr, rsLoan.RecordCount, Start, Round((ctr / rsLoan.RecordCount) * 100) & " %", TotalTime / 60 & "mins"
            'get loan id for basis for all payments that a good in status
132         LoanID = rsLoan!LoanID
134         Call GetAmortizationDate( _
                rsLoan!LoanID)
136         rsLoan.MoveNext
138         frm_Customer.Cls
            ''''''''''''''''''''''''''''''''''''
140         Finish = Timer    ' Set end time.
142         TotalTime = Finish - Start
        Next

        '-----------------------------------------------------------------
144     Finish = Timer    ' Set end time.
146     TotalTime = Finish - Start    ' Calculate total time.

        Dim SearchVar As String

148     SearchVar = txtSearch
150     txtSearch = "a"
152     txtSearch = SearchVar
154     txtSearch.BackColor = vbYellow
        cmdComputeCredit.Enabled = True

        '<EhFooter>
        Exit Sub

cmdComputeCredit_Click_Err:
        ErrReport Err.Description, _
            "Please call brayan immediately 0915-891-8530 LendingClientV2.frm_Customer.cmdComputeCredit_Click", _
            Erl

        Resume Next

        '</EhFooter>

End Sub

Private Sub _
    cmdInitializeLatePaymentsPoints_Click()

    'Soloution Marking Pastdue loans
    Dim ctr As Currency

    ' Access Loan Table
    ' for loan and payments table basis for auditing
    Call Customer

    If rsCustomer.State = 1 Then rsCustomer.Close
    'all records in loan table
    rsCustomer.Open "UPDATE tblCustomer " & _
        "SET tblCustomer.LatePaymentPoints = 382.5, " _
        & "tblCustomer!LatePaymentsCount = 0;"
    Call payment
    'If rsPayment.State = 1 Then rsPayment.Close
    'all records in loan table
    'rsPayment.Open "UPDATE tblPayment " & _
     "SET tblPayment.CheckIfLateFinish = False;"
    MsgBox ( _
        "Thank you we have Finished Processing Initial value for customer late payment points")
End Sub

Private Sub cmdMarkLate_Click()
    'Mark All late payments to true if payemnt date is not the same as the date in amortization schedule based on the loan date release
    ' Check fro sunday skip
    ' based on MarkpastdueLoans procudure and Disclosure2
    'aCTIVE LOAN OR GOOD STATUS LOANS
    Call MarkLatePayments2
End Sub

Private Sub cmdMarkLateFullyPaid_Click()

    'Call MarkLatePaymentsBasedOnPaymentTable
    'Call MarkLatePaymentsBasedOnPaymentTable2
    If rsPayment.State = 1 Then rsPayment.Close
    rsPayment.Open "UPDATE tblPayment " & _
        "SET tblPayment.late = True   " & _
        "WHERE ((tblPayment.Date>[tblPayment]![Maturity]) and [tblPayment]![Maturity] IS NOT NULL);"
    MsgBox _
        "Finish Marking late payments based on maturity date."
    '
    'Emergency loan remove markings in late
    '    If rsPayment.State = 1 Then rsPayment.Close
    '    rsPayment.Open "UPDATE tblPayment " & _
    '        "SET tblPayment.late = false , tblPayment.CheckIfLateFinish = false " _
    '        & _
    '        "WHERE ([tblPayment]![Maturity] IS NULL);"
    '    MsgBox _
    '        "Finish Marking late payments based on maturity date."
End Sub

Private Sub cmdMarkPastdueLoans_Click()
    'mark all the Pastdue loans compare the loan maturity date if there is a newer date of payment
    'Loan Date < Payment Date get max date from multiple payments for that loan
    Me.Enabled = False
    Call MarkPastdueLoans ' stored in the module
    Me.Enabled = True
End Sub

Private Sub cmdStatementOf_Click()

        'must pass chosen value to rep_cpr
        '<EhHeader>
        On Error GoTo cmdStatementOf_Click_Err

        'TxtLog "Entered cmdStatementOf_Click"
        '</EhHeader>
100     With rsCustomer
102         KITA.Caption = !code 'test
104         Unload rep_cpr
            'Load rep_cpr.Load(!code)
106         rep_cpr.Show
108         Call rep_cpr.pASScODE4SOA( _
                KITA.Caption)
        End With

        '<EhFooter>
        'TxtLog "Exited cmdStatementOf_Click"
        Exit Sub

cmdStatementOf_Click_Err:
        ErrReport Err.Description, _
            "LendingClientV2.frm_Customer.cmdStatementOf_Click", _
            Erl

        Resume Next

        '</EhFooter>

End Sub

Private Sub cmdZero_Click()

        '<EhHeader>
        On Error GoTo cmdZero_Click_Err

        'TxtLog "Entered cmdZero_Click"
        '</EhHeader>
100     If rsCustomer.State = 1 Then _
            rsCustomer.Close
        'Sort records descending
102     rsCustomer.Open _
            "Select * from tblCustomer Order By Code desc"

        Dim num As Integer

104     num = 1

106     Do While Not rsCustomer.EOF
            ' See if the title already includes a period.
108         rsCustomer!Balance = 0
110         rsCustomer.Update
            ' Move to the next record.
112         num = num + 1
114         rsCustomer.MoveNext
        Loop

116     rsCustomer.Close
118     conn.Close

        '<EhFooter>
        'TxtLog "Exited cmdZero_Click"
        Exit Sub

cmdZero_Click_Err:
        ErrReport Err.Description, _
            "LendingClientV2.frm_Customer.cmdZero_Click", _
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
            "LendingClientV2.frm_Customer.DataGrid1_KeyPress", _
            Erl

        Resume Next

        '</EhFooter>

End Sub

Private Sub DataGrid1_RowColChange(LastRow As Variant, ByVal LastCol As Integer)

    '<EhHeader>
    On Error GoTo DataGrid1_RowColChange_Err
    '</EhHeader>

    If rsCustomer.RecordCount = 0 Then
        ' No records to display
    Else
        With rsCustomer
            txtCode.Text = !code
            
            txtLastname.Text = !lastname
            lblLastname.Caption = !lastname
            txtFirstname.Text = !firstname
            txtCFirstname.Text = !firstname
            lblFirstname.Caption = !firstname
            txtMI.Text = !middleinitial
            txtAddress.Text = !Address
            cbCollector.Text = !CollectorCode
            lblCollector.Caption = !Collector
            txtCLastname.Text = !Collector
            txtIncome.Text = !income & ""
            txtExpenses.Text = !Expense & ""
            txtBalance.Text = !Balance & ""
            txtRemarks.Text = !remarks
            lblCode.Caption = !code
            txtFBAccount.Text = !FbAccount & ""
            txtEmail.Text = !EmailAddress & ""
            txtBusiness.Text = !business & ""
            txtAge.Text = !Age & ""

            If IsNull(!Birthday) Then
                dtBirthday.Visible = False
            Else
                dtBirthday.Value = !Birthday & ""
                dtBirthday.Visible = True
            End If

            txtGender.Text = !Gender & ""
            txtPhone.Text = !PhoneNumber & ""
            txtNationality.Text = !Nationality & ""
            txtMarital.Text = !MaritalStatus & ""
            txtID.Text = !IdDocument & ""
            txtPurpose.Text = !Purpose & ""
            txtCollateral.Text = !Collateral & ""

            chkForCIC.Value = IIf(!MarkCICReporting = -1, vbChecked, vbUnchecked)
            txtID1Number.Text = IIf(IsNull(!ID1Number), "", !ID1Number)
            
            ' Populate the ComID1Type ComboBox with description one specific data only
            If IsNull(!ID1Type) Then
                ComID1Type.Clear
            Else
                PopulateID1TypeCombo !ID1Type
            End If
            
               ' Populate the ComID2Type ComboBox with description one specific data only
            If IsNull(!ID2Type) Then
                ComID2Type.Clear
            Else
                PopulateID2TypeCombo !ID2Type
            End If
           
                        
       If Not IsNull(!ID2Number) Then
        txtID2Number.Text = !ID2Number
        Else
        txtID2Number.Text = ""
        End If
                        
                        
       If Not IsNull(!ID2IssuedDate) Then
        txtID2IssuedDate.Text = !ID2IssuedDate
        Else
        txtID2IssuedDate.Text = ""
        End If
    
       If Not IsNull(!ID2ExpiryDate) Then
       txtID2ExpiryDate.Text = !ID2ExpiryDate
        Else
        txtID2ExpiryDate.Text = ""
        End If
        
     If Not IsNull(!ID2IssuedBy) Then
       txtID2IssuedBy.Text = !ID2IssuedBy
        Else
        txtID2IssuedBy.Text = ""
        End If
    
            
            
        End With

        btnEdit.Enabled = True
        btnAdd.Enabled = False
        btnClose.Caption = "&Cancel"
        btnReverse.Enabled = True
        Call LoanCountCustomer
    End If

    '<EhFooter>
    Exit Sub

DataGrid1_RowColChange_Err:
    ErrReport Err.Description, _
        "Please call brayan immediately 0915-891-8530 LendingClientV2.frm_Customer.DataGrid1_RowColChange", _
        Erl

    Resume Next
    '</EhFooter>

End Sub

Private Sub PopulateID2TypeCombo(ID2Type As String)
    Const DB_PATH As String = "\\serverpc\lendingv2Melan\DB\jcashdb.mdb"
    Const DB_PASSWORD As String = "kim123"
    Dim DBConn As Object
    Dim rs As Object
    Dim sql As String

    ' Open database connection
    Set DBConn = CreateObject("ADODB.Connection")
    DBConn.Open "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & DB_PATH & ";Jet OLEDB:Database Password=" & DB_PASSWORD

    ' SQL query to get the description of the ID1Type
    sql = "SELECT Description FROM AIDTypeDomain WHERE Value = '" & ID2Type & "'"
    Set rs = CreateObject("ADODB.Recordset")
    rs.Open sql, DBConn

    ' Clear existing items in the ComboBox
    ComID2Type.Clear

    ' Populate ComboBox with the description
    If Not rs.EOF Then
        ComID2Type.AddItem rs.Fields("Description").Value
        ComID2Type.Text = rs.Fields("Description").Value
    End If

    ' Clean up
    rs.Close
    Set rs = Nothing
    DBConn.Close
    Set DBConn = Nothing
End Sub

Private Sub PopulateID1TypeCombo(ID1Type As String)
    Const DB_PATH As String = "\\serverpc\lendingv2Melan\DB\jcashdb.mdb"
    Const DB_PASSWORD As String = "kim123"
    Dim DBConn As Object
    Dim rs As Object
    Dim sql As String

    ' Open database connection
    Set DBConn = CreateObject("ADODB.Connection")
    DBConn.Open "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & DB_PATH & ";Jet OLEDB:Database Password=" & DB_PASSWORD

    ' SQL query to get the description of the ID1Type
    sql = "SELECT Description FROM AIdentificationTypeDomain WHERE Value = '" & ID1Type & "' ORDER BY Value"
    Set rs = CreateObject("ADODB.Recordset")
    rs.Open sql, DBConn

    ' Clear existing items in the ComboBox
    ComID1Type.Clear

    ' Populate ComboBox with the description
    If Not rs.EOF Then
        ComID1Type.AddItem rs.Fields("Description").Value
        ComID1Type.Text = rs.Fields("Description").Value
    End If

    ' Clean up
    rs.Close
    Set rs = Nothing
    DBConn.Close
    Set DBConn = Nothing
End Sub

'Private Sub DataGrid1_RowColChange(LastRow As _
'    Variant, ByVal LastCol As Integer)
'
'        '<EhHeader>
'        On Error GoTo DataGrid1_RowColChange_Err
'
'        '</EhHeader>
'
'100     txtCode.Text = rsCustomer!code
'
'102     If rsCustomer.recordCount = 0 Then
'            'if rsCustomer.
'        Else
'
'106         With rsCustomer
'108             txtCode.Text = !code
'1080            chkForCIC.Value = IIf(!MarkCICReporting = -1, vbChecked, vbUnchecked)
'110             txtLastname.Text = !lastname
'112             lblLastname.Caption = !lastname
'114             txtFirstname.Text = !firstname
'                txtCFirstname.Text = !firstname
'116             lblFirstname.Caption = !firstname
'118             txtMI.Text = !middleinitial
'120             txtAddress.Text = !Address
'122             cbCollector.Text = !CollectorCode
'124             lblCollector.Caption = !Collector
'126             txtCLastname.Text = !Collector
'128             txtIncome.Text = !income & ""
'130             txtExpenses = !Expense & ""
'132             txtBalance.Text = !Balance & ""
'134             txtRemarks.Text = !remarks & ""
'136             lblCode.Caption = !code
'138             txtFBAccount.Text = !FbAccount _
'                    & ""
'140             txtEmail = !EmailAddress & ""
'142             txtBusiness = !business & ""
'144             txtAge = !Age & ""
'
'146             If IsNull(!Birthday) Then
'148                 dtBirthday.Visible = False
'                Else
'150                 dtBirthday.Value = _
'                        !Birthday & ""
'152                 dtBirthday.Visible = True
'                End If
'
'154             txtGender = !Gender & ""
'156             txtPhone = !PhoneNumber & ""
'158             txtNationality = !Nationality & ""
'160             txtMarital = !MaritalStatus & ""
'162             txtID = !IdDocument & ""
'164             txtPurpose = !Purpose & ""
'166             txtCollateral = !Collateral & ""
'            End With
'
'168         btnEdit.Enabled = True
'170         btnAdd.Enabled = False
'172         btnClose.Caption = "&Cancel"
'            ' btnDelete.Enabled = True
'174         btnReverse.Enabled = True
'104         Call LoanCountCustomer
'        End If
'
'        '<EhFooter>
'        Exit Sub
'
'DataGrid1_RowColChange_Err:
'        ErrReport Err.Description, _
'            "Please call brayan immediately 0915-891-8530 LendingClientV2.frm_Customer.DataGrid1_RowColChange", _
'            Erl
'
'        Resume Next
'
'        '</EhFooter>
'
'End Sub



Private Sub Form_DblClick()

    If InputBox("GoTo ", "Enter PassWord") = _
        "14569" Then
        cmdMarkPastdueLoans.Visible = True
        cmdMarkLate.Visible = True
        cmdMarkLateFullyPaid.Visible = True
        cmdInitializeLatePaymentsPoints.Visible _
            = True
    End If

End Sub

Private Sub LoadDataComboID1Type()

' Constants for file paths and database connection
    Const DB_PATH As String = "\\serverpc\lendingv2Melan\DB\jcashdb.mdb"
    Const DB_PASSWORD As String = "kim123"

    Dim DBConn As Object
    Dim rs As Object
    
    
    ' Open database connection
    Set DBConn = CreateObject("ADODB.Connection")
    DBConn.Open _
        "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" _
        & DB_PATH & _
        ";Jet OLEDB:Database Password=" & _
        DB_PASSWORD

    Dim sql As String

    ' Initialize connection
    Set DBConn = New ADODB.Connection
    DBConn.Open "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & DB_PATH & ";Jet OLEDB:Database Password=" & DB_PASSWORD

    ' SQL query to select ID and description from your domain table
    sql = _
        "SELECT Value, Description FROM AIdentificationTypeDomain ORDER BY Value"
    Set rs = New ADODB.Recordset
    rs.Open sql, DBConn
    ' Clear existing items in the ComboBox
    ComID1Type.Clear

    ' Populate ComboBox with data from the database
    Do While Not rs.EOF
        ComID1Type.AddItem rs.Fields( _
            "Description").Value  ' Display description
        ComID1Type.ItemData(ComID1Type.NewIndex) = _
            rs.Fields("Value").Value  ' Store ID in ItemData
        rs.MoveNext
    Loop

    ' Clean up
    rs.Close
    Set rs = Nothing
    DBConn.Close
    Set DBConn = Nothing
    
End Sub

Private Sub LoadDataComboID2Type()

' Constants for file paths and database connection
    Const DB_PATH As String = "\\serverpc\lendingv2Melan\DB\jcashdb.mdb"
    Const DB_PASSWORD As String = "kim123"

    Dim DBConn As Object
    Dim rs As Object
    
    
    ' Open database connection
    Set DBConn = CreateObject("ADODB.Connection")
    DBConn.Open _
        "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" _
        & DB_PATH & _
        ";Jet OLEDB:Database Password=" & _
        DB_PASSWORD

    Dim sql As String

    ' Initialize connection
    Set DBConn = New ADODB.Connection
    DBConn.Open "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & DB_PATH & ";Jet OLEDB:Database Password=" & DB_PASSWORD

    ' SQL query to select ID and description from your domain table
    sql = _
        "SELECT Value, Description FROM AIDTypeDomain ORDER BY Value"
    Set rs = New ADODB.Recordset
    rs.Open sql, DBConn
    ' Clear existing items in the ComboBox
    ComID2Type.Clear

    ' Populate ComboBox with data from the database
    Do While Not rs.EOF
        ComID2Type.AddItem rs.Fields( _
            "Description").Value  ' Display description
        ComID2Type.ItemData(ComID2Type.NewIndex) = _
            rs.Fields("Value").Value  ' Store ID in ItemData
        rs.MoveNext
    Loop

    ' Clean up
    rs.Close
    Set rs = Nothing
    DBConn.Close
    Set DBConn = Nothing
    
End Sub


Private Sub Form_Load()

        '<EhHeader>
        On Error GoTo Form_Load_Err

        '</EhHeader>

        'Me.WindowState = 2
        'Calls connection to database
100     Call connect
        'Calls recordset for Customer table

102     Call Customer
        'Calls recordset for Collector table
104     Call Collector
106     Call payment
108     Call Loan
110     Call CollCode
112     Call CollData
114     Call addItems
116     Me.Show
118     Me.SetFocus
120     Me.WindowState = vbMaximized
'LoadDataComboID1Type
122     If rsCustomer.State = 1 Then _
            rsCustomer.Close
        'Sort records descending
124     rsCustomer.Open _
            "Select top 10 * from tblCustomer Order By Code desc"
126     Call autoNumber
128     Set DataGrid1.DataSource = rsCustomer
        'Adjusting the width of Fields on Datagird
130     DataGrid1.Width = 5130 ' 19695
132     DataGrid1.Columns(0).Width = 550
134     DataGrid1.Columns(1).Width = 550
136     DataGrid1.Columns(4).Width = 950
138     DataGrid1.Columns(5).Width = 4000
140     DataGrid1.Columns(7).Width = 2000
142     DataGrid1.Columns(8).Width = 1100
144     txtFBAccount.Text = ""
146     txtEmail = ""
148     txtBusiness = ""
150     txtAge = ""
        'dtBirthday = ""
152     txtGender = ""
154     txtPhone = ""
156     txtNationality = ""
158     txtMarital = ""
160     txtID = ""
162     txtFBAccount.Locked = True
164     txtEmail.Locked = True
166     txtBusiness.Locked = True
168     txtAge.Locked = True
        'dtBirthday.Locked = True
170     txtGender.Locked = True
172     txtPhone.Locked = True
174     txtNationality.Locked = True
176     txtMarital.Locked = True
178     txtID.Locked = True
180     txtPurpose = ""
182     txtCollateral = ""
184     txtIncome.Text = ""
186     txtExpenses = ""

        '  Order By Code desc
        '<EhFooter>
        Exit Sub

Form_Load_Err:
        ErrReport Err.Description, _
            "Please call brayan immediately 0915-891-8530 LendingClientV2.frm_Customer.Form_Load", _
            Erl

        Resume Next

        '</EhFooter>

End Sub

Private Sub FraAccountAge_Click()
    FraAccountAge.Visible = False
End Sub

Private Sub Frame1_Click()
    FraNewCredit.Visible = False
    FraPointOverview.Visible = False
    FraAccountAge.Visible = False
    Image1.Visible = True
End Sub

Private Sub FraNewCredit_Click()
    FraNewCredit.Visible = False
End Sub

Private Sub FraPointOverview_Click()
    FraPointOverview.Visible = False
End Sub

Private Sub Image1_Click()
    Image1.Visible = False
End Sub

Private Sub Image3_Click()
    FraPointOverview.Visible = False
End Sub

Private Sub Image4_Click()
    FraPointOverview.Visible = False
End Sub

Private Sub lblAgeLoan_Click()
    FraAccountAge.Visible = True
    FraAccountAge.ZOrder vbBringToFront
    FraNewCredit.Visible = False
    FraPointOverview.Visible = False
End Sub

Private Sub lblLatePoints_Click()
    FraPointOverview.Visible = True
    FraPointOverview.ZOrder vbBringToFront
    FraNewCredit.Visible = False
    FraAccountAge.Visible = False
End Sub

Private Sub lblNewLoans_Click()
    FraNewCredit.Visible = True
    FraNewCredit.ZOrder vbBringToFront
    FraPointOverview.Visible = False
    FraAccountAge.Visible = False
End Sub

Private Sub Timer1_Timer()

    '<EhHeader>
    On Error Resume Next

    '</EhHeader>

    lblTime.Caption = Time
    lblDate.Caption = Now
End Sub

Private Sub txtAddress_KeyPress(KeyAscii As _
    Integer)

        '<EhHeader>
        On Error GoTo txtAddress_KeyPress_Err

        'TxtLog "Entered txtAddress_KeyPress"
        '</EhHeader>
100     If KeyAscii = 13 Then
102         cbCollector.SetFocus
        End If

        '<EhFooter>
        'TxtLog "Exited txtAddress_KeyPress"
        Exit Sub

txtAddress_KeyPress_Err:
        ErrReport Err.Description, _
            "LendingClientV2.frm_Customer.txtAddress_KeyPress", _
            Erl

        Resume Next

        '</EhFooter>

End Sub

Private Sub txtBalance_KeyPress(KeyAscii As _
    Integer)

        '<EhHeader>
        On Error GoTo txtBalance_KeyPress_Err

        'TxtLog "Entered txtBalance_KeyPress"
        '</EhHeader>
        Dim strvalid As String

100     strvalid = "0987654321"

102     If InStr(1, strvalid, Chr$(KeyAscii)) Then
104     ElseIf KeyAscii = 8 Then
106         KeyAscii = 8
        Else
        End If

        '<EhFooter>
        'TxtLog "Exited txtBalance_KeyPress"
        Exit Sub

txtBalance_KeyPress_Err:
        ErrReport Err.Description, _
            "LendingClientV2.frm_Customer.txtBalance_KeyPress", _
            Erl

        Resume Next

        '</EhFooter>

End Sub

Private Sub txtCode_KeyPress(KeyAscii As Integer)

        '<EhHeader>
        On Error GoTo txtCode_KeyPress_Err

        'TxtLog "Entered txtCode_KeyPress"
        '</EhHeader>
100     If KeyAscii = 13 Then
102         txtLastname.SetFocus
        End If

        '<EhFooter>
        'TxtLog "Exited txtCode_KeyPress"
        Exit Sub

txtCode_KeyPress_Err:
        ErrReport Err.Description, _
            "LendingClientV2.frm_Customer.txtCode_KeyPress", _
            Erl

        Resume Next

        '</EhFooter>

End Sub

Private Sub txtFirstname_KeyPress(KeyAscii As _
    Integer)

        '<EhHeader>
        On Error GoTo txtFirstname_KeyPress_Err

        'TxtLog "Entered txtFirstname_KeyPress"
        '</EhHeader>
        Dim strvalid As String

100     strvalid = _
            "ABCDEFGHIJKLMNOPQRSTUVWXYZÑabcdefghijklmnopqrstuvwxyzñ .-"

102     If InStr(1, strvalid, Chr$(KeyAscii)) Then
104     ElseIf KeyAscii = 13 Then
106         txtMI.SetFocus
108     ElseIf KeyAscii = 8 Then
110         KeyAscii = 8
        Else
112         KeyAscii = 0
        End If

        '<EhFooter>
        'TxtLog "Exited txtFirstname_KeyPress"
        Exit Sub

txtFirstname_KeyPress_Err:
        ErrReport Err.Description, _
            "LendingClientV2.frm_Customer.txtFirstname_KeyPress", _
            Erl

        Resume Next

        '</EhFooter>

End Sub

Private Sub txtLastname_KeyPress(KeyAscii As _
    Integer)

        '<EhHeader>
        On Error GoTo txtLastname_KeyPress_Err

        'TxtLog "Entered txtLastname_KeyPress"
        '</EhHeader>
        Dim strvalid As String

100     strvalid = _
            "ABCDEFGHIJKLMNOPQRSTUVWXYZÑabcdefghijklmnopqrstuvwxyzñ- "

102     If InStr(1, strvalid, Chr$(KeyAscii)) Then
104     ElseIf KeyAscii = 13 Then
106         txtFirstname.SetFocus
108     ElseIf KeyAscii = 8 Then
110         KeyAscii = 8
        Else
112         KeyAscii = 0
        End If

        '<EhFooter>
        'TxtLog "Exited txtLastname_KeyPress"
        Exit Sub

txtLastname_KeyPress_Err:
        ErrReport Err.Description, _
            "LendingClientV2.frm_Customer.txtLastname_KeyPress", _
            Erl

        Resume Next

        '</EhFooter>

End Sub

Private Sub txtMI_KeyPress(KeyAscii As Integer)

        '<EhHeader>
        On Error GoTo txtMI_KeyPress_Err

        'TxtLog "Entered txtMI_KeyPress"
        '</EhHeader>
        Dim strvalid As String

100     strvalid = _
            "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyzñÑ"

102     If InStr(1, strvalid, Chr$(KeyAscii)) Then
104     ElseIf KeyAscii = 13 Then
106         txtAddress.SetFocus
108     ElseIf KeyAscii = 8 Then
110         KeyAscii = 8
        Else
112         KeyAscii = 0
        End If

        '<EhFooter>
        'TxtLog "Exited txtMI_KeyPress"
        Exit Sub

txtMI_KeyPress_Err:
        ErrReport Err.Description, _
            "LendingClientV2.frm_Customer.txtMI_KeyPress", _
            Erl

        Resume Next

        '</EhFooter>

End Sub

Private Sub txtRemarks_KeyPress(KeyAscii As _
    Integer)

        '<EhHeader>
        On Error GoTo txtRemarks_KeyPress_Err

        'TxtLog "Entered txtRemarks_KeyPress"
        '</EhHeader>
        '  Dim strvalid As String
        'strvalid = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz"
        ' If InStr(1, strvalid, Chr(KeyAscii)) Then
100     If KeyAscii = 13 Then
102         btnAdd.SetFocus
            '  ElseIf KeyAscii = 8 Then
            '   KeyAscii = 8
            ' Else
            '    KeyAscii = 0
        End If

        '<EhFooter>
        'TxtLog "Exited txtRemarks_KeyPress"
        Exit Sub

txtRemarks_KeyPress_Err:
        ErrReport Err.Description, _
            "LendingClientV2.frm_Customer.txtRemarks_KeyPress", _
            Erl

        Resume Next

        '</EhFooter>

End Sub

Private Sub txtsearch_Change()
'
'        '<EhHeader>
'        On Error GoTo txtsearch_Change_Err
'
'        'TxtLog "Entered txtsearch_Change"
'        '</EhHeader>
'        If txtSearch.Text = "" Then
'        Else
'
'100         If rsCustomer.State = 1 Then _
'                rsCustomer.Close
'102         rsCustomer.Open _
'                "Select * from tblCustomer where Lastname like '" _
'                & txtSearch.Text & _
'                "%' or Firstname like '" & _
'                txtSearch.Text & _
'                "%' or Code like '" & _
'                txtSearch.Text & _
'                "' Order by Code desc"
'104         Set DataGrid1.DataSource = rsCustomer
'        End If
'
'        '<EhFooter>
'        'TxtLog "Exited txtsearch_Change"
'        Exit Sub
'
'txtsearch_Change_Err:
'        ErrReport Err.Description, _
'            "LendingClientV2.frm_Customer.txtsearch_Change", _
'            Erl
'
'        Resume Next
'
'        '</EhFooter>

End Sub

Private Sub txtBusiness_KeyPress(KeyAscii As _
    Integer)

        '<EhHeader>
        On Error GoTo txtBusiness_KeyPress_Err

        'TxtLog "Entered txtBusiness_KeyPress"
        '</EhHeader>
        Dim strvalid As String

100     strvalid = _
            "ABCDEFGHIJKLMNOPQRSTUVWXYZÑabcdefghijklmnopqrstuvwxyzñ-// "

102     If InStr(1, strvalid, Chr$(KeyAscii)) Then
104     ElseIf KeyAscii = 13 Then
106         txtFirstname.SetFocus
108     ElseIf KeyAscii = 8 Then
110         KeyAscii = 8
        Else
112         KeyAscii = 0
        End If

        '<EhFooter>
        'TxtLog "Exited txtBusiness_KeyPress"
        Exit Sub

txtBusiness_KeyPress_Err:
        ErrReport Err.Description, _
            "LendingClientV2.frm_Customer.txtBusiness_KeyPress", _
            Erl

        Resume Next

        '</EhFooter>

End Sub

Private Sub dtBirthday_KeyPress(KeyAscii As _
    Integer)

        '<EhHeader>
        On Error GoTo dtBirthday_KeyPress_Err

        'TxtLog "Entered dtBirthday_KeyPress"
        '</EhHeader>
        Dim strvalid As String

100     strvalid = _
            "ABCDEFGHIJKLMNOPQRSTUVWXYZÑabcdefghijklmnopqrstuvwxyzñ- "

102     If InStr(1, strvalid, Chr$(KeyAscii)) Then
104     ElseIf KeyAscii = 13 Then
106         txtFirstname.SetFocus
108     ElseIf KeyAscii = 8 Then
110         KeyAscii = 8
        Else
112         KeyAscii = 0
        End If

        '<EhFooter>
        'TxtLog "Exited dtBirthday_KeyPress"
        Exit Sub

dtBirthday_KeyPress_Err:
        ErrReport Err.Description, _
            "LendingClientV2.frm_Customer.dtBirthday_KeyPress", _
            Erl

        Resume Next

        '</EhFooter>

End Sub

Private Sub ClearControls()

        'txtCode.Text = !code
        '<EhHeader>
        On Error GoTo ClearControls_Err

        '</EhHeader>

        txtID1Number.Text = ""
        txtID2Number.Text = ""
        txtID2IssuedDate.Text = ""
        txtID2ExpiryDate.Text = ""
        txtID2IssuedBy.Text = ""
        
100     txtLastname.Text = ""
102     lblLastname.Caption = ""
104     txtFirstname.Text = ""
106     lblFirstname.Caption = ""
108     txtMI.Text = ""
110     txtAddress.Text = ""
112     cbCollector.Text = ""
114     lblCollector.Caption = ""
116     txtCLastname.Text = ""
118     txtIncome.Text = ""
120     txtBalance.Text = ""
122     txtRemarks.Text = ""
124     lblCode.Caption = ""
126     txtFBAccount.Text = ""
128     txtEmail = ""
130     txtBusiness = ""
132     txtAge = ""
        'dtBirthday.Value = ""
134     txtGender = ""
136     txtPhone = ""
138     txtNationality = ""
140     txtMarital = ""
142     txtID = ""
144     txtPurpose = ""
146     txtCollateral = ""

        '<EhFooter>
        Exit Sub

ClearControls_Err:
        ErrReport Err.Description, "Please call brayan immediately 0915-891-8530 LendingClientV2.frm_Customer.ClearControls", Erl

        Resume Next

        '</EhFooter>

End Sub

Private Sub Grade()

    Select Case Val(lblCreditScore)

        Case Is > 720 'To 850
            lblGrade = "A"
            lblGrade.BackColor = &H4000&

        Case 690 To 719
            lblGrade = "B"
            lblGrade.BackColor = &H80FF80

        Case 630 To 689
            lblGrade = "C"
            lblGrade.BackColor = &H80C0FF

        Case Is < 629
            lblGrade = "D"
            lblGrade.BackColor = &H40C0&
    End Select

End Sub

Private Sub LoanCountCustomer()

        '<EhHeader>
        On Error GoTo LoanCountCustomer_Err

        '</EhHeader>

        Call PaymentHistory

        'check if # loans is zero then 0 all points in all category
        If Val(lblLoanCount) = 0 Then
            lblLatePoints = 0
            lblLatePaymentFullPaid = 0
            lblAgeLoan = 0
            lblNewLoans = 0
            lblCreditAvailable = 0
            lblBalance = 0
            lblPercentageBalance = 0
            lblPercentageAvailable = 0
            lblIncome = 0
            lblGrade = 0
            lblCreditScore = 0

            Exit Sub

        Else
        End If

        Call NewCreditPoints
        Call AgeAccount
        Call BalancePoints
        Call AvailableCredit
        Call NetIncome
136     lblCreditScore = Round((Val( _
            lblLatePoints) - Val( _
            lblLatePaymentFullPaid) - Val( _
            lblPastdue)) + Val(lblAgeLoan) + _
            Val(lblNewLoans) + Val( _
            lblCreditAvailable) + Val( _
            lblBalance) + Val(lblIncome))
144     Call Grade

        'lblPaymentHistoryChecker = Val(lblPOINTmAX(1)) - Val(lblLatePoints)
        '<EhFooter>
        Exit Sub

LoanCountCustomer_Err:
        ErrReport Err.Description, _
            "Please call brayan immediately 0915-891-8530 LendingClientV2.frm_Customer.LoanCountCustomer", _
            Erl

        Resume Next

        '</EhFooter>

End Sub

Private Sub BalancePoints()

    ' MsgBox "Balance Points here"
    'Get Current Balance and loan amortization values
    'convert to percentage
    'Convert to points
    'lblBalance
    If rsLoan.State = 1 Then rsLoan.Close
    rsLoan.Open _
        "SELECT TotalPayment, total FROM tblLoan where Code = " _
        & rsCustomer!code & _
        " and (status = 'Good' );"

    If rsLoan.RecordCount = 0 Then
        lblPercentageBalance = 0
        lblPercentageAvailable = 100
        lblBalance = 51
        lblCreditAvailable = 17

        Exit Sub

    End If

    Dim AvailablePercentage, BalanceAmount, _
        BalancePercetage As Integer

    AvailablePercentage = (rsLoan!TotalPayment _
        / rsLoan!total) * 100
    BalanceAmount = rsLoan!total - _
        rsLoan!TotalPayment
    BalancePercetage = (BalanceAmount / _
        rsLoan!total) * 100
    lblPercentageBalance = Round(BalancePercetage)
    lblPercentageAvailable = Round( _
        AvailablePercentage)

    Select Case BalancePercetage

        Case 51 To 100
            lblBalance = 10.2

        Case 41 To 50
            lblBalance = 12.75

        Case 31 To 40
            lblBalance = 17

        Case 21 To 30
            lblBalance = 25.5

        Case 0 To 20
            lblBalance = 51
    End Select

    Select Case Round(AvailablePercentage)

        Case 0 To 20
            lblCreditAvailable = 3.4

        Case 21 To 30
            lblCreditAvailable = 4.25

        Case 31 To 40
            lblCreditAvailable = 5.67

        Case 41 To 50
            lblCreditAvailable = 8.5

        Case 51 To 100
            lblCreditAvailable = 17
    End Select

    '
End Sub

Private Sub AgeAccount()

    If rsLoan.State = 1 Then rsLoan.Close
    rsLoan.Open _
        "SELECT min(loandate) as MinDate FROM tblLoan where Code = " _
        & rsCustomer!code & " ;"

    If rsLoan.RecordCount = 0 Then

        Exit Sub

    End If

    Dim YearsAgeLoan As Integer

    YearsAgeLoan = DateDiff("m", _
        rsLoan!MinDate, Now)

    '    ' select the min(date) in loan based on date release
    Select Case Val(YearsAgeLoan)

        Case 0 To 1
            lblAgeLoan = Val(25.5)

        Case 2 To 5
            lblAgeLoan = Val(31.875)

        Case 6 To 10
            lblAgeLoan = Val(42.5)

        Case 11 To 15
            lblAgeLoan = Val(63.75)

        Case Is > 15
            lblAgeLoan = Val(136)
    End Select

End Sub

Private Sub NewCreditPoints()

    Select Case Val(lblLoanCount)

        Case 1
            lblNewLoans = Val(25.5)

        Case 2 To 5
            lblNewLoans = Val(31.875)

        Case 6 To 10
            lblNewLoans = Val(42.5)

        Case 11 To 15
            lblNewLoans = Val(63.75)

        Case Is > 15
            lblNewLoans = Val(127.5)
    End Select

End Sub

Private Sub PaymentHistory()

        '<EhHeader>
        On Error GoTo PaymentHistory_Err

        '</EhHeader>
100     If rsLoan.State = 1 Then rsLoan.Close
102     rsLoan.Open _
            "SELECT count(*) as LoanCount FROM tblLoan where Code = " _
            & rsCustomer!code & _
            " and (status = 'Good' or status = 'Full Paid');"
104     lblLoanCount = (rsLoan.Fields(0))

        'check if # loans is zero then 0 all points in all category
        If Val(lblLoanCount) = 0 Then
            lblLatePoints = 0
            lblLatePaymentFullPaid = 0
            lblAgeLoan = 0
            lblNewLoans = 0
            lblCreditAvailable = 0
            lblBalance = 0
            '            Exit Sub
        Else
        End If

106     If rsLoan.State = 1 Then rsLoan.Close
108     rsLoan.Open _
            "SELECT count(*) as LoanCount FROM tblLoan where Code = " _
            & rsCustomer!code & _
            " and (status = 'Good');"
110     lblActiveLoan = (rsLoan.Fields(0))

112     If rsLoan.State = 1 Then rsLoan.Close
114     rsLoan.Open _
            "SELECT count(*) as LoanCount FROM tblLoan where Code = " _
            & rsCustomer!code & _
            " and (status = 'Full Paid');"
116     lblFullyPaid = (rsLoan.Fields(0))

118     If rsLoan.State = 1 Then rsLoan.Close
120     rsLoan.Open _
            "SELECT count(*) as LoanCount FROM tblLoan where pastdue= true and Code = " _
            & rsCustomer!code & _
            " and (status = 'Good' or status = 'Full Paid');"
122     lblPastdue = (rsLoan.Fields(0))
124     lblAOnDate = Val(lblLoanCount) - Val( _
            lblPastdue)
126     lblLatePoints = Val("" & _
            rsCustomer!LatePaymentPoints) '- Val(lblLatePaymentFullPaid)
128     lblLate = Val("" & _
            rsCustomer!LatePaymentsCount)

130     If rsPayment.State = 1 Then _
            rsPayment.Close
132     rsPayment.Open _
            "SELECT count(*) as LateCount FROM tblpayment where late = true and Code = " _
            & rsCustomer!code & _
            " and (status = 'Good' or status = 'Full Paid');"
134     lblLatePaymentFullPaid = ( _
            rsPayment.Fields(0))

        '<EhFooter>
        Exit Sub

PaymentHistory_Err:
        ErrReport Err.Description, _
            "Please call brayan immediately 0915-891-8530 LendingClientV2.frm_Customer.PaymentHistory", _
            Erl

        Resume Next

        '</EhFooter>

End Sub

Private Sub NetIncome()

    Select Case Val(txtIncome)

        Case 0 To 15000
            lblIncome = Val(34)

        Case 15001 To 20000
            lblIncome = Val(42.5)

        Case 20001 To 25000
            lblIncome = Val(57)

        Case 25001 To 30000
            lblIncome = Val(85)

        Case Is > 30001
            lblIncome = Val(170)
    End Select

End Sub

Private Sub AvailableCredit()
End Sub

Private Sub IncomePoints()
End Sub

Private Sub txtSearch_KeyPress(KeyAscii As Integer)

        '<EhHeader>
        On Error GoTo txtsearch_Change_Err

        'TxtLog "Entered txtsearch_Change"
        '</EhHeader>
        If txtSearch.Text = "" Then
        ElseIf KeyAscii = 13 Then

100         If rsCustomer.State = 1 Then _
                rsCustomer.Close
102         rsCustomer.Open _
                "Select * from tblCustomer where Lastname like '" _
                & txtSearch.Text & _
                "%' or Firstname like '" & _
                txtSearch.Text & _
                "%' or Code like '" & _
                txtSearch.Text & _
                "' Order by Code desc"
104         Set DataGrid1.DataSource = rsCustomer
        End If

        '<EhFooter>
        'TxtLog "Exited txtsearch_Change"
        Exit Sub

txtsearch_Change_Err:
        ErrReport Err.Description, _
            "LendingClientV2.frm_Customer.txtsearch_Change", _
            Erl

        Resume Next

        '</EhFooter>

End Sub
