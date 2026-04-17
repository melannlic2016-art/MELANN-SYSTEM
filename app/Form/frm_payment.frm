VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frm_payment 
   BackColor       =   &H0080FF80&
   Caption         =   "frmPayment"
   ClientHeight    =   10725
   ClientLeft      =   2280
   ClientTop       =   2910
   ClientWidth     =   19125
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   787.5
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   10725
   ScaleWidth      =   19125
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFC0C0&
      Caption         =   "Payment Form"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   10455
      Left            =   0
      TabIndex        =   6
      Top             =   480
      Width           =   20295
      Begin VB.TextBox txtNumberOfDays 
         Alignment       =   2  'Center
         BackColor       =   &H0000FFFF&
         DataMember      =   "f"
         BeginProperty Font 
            Name            =   "Arial Black"
            Size            =   18
            Charset         =   0
            Weight          =   900
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   735
         Left            =   14040
         TabIndex        =   64
         Text            =   "Number of Days for Emergency Loan"
         Top             =   1200
         Width           =   3375
      End
      Begin VB.Frame Frame3 
         Caption         =   "Section"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2175
         Left            =   7200
         TabIndex        =   32
         Top             =   2880
         Width           =   9495
         Begin VB.TextBox txtNewBalance 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H0080FFFF&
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
            Height          =   405
            Left            =   2880
            TabIndex        =   35
            TabStop         =   0   'False
            Text            =   "txtNewBalance"
            Top             =   1560
            Width           =   2775
         End
         Begin VB.TextBox txtAmountPaid 
            Alignment       =   1  'Right Justify
            Enabled         =   0   'False
            BeginProperty Font 
               Name            =   "Calibri"
               Size            =   24
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   675
            Left            =   2880
            MaxLength       =   8
            TabIndex        =   34
            Top             =   660
            Width           =   2775
         End
         Begin VB.TextBox txtTotalBalance 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H0080FFFF&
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
            Left            =   2880
            TabIndex        =   33
            TabStop         =   0   'False
            Text            =   "txtTotalBalance"
            Top             =   240
            Width           =   2775
         End
         Begin MSComCtl2.DTPicker dtDate 
            Height          =   855
            Left            =   6000
            TabIndex        =   36
            Top             =   600
            Width           =   2895
            _ExtentX        =   5106
            _ExtentY        =   1508
            _Version        =   393216
            Enabled         =   0   'False
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Calibri"
               Size            =   24
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Format          =   372441089
            CurrentDate     =   41869
         End
         Begin VB.Label Label13 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Total Balance    :"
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
            TabIndex        =   40
            Top             =   1560
            Width           =   1755
         End
         Begin VB.Label Label14 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Less: Amount Paid"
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
            TabIndex        =   39
            Top             =   960
            Width           =   1995
         End
         Begin VB.Line Line4 
            X1              =   5640
            X2              =   2880
            Y1              =   1440
            Y2              =   1440
         End
         Begin VB.Line Line5 
            X1              =   5760
            X2              =   2880
            Y1              =   2040
            Y2              =   2040
         End
         Begin VB.Label Label15 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Outstanding  Balance  :"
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
            TabIndex        =   38
            Top             =   240
            Width           =   2475
         End
         Begin VB.Label lblDate 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Date Payment:"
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
            TabIndex        =   37
            Top             =   240
            Width           =   1575
         End
      End
      Begin VB.TextBox txtCollector 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H0080FFFF&
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   1920
         TabIndex        =   31
         TabStop         =   0   'False
         Top             =   1320
         Width           =   2535
      End
      Begin VB.TextBox txtCode 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   24
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   585
         Left            =   1920
         TabIndex        =   30
         Top             =   1830
         Width           =   2535
      End
      Begin VB.TextBox txtCustomer 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H0080FFFF&
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   1920
         TabIndex        =   29
         TabStop         =   0   'False
         Top             =   2520
         Width           =   2535
      End
      Begin VB.TextBox txtPrincipal 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H0080FFFF&
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   1920
         TabIndex        =   28
         TabStop         =   0   'False
         Text            =   "0"
         Top             =   3000
         Width           =   2535
      End
      Begin VB.TextBox txtAmortization 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H0080FFFF&
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   1920
         TabIndex        =   27
         TabStop         =   0   'False
         Text            =   "0"
         Top             =   3480
         Width           =   2535
      End
      Begin VB.TextBox txtDaterelease 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H0080FFFF&
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Left            =   1920
         TabIndex        =   26
         TabStop         =   0   'False
         Top             =   3960
         Width           =   2535
      End
      Begin VB.TextBox txtMaturity 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H0080FFFF&
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   1920
         TabIndex        =   25
         TabStop         =   0   'False
         Top             =   4440
         Width           =   2535
      End
      Begin VB.Frame Frame2 
         Caption         =   "Balance Info"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2055
         Left            =   7200
         TabIndex        =   18
         Top             =   720
         Width           =   6135
         Begin VB.TextBox txtTotaltAmortization 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H0080FFFF&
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
            Height          =   405
            Left            =   2400
            TabIndex        =   21
            TabStop         =   0   'False
            Text            =   "txtTotaltAmortization"
            Top             =   240
            Width           =   3135
         End
         Begin VB.TextBox txtPaymentmade 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H0080FFFF&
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
            Left            =   2400
            TabIndex        =   20
            TabStop         =   0   'False
            Text            =   "txtPaymentmade"
            Top             =   720
            Width           =   3135
         End
         Begin VB.TextBox txtTotaltBalance 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H0080FFFF&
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
            ForeColor       =   &H00000000&
            Height          =   375
            Left            =   2400
            TabIndex        =   19
            TabStop         =   0   'False
            Text            =   "txtTotaltBalance"
            Top             =   1320
            Width           =   3135
         End
         Begin VB.Line Line1 
            X1              =   120
            X2              =   5880
            Y1              =   1200
            Y2              =   1200
         End
         Begin VB.Label Label10 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Total balance  "
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   300
            Left            =   240
            TabIndex        =   24
            Top             =   1320
            Width           =   1785
         End
         Begin VB.Label Label11 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Amortization       "
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   240
            TabIndex        =   23
            Top             =   360
            Width           =   2415
         End
         Begin VB.Label Label12 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Payments made  "
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   240
            TabIndex        =   22
            Top             =   720
            Width           =   1935
         End
         Begin VB.Line Line2 
            X1              =   1920
            X2              =   5760
            Y1              =   1800
            Y2              =   1800
         End
         Begin VB.Line Line3 
            X1              =   1920
            X2              =   5760
            Y1              =   1920
            Y2              =   1920
         End
      End
      Begin VB.TextBox txtTodayDate 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H0080FFFF&
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   9600
         TabIndex        =   17
         TabStop         =   0   'False
         Top             =   240
         Width           =   3135
      End
      Begin VB.Timer Timer1 
         Interval        =   1
         Left            =   5880
         Top             =   3240
      End
      Begin VB.CommandButton btnAddpayment 
         Caption         =   "&Add Payment"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   480
         TabIndex        =   16
         Top             =   7920
         Width           =   1695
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
         Height          =   615
         Left            =   2640
         TabIndex        =   15
         Top             =   7920
         Width           =   1815
      End
      Begin VB.TextBox txtOR 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H0080FFFF&
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   1920
         TabIndex        =   14
         TabStop         =   0   'False
         Top             =   840
         Width           =   2535
      End
      Begin VB.TextBox txtFirstname 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H0080FFFF&
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Left            =   4560
         TabIndex        =   13
         TabStop         =   0   'False
         Top             =   2520
         Width           =   2295
      End
      Begin VB.TextBox txtLoanID 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H0080FFFF&
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   1920
         TabIndex        =   12
         TabStop         =   0   'False
         Top             =   360
         Width           =   2535
      End
      Begin VB.TextBox txtSearch 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Left            =   1920
         TabIndex        =   10
         Top             =   5280
         Width           =   3735
      End
      Begin VB.TextBox txtFCollector 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H0080FFFF&
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   4560
         TabIndex        =   8
         Top             =   1320
         Width           =   2295
      End
      Begin VB.CommandButton cmdSOAStatement 
         Caption         =   "SOA(Statement of Account) Pls type in search box before you click here"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   600
         Left            =   4920
         TabIndex        =   7
         Top             =   7920
         Width           =   5895
      End
      Begin MSComCtl2.DTPicker DTPicker2 
         Height          =   375
         Left            =   16800
         TabIndex        =   9
         Top             =   2160
         Visible         =   0   'False
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   661
         _Version        =   393216
         Format          =   252837889
         CurrentDate     =   41894
      End
      Begin MSDataGridLib.DataGrid DataGrid1 
         Height          =   2055
         Left            =   120
         TabIndex        =   11
         TabStop         =   0   'False
         Top             =   5760
         Width           =   20055
         _ExtentX        =   35375
         _ExtentY        =   3625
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
               LCID            =   13321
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
               LCID            =   13321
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
      Begin VB.Label lblNumberOf 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Number of days for emergency loan from date of release to current date less Sundays"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   585
         Left            =   13920
         TabIndex        =   65
         Top             =   600
         Width           =   3480
         WordWrap        =   -1  'True
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Collector           :"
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
         TabIndex        =   63
         Top             =   1320
         Width           =   1650
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Code                 :"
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
         TabIndex        =   62
         Top             =   2040
         Width           =   1650
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Customer         :"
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
         TabIndex        =   61
         Top             =   2520
         Width           =   1635
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Principal           :"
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
         TabIndex        =   60
         Top             =   3000
         Width           =   1605
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Amortization    :"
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
         TabIndex        =   59
         Top             =   3480
         Width           =   1635
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Date Release  :"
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
         TabIndex        =   58
         Top             =   3960
         Width           =   1650
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Maturity            :"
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
         TabIndex        =   57
         Top             =   4440
         Width           =   1620
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Date     "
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
         Left            =   7560
         TabIndex        =   56
         Top             =   240
         Width           =   825
      End
      Begin VB.Label Label16 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "OR Number     :"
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
         TabIndex        =   55
         Top             =   840
         Width           =   1620
      End
      Begin VB.Label erer 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Loan ID            :"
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
         TabIndex        =   54
         Top             =   360
         Width           =   1635
      End
      Begin VB.Label lblSearchHere 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Search Here: "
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
         TabIndex        =   53
         Top             =   5280
         Width           =   1470
      End
      Begin VB.Label lblCount 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "kkkkkkkkk"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   5760
         TabIndex        =   52
         Top             =   600
         Visible         =   0   'False
         Width           =   810
      End
      Begin VB.Label lblCodeMust 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Note:       Code must only be typed by numbers"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   390
         Left            =   4680
         TabIndex        =   51
         Top             =   1800
         Width           =   1860
         WordWrap        =   -1  'True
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
         Left            =   4440
         TabIndex        =   50
         Top             =   2040
         Width           =   90
      End
      Begin VB.Label lblCollectorCode 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   13800
         TabIndex        =   49
         Top             =   1200
         Visible         =   0   'False
         Width           =   45
      End
      Begin VB.Label lblCollectorFname 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ppprte"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   4680
         TabIndex        =   48
         Top             =   720
         Visible         =   0   'False
         Width           =   450
      End
      Begin VB.Label lblAuOR 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   6120
         TabIndex        =   47
         Top             =   4320
         Visible         =   0   'False
         Width           =   45
      End
      Begin VB.Label lblLabel1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Search using customer name, ORnumber, Customer Code or Encoded Date"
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
         TabIndex        =   46
         Top             =   5400
         Width           =   6720
      End
      Begin VB.Label lbltt 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "*"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   240
         Left            =   9840
         TabIndex        =   45
         Top             =   3720
         Width           =   75
      End
      Begin VB.Label lblCuCode 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   5520
         TabIndex        =   44
         Top             =   2160
         Visible         =   0   'False
         Width           =   45
      End
      Begin VB.Label lblOver 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "0"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   13680
         TabIndex        =   43
         Top             =   2280
         Visible         =   0   'False
         Width           =   90
      End
      Begin VB.Label lblPaymentsMade 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "0"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   12960
         TabIndex        =   42
         Top             =   0
         Visible         =   0   'False
         Width           =   1050
      End
      Begin VB.Label Label_NewOr 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Label1"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   14160
         TabIndex        =   41
         Top             =   360
         Width           =   480
      End
      Begin VB.Line Line6 
         BorderStyle     =   4  'Dash-Dot
         X1              =   120
         X2              =   17400
         Y1              =   5160
         Y2              =   5160
      End
   End
   Begin VB.Label lblLblLoanTypeDisplayFlash 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "lblLoanTypeDisplayFlash"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   360
      Left            =   240
      TabIndex        =   5
      Top             =   0
      Width           =   12015
   End
   Begin VB.Label lblTotalPayment 
      Caption         =   "lblTotalPayment"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   20400
      TabIndex        =   4
      Top             =   5280
      Width           =   735
   End
   Begin VB.Label lblTime 
      AutoSize        =   -1  'True
      Caption         =   "lblTime"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   20400
      TabIndex        =   3
      Top             =   3840
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label lblUserlevel 
      AutoSize        =   -1  'True
      Caption         =   "lblUserlevel"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   20400
      TabIndex        =   2
      Top             =   4200
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label lblUser 
      AutoSize        =   -1  'True
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   10800
      TabIndex        =   1
      Top             =   0
      Visible         =   0   'False
      Width           =   1125
   End
   Begin VB.Label lblBalance 
      AutoSize        =   -1  'True
      Caption         =   "lblBalance"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   20400
      TabIndex        =   0
      Top             =   2520
      Width           =   735
   End
End
Attribute VB_Name = "frm_payment"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'CSEH: ErrReportAndTrace  payments
Option Explicit
'<CSCC>
'--------------------------------------------------------------------------------
'    Component  : frm_payment
'    Project    : Project1
'
'    Description: [This procedure will provide Payments for Customer Loan]
'
'    Modified   :
'--------------------------------------------------------------------------------
'</CSCC>

Sub Compute()

        '<EhHeader>
        On Error GoTo Compute_Err

        'TxtLog "Entered Compute"
        '</EhHeader>
        Dim TotalBalance As Double

        Dim Balance      As Double

100     TotalBalance = Val( _
            txtTotaltAmortization.Text) - Val( _
            txtPaymentmade.Text)
102     txtTotaltBalance.Text = Val(TotalBalance)
104     txtTotalBalance.Text = Val(TotalBalance)

106     If Val(txtAmountPaid.Text) > Val( _
            txtTotaltBalance.Text) Then
108         Balance = 0
110         lblPaymentsMade.Caption = _
                txtAmountPaid.Text
            'lblOver.Caption = "0"
112         txtNewBalance.Text = "0"
        Else
114         Balance = Val(txtTotalBalance.Text) _
                - Val(txtAmountPaid.Text)
116         lblPaymentsMade.Caption = Val( _
                txtAmountPaid.Text) '
            'lblOver.Caption = "0"
        End If

118     txtNewBalance.Text = Val(Balance)

120     If Val(txtNewBalance.Text) < 0 Then
            '  lblOver.Caption = txtTotaltBalance.Text
122         txtNewBalance.Text = "0"
        End If

        '<EhFooter>
        'TxtLog "Exited Compute"
        Exit Sub

Compute_Err:
        ErrReport Err.Description, _
            "LendingClientV2.frm_payment.Compute" _
            & "--->" & txtOR.Text & "/" & _
            txtLoanID.Text & "/" & _
            lblCuCode.Caption, Erl

        Resume Next

        '</EhFooter>

End Sub

Sub refresh_form_payment()

        '<EhHeader>
        On Error GoTo refresh_form_payment_Err

        'TxtLog "Entered refresh_form_payment"
        '</EhHeader>

        'If rsPayment.State = 1 Then rsPayment.Close
        'TODO: Enter task description here
        'rsPayment.Open "Select TOP 1 * from tblPayment Order By ID desc "
        'btnClose.Caption = "&Close"
        'btnAddpayment.Caption = "&Add Payment"
        'txtSearch.Enabled = True
100     txtCode.Text = ""
102     txtCollector.Text = ""
104     txtFCollector.Text = ""
106     txtOR.Text = ""
108     txtLoanID.Text = ""
110     txtCustomer.Text = ""
112     txtFirstname.Text = ""
114     txtPrincipal.Text = ""
116     txtAmortization.Text = "0"
118     txtDateRelease.Text = ""
120     txtMaturity.Text = ""
122     txtTotaltAmortization.Text = "0"
124     txtPaymentmade.Text = ""
126     txtTotaltBalance.Text = "0"
128     txtTotalBalance.Text = "0"
130     txtAmountPaid.Text = ""
132     txtNewBalance.Text = "0"
        'txtCode.Enabled = False
        'txtAmountPaid.Enabled = False
134     txtOR.Text = lblAuOR.Caption
136     txtSearch.Enabled = False
138     btnAddpayment.Caption = "&Save Payment"
140     btnClose.Caption = "&Cancel"
142     txtCode.Enabled = True
144     txtAmountPaid.Enabled = True
146     txtCode.SetFocus
148     dtDate.Enabled = True
150     txtSearch.Enabled = False
        'btnAddpayment.Caption = "&Save Payment"
152     btnClose.Caption = "&Cancel"
        'Call autoNumber
154     Set DataGrid1.DataSource = rsPayment

        '<EhFooter>
        'TxtLog "Exited refresh_form_payment"
        Exit Sub

refresh_form_payment_Err:
        ErrReport Err.Description, _
            "LendingClientV2.frm_payment.refresh_form_payment" _
            & "--->" & txtOR.Text & "/" & _
            txtLoanID.Text & "/" & _
            lblCuCode.Caption, Erl

        Resume Next

        '</EhFooter>

End Sub

Private Sub btnAddpayment_Click()

        '<EhHeader>
        On Error GoTo btnAddpayment_Click_Err

        'TxtLog "Entered btnAddpayment_Click"
        '</EhHeader>
        'Call autoNumber 'series maker
100     If btnAddpayment.Caption = _
            "&Add Payment" Then
102         txtSearch.Enabled = False
104         btnAddpayment.Caption = _
                "&Save Payment"
106         btnClose.Caption = "&Cancel"
108         txtCode.Enabled = True
110         txtAmountPaid.Enabled = True
112         txtCode.SetFocus
114         dtDate.Enabled = True
116         lblLblLoanTypeDisplayFlash = _
                "You started a new entry on payments. Please enter customer code."
118     ElseIf btnAddpayment.Caption = _
            "&Save Payment" Then
120         Call Compute

            'check if code is not blank
122         If txtCode.Text = "" Or _
                txtCode.Text = " " Then
124             lblLblLoanTypeDisplayFlash = _
                    "Code should not be blank."
126             txtCode.Text = ""
128             txtCode.SetFocus
130         ElseIf txtCustomer.Text = "" Then
132             lblLblLoanTypeDisplayFlash = _
                    "Please choose a customer first."
134             txtCode.Text = ""
136             txtCode.SetFocus
138         ElseIf DTPicker2.Value > _
                dtDate.Value Then
140             lblLblLoanTypeDisplayFlash = _
                    "Date payment must not be later than date released. "
142             dtDate.SetFocus
144         ElseIf txtCustomer.Text = "" Or _
                txtCollector.Text = "" Then
146             lblLblLoanTypeDisplayFlash = _
                    "No Record Found"
148             txtCode.Text = ""
150             txtCode.SetFocus
            Else

                Dim LCode As String

152             LCode = lblCuCode.Caption

                'This should include the FirstName, LastName, and Code of the Collector.
                '  rsPayment.MoveFirst
                'TODO: remove If MsgBox("Are you sure you want to add a Payment for this customer?"
                'If MsgBox("Are you sure you want to add a Payment for this customer?", vbQuestion + vbYesNo, "Webplus Lending Corporation") = vbYes Then
                Dim f As Integer

154             f = 0

                'TODO: added rsPayment.CancelUpdate
                ' rsPayment.CancelUpdate
156             If rsPayment.State = 1 Then _
                    rsPayment.Close
158             rsPayment.Open _
                    "Select * from tblPayment where Date = #" _
                    & dtDate.Value & _
                    "# and LoanID = " & _
                    txtLoanID.Text & _
                    " and Code = " & _
                    lblCuCode.Caption & _
                    " and Status = 'Good' Order By ID desc"

                'If first time payment
160             If rsPayment.RecordCount = 0 Then
                    'Present payment added to previous balance
162                 lblTotalPayment.Caption = _
                        Val( _
                        lblTotalPayment.Caption) _
                        + Val( _
                        lblPaymentsMade.Caption)

                    'rsPayment.AddNew
                    'rsPayment.CancelUpdate
                    'Call autoNumber
164                 With rsPayment
166                     .AddNew
                        '!ID = txtOR.Text
168                     !LoanID = txtLoanID.Text
170                     !Date = dtDate.Value
172                     !DateEncoded = _
                            txtTodayDate.Text
174                     !Collector = _
                            txtCollector.Text
176                     !code = lblCuCode.Caption
178                     LCode = lblCuCode.Caption
180                     !Customer = _
                            txtCustomer.Text
182                     !Principal = _
                            txtPrincipal.Text
184                     !DateRelease = _
                            txtDateRelease.Text

186                     If rsLoan!Loantype <> 2 _
                            Then
188                         !Maturity = _
                                txtMaturity.Text
                        End If

190                     !Status = "Good"
192                     !Amortization = Val( _
                            txtTotaltAmortization.Text)
194                     !paymentsMade = Val( _
                            txtAmountPaid.Text)
196                     !TotalBalance = Val( _
                            txtTotalBalance.Text)
198                     !NewBalance = Val( _
                            txtNewBalance.Text)
200                     !User = lblUser.Caption
                        '!Over = Val(lblOver.Caption)
202                     !TotalPayment = Val( _
                            lblTotalPayment.Caption)
204                     !CollectorCode = _
                            lblCollectorCode.Caption
206                     !CollectorFname = _
                            lblCollectorFname.Caption
                        Call _
                            mdlCreditScore.MakeLatePerPayment
208                     .Update
                    End With

210                 lblLblLoanTypeDisplayFlash _
                        = _
                        "NOTIFICATION : Saved new payment Customer " _
                        & rsPayment!code & _
                        "-Loan ID = " & _
                        rsPayment!LoanID & _
                        "--> Php" & _
                        rsPayment!paymentsMade _
                        & ""
212                 f = 1
                    'Kung ika duha or more than one na payment
214             ElseIf rsPayment.RecordCount <> _
                    0 Then
                    'Non obstractive notification
216                 lblLblLoanTypeDisplayFlash _
                        = _
                        "  Warning Another payment save for this customer today, more than once. " _
                        & _
                        lblLblLoanTypeDisplayFlash

                    ' Kung mag payment same date
                    'TODO: remove warning on more than one payment per day
218                 If MsgBox( _
                        "This customer has already paid on this day. Do you still want to save another payment for this Customer?", _
                        vbQuestion + vbYesNo, _
                        "Webplus Lending Corporation") _
                        = vbYes Then
                        'Present payment added to previous balance
220                     lblTotalPayment.Caption _
                            = Val( _
                            lblTotalPayment.Caption) _
                            + Val( _
                            lblPaymentsMade.Caption)

                        '                        Dim a
                        '  Err.Raise 1234567
                        'Call Compute
                        'rsPayment.AddNew
                        'rsPayment.CancelUpdate
                        'Call autoNumber ' TURN ON AGAIN TO LESSEN DUPLICATE ERROR ON db
222                     With rsPayment
224                         .AddNew
                            '!ID = txtOR.Text
226                         !LoanID = _
                                txtLoanID.Text
228                         !Date = dtDate.Value
230                         !DateEncoded = _
                                txtTodayDate.Text
232                         !Collector = _
                                txtCollector.Text
234                         !code = _
                                lblCuCode.Caption
236                         LCode = _
                                lblCuCode.Caption
238                         !Customer = _
                                txtCustomer.Text
240                         !Principal = _
                                txtPrincipal.Text
242                         !DateRelease = _
                                txtDateRelease.Text

244                         If rsLoan!Loantype _
                                = 1 Or 3 Or 4 _
                                Then
246                             !Maturity = _
                                    txtMaturity.Text
                            Else
                            End If

248                         !Status = "Good"
250                         !Amortization = Val( _
                                txtTotaltAmortization.Text)
252                         !paymentsMade = Val( _
                                lblPaymentsMade.Caption)
254                         !TotalBalance = Val( _
                                txtTotalBalance.Text)
256                         !NewBalance = Val( _
                                txtNewBalance.Text)
258                         !User = _
                                lblUser.Caption
                            '!Over = Val(lblOver.Caption)
260                         !TotalPayment = Val( _
                                lblTotalPayment.Caption)
262                         !CollectorCode = _
                                lblCollectorCode.Caption
264                         !CollectorFname = _
                                lblCollectorFname.Caption
                            Call _
                                mdlCreditScore.MakeLatePerPayment
266                         .Update
                        End With

268                     lblLblLoanTypeDisplayFlash _
                            = _
                            "NOTIFICATION : Saved new payment Customer " _
                            & rsPayment!code & _
                            "-Loan ID = " & _
                            rsPayment!LoanID & _
                            "--> Php" & _
                            rsPayment!paymentsMade _
                            & _
                            "  WARNING:  Another payment was saved for this customer today more than once."
270                     f = 1
                        'Call mdlCreditScore.GetAmortizationDate(rsLoan!LoanID)
                        'Call auditPayment(rsLoan!LoanID)
                        'Audit Payment
292                     txtSearch.Enabled = True
                    End If
                End If

294             If f = 1 Then

                    'Updates the balance of customer
296                 If rsCustomer.State = 1 _
                        Then rsCustomer.Close
298                 rsCustomer.Open _
                        "Select * from tblCustomer where Code = " _
                        & LCode & ""

300                 If rsLoan!Loantype = 1 Or 3 _
                        Or 4 Then
302                     rsCustomer!Balance = _
                            txtNewBalance.Text
                    Else
304                     rsCustomer!EMERGENCYBalance _
                            = txtNewBalance.Text
                    End If

306                 rsCustomer.Update

                    'Updates the Status of Loan Record of the customer , if Full Paid
308                 If rsLoan.State = 1 Then _
                        rsLoan.Close
310                 rsLoan.Open _
                        "Select * from tblLoan where code = " _
                        & LCode & _
                        " and Status = '" & _
                        "Good" & _
                        "' and LoanID = " & _
                        txtLoanID.Text & "  "

                    'Fully Paid
312                 If txtNewBalance.Text = 0 Then
314                     rsLoan!Status = _
                            "Full Paid"
316                     rsLoan!TotalAmortization _
                            = txtNewBalance.Text
318                     rsLoan!TotalPayment = _
                            lblTotalPayment.Caption
320                     rsLoan.Update
322                     rsPayment!Status = _
                            "Full Paid"
324                     rsPayment!User = _
                            lblUser.Caption
326                     rsPayment.Update
328                     lblLblLoanTypeDisplayFlash _
                            = _
                            "NOTIFICATION : Customer is now Fully Paid"
                    Else
                        'If not Full paid
330                     rsLoan!TotalAmortization _
                            = txtNewBalance.Text
332                     rsLoan!TotalPayment = _
                            lblTotalPayment.Caption
334                     rsLoan.Update
                    End If

                    'Updates the collection of collector
                    '                    Dim collection As Double
                    '
                    '336                 If rsCollData2.State = 1 Then rsCollData2.Close
                    '338                 rsCollData2.Open "Select * from tblColl_Data where Code = " & rsPayment!CollectorCode & ""
                    '
                    '340                 If rsCollData2.RecordCount = 0 Then
                    '                    Else
                    '                        ' rsCollData2!collection = Val(rsCollData2!collection) + Val(txtAmountPaid.Text)
                    '342                     collection = Val(rsCollData2!collection) + Val(txtAmountPaid.Text)
                    '                        'rsCollData2!YTDCollection = Val(rsCollData2!YTDCollection) + collection
                    '344                     rsCollData2!YTDCollection = collection
                    '346                     rsCollData2.Update
                    '                    End If
                    'Call auditPayment(rsLoan!LoanID)
                    '                    Cls
                    'Print rsPayment!code & " " & rsPayment!LoanID & " " & rsPayment!paymentsMade
348                 Call refresh_form_payment
350                 frm_payment.lblUser.Caption _
                        = _
                        MDIform1.lblusername.Caption
352                 frm_payment.lblUserlevel.Caption _
                        = _
                        MDIform1.lblUserlevel.Caption
                    'Me.Show
354                 txtSearch.Enabled = True
                End If
            End If
        End If

        'Call setgrid
        '<EhFooter>
        'TxtLog "Exited btnAddpayment_Click"
        Exit Sub

btnAddpayment_Click_Err:
        ErrReport Err.Description, _
            "LendingClient.frm_payment.btnAddpayment_Click ----->" _
            & txtOR.Text & "/ " & _
            txtLoanID.Text & "/ " & _
            lblCuCode.Caption, Erl
        Unload Me
        Load Me
        MsgBox _
            "Duplicate Or Number for the last payment. Pls re-enter last payment and double check if balance is correct"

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
            'if cancel button
            'Call autoNumber
104         btnClose.Caption = "&Close"
106         btnAddpayment.Caption = "&Add Payment"
108         txtSearch.Enabled = True
110         txtCode.Text = ""
112         txtCollector.Text = ""
114         txtFCollector.Text = ""
116         txtOR.Text = ""
118         txtLoanID.Text = ""
120         txtCustomer.Text = ""
122         txtFirstname.Text = ""
124         txtPrincipal.Text = ""
126         txtAmortization.Text = ""
128         txtDateRelease.Text = ""
130         txtMaturity.Text = ""
132         txtTotaltAmortization.Text = ""
134         txtPaymentmade.Text = ""
136         txtTotaltBalance.Text = ""
138         txtTotalBalance.Text = ""
140         txtAmountPaid.Text = ""
142         txtNewBalance.Text = ""
144         txtCode.Enabled = False
146         txtAmountPaid.Enabled = False
148         txtOR.Text = lblAuOR.Caption
150         dtDate.Enabled = False

            ' Call autonumber
152         If rsPayment.State = 1 Then _
                rsPayment.Close
154         rsPayment.Open _
                "Select TOP 1 * from tblPayment Order By ID desc"
156         Set DataGrid1.DataSource = rsPayment
158         DataGrid1.Width = Me.Width
160         DataGrid1.Columns(0).Width = 0
162         DataGrid1.Columns(1).Width = 1100
164         DataGrid1.Columns(3).Width = 900
166         DataGrid1.Columns(4).Width = 900
            '172         DataGrid1.Columns(6).Width = 1200
            '174         DataGrid1.Columns(7).Width = 1000
            '176         DataGrid1.Columns(8).Width = 1000
            '178         DataGrid1.Columns(9).Width = 1100
            '180         DataGrid1.Columns(10).Width = 1100
            '182         DataGrid1.Columns(12).Width = 1100
            '184         DataGrid1.Columns(15).Width = 1100
        End If

        'MDIForm1.Picture1.Visible = True
        '<EhFooter>
        'TxtLog "Exited btnClose_Click"
        Exit Sub

btnClose_Click_Err:
        ErrReport Err.Description, _
            "LendingClientV2.frm_payment.btnClose_Click" _
            & "--->" & txtOR.Text & "/" & _
            txtLoanID.Text & "/" & _
            lblCuCode.Caption, Erl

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
            "LendingClientV2.frm_payment.DataGrid1_KeyPress" _
            & "--->" & txtOR.Text & "/" & _
            txtLoanID.Text & "/" & _
            lblCuCode.Caption, Erl

        Resume Next

        '</EhFooter>

End Sub

Private Sub dtDate_Change()

        '<EhHeader>
        On Error GoTo dtDate_Change_Err

        'TxtLog "Entered dtDate_Change"
        '</EhHeader>
        If lblCollectorCode.Caption = "" Then _
            Exit Sub
100     If rsCollData.State = 1 Then _
            rsCollData.Close
102     rsCollData.Open _
            "Select * from tblColl_Data where Code = " _
            & lblCollectorCode.Caption & _
            " and  DateEmployed <= #" & _
            dtDate.Value & _
            "# order by DateEmployed DESC"

104     If rsCollData.RecordCount <> 0 Then
106         rsCollData.MoveFirst
108         txtCollector.Text = _
                rsCollData!lastname
110         lblCollectorFname.Caption = _
                rsCollData!firstname
112         txtFCollector.Text = _
                rsCollData!firstname
        Else
114         lblCollectorFname.Caption = ""
116         txtCollector.Text = ""
118         txtFCollector.Text = ""
        End If

        '<EhFooter>
        'TxtLog "Exited dtDate_Change"
        Exit Sub

dtDate_Change_Err:
        ErrReport Err.Description, _
            "LendingClientV2.frm_payment.dtDate_Change" _
            & "--->" & txtOR.Text & "/" & _
            txtLoanID.Text & "/" & _
            lblCuCode.Caption, Erl

        Resume Next

        '</EhFooter>

End Sub

Private Sub dtDate_Click()

        '<EhHeader>
        On Error GoTo dtDate_Click_Err

        'TxtLog "Entered dtDate_Click"
        '</EhHeader>
100     If rsCollData.State = 1 Then _
            rsCollData.Close
102     rsCollData.Open _
            "Select * from tblColl_Data where Code = " _
            & Val(lblCollectorCode.Caption) & _
            " and  DateEmployed <= #" & _
            dtDate.Value & _
            "# order by DateEmployed DESC"

104     If rsCollData.RecordCount <> 0 Then
106         rsCollData.MoveFirst
108         txtCollector.Text = _
                rsCollData!lastname
110         lblCollectorFname.Caption = _
                rsCollData!firstname
112         txtFCollector.Text = _
                rsCollData!firstname
        Else
114         lblCollectorFname.Caption = ""
116         txtCollector.Text = ""
118         txtFCollector.Text = ""
        End If

        '<EhFooter>
        'TxtLog "Exited dtDate_Click"
        Exit Sub

dtDate_Click_Err:
        ErrReport Err.Description, _
            "LendingClientV2.frm_payment.dtDate_Click" _
            & "--->" & txtOR.Text & "/" & _
            txtLoanID.Text & "/" & _
            lblCuCode.Caption, Erl

        Resume Next

        '</EhFooter>

End Sub

Private Sub Form_Load()

        '<EhHeader>
        On Error GoTo Form_Load_Err

        'TxtLog "Entered Form_Load"
        '</EhHeader>

        'hide the  unnecessary label
        dtDate.Value = Date
100     lblBalance.Visible = False
102     lblTime.Visible = False
104     lblUserlevel.Visible = False
106     lblTotalPayment.Visible = False
108     Label_NewOr.Visible = False
110     lblCollectorCode.Visible = False
112     lblOver.Visible = False
114     lblLblLoanTypeDisplayFlash = _
            "IMPORTANT NOTIFICATION WILL BE SHOWN HERE"
116     txtTotaltAmortization = ""
118     txtPaymentmade = ""
120     txtTotaltBalance = ""
122     txtTotalBalance = ""
124     txtNewBalance = ""
        'Benjamin
126     Call connect
128     Call Loan
130     Call Customer
132     Call Collector
134     Call payment
        '136     Call Trail
138     Call CollData
140     Call payment1
        '142     Call paymentORnum
142     Me.Show
144     Me.SetFocus
146     Me.WindowState = vbMaximized
148     btnAddpayment.SetFocus

        'TODO: comment out
        'If rsPayment.State = 1 Then rsPayment.Close
        'rsPayment.Open "Select TOP 25 * from tblPayment where Code <> -1 Order By ID desc"
        'Call autoNumber
        'Set DataGrid1.DataSource = rsPayment
        'TODO: comment out
        '156     DataGrid1.Width = Me.Width
        '158     DataGrid1.Columns(0).Width = 0
        '160     DataGrid1.Columns(1).Width = 1100
        '162     DataGrid1.Columns(3).Width = 900
        '164     DataGrid1.Columns(4).Width = 900
        '132     DataGrid1.Columns(6).Width = 1200
        '134     DataGrid1.Columns(7).Width = 1000
        '136     DataGrid1.Columns(8).Width = 1000
        '138     DataGrid1.Columns(9).Width = 1100
        '140     DataGrid1.Columns(10).Width = 1100
        '142     DataGrid1.Columns(12).Width = 1100
        '144     DataGrid1.Columns(15).Width = 1100
        '
        '150     With Me
        '152         .Top = (Screen.Height - .Height) / 2
        '154         .Left = (Screen.Width - .Width) / 2
        '        End With
        '<EhFooter>
        'TxtLog "Exited Form_Load"
        Exit Sub

Form_Load_Err:
        ErrReport Err.Description, _
            "LendingClientV2.frm_payment.Form_Load" _
            & "--->" & txtOR.Text & "/" & _
            txtLoanID.Text & "/" & _
            lblCuCode.Caption, Erl

        Resume Next

        '</EhFooter>

End Sub

Private Sub Timer1_Timer()

    '<EhHeader>
    On Error Resume Next

    '</EhHeader>

    txtTodayDate.Text = Now
    lblTime.Caption = Time

    If btnAddpayment.Caption = "Save Payment" Then
        dtDate.Value = Date
    End If

    Timer1.Enabled = True
End Sub

Private Sub txtAmountPaid_Change()

        '<EhHeader>
        On Error GoTo txtAmountPaid_Change_Err

        'TxtLog "Entered txtAmountPaid_Change"
        '</EhHeader>
100     If Val(txtCode) = 0 Then Exit Sub
102     Call Compute

        '<EhFooter>
        'TxtLog "Exited txtAmountPaid_Change"
        Exit Sub

txtAmountPaid_Change_Err:
        ErrReport Err.Description, _
            "LendingClientV2.frm_payment.txtAmountPaid_Change" _
            & "--->" & txtOR.Text & "/" & _
            txtLoanID.Text & "/" & _
            lblCuCode.Caption, Erl

        Resume Next

        '</EhFooter>

End Sub

'Private Sub txtAmountPaid_GotFocus()
'    '    txtCode_KeyPress (13)
'End Sub
Private Sub txtAmountPaid_KeyPress(KeyAscii As _
    Integer)

        '<EhHeader>
        On Error GoTo txtAmountPaid_KeyPress_Err

        'TxtLog "Entered txtAmountPaid_KeyPress"
        '</EhHeader>
        Dim strvalid As String

100     strvalid = "0987654321"

102     If InStr(1, strvalid, Chr$(KeyAscii)) Then
104     ElseIf KeyAscii = 8 Then
106         KeyAscii = 8
108     ElseIf KeyAscii = 13 Then
            'txtTotaltAmortization.Text = txtAmortization.Text
110         Call Compute
            '   btnAddpayment.SetFocus
112         Call btnAddpayment_Click
        Else
114         KeyAscii = 0
116         Call Compute
        End If

        '<EhFooter>
        'TxtLog "Exited txtAmountPaid_KeyPress"
        Exit Sub

txtAmountPaid_KeyPress_Err:
        ErrReport Err.Description, _
            "LendingClientV2.frm_payment.txtAmountPaid_KeyPress" _
            & "--->" & txtOR.Text & "/" & _
            txtLoanID.Text & "/" & _
            lblCuCode.Caption, Erl

        Resume Next

        '</EhFooter>

End Sub

Private Sub txtAmountPaid_LostFocus()

        '<EhHeader>
        On Error GoTo txtAmountPaid_LostFocus_Err

        'TxtLog "Entered txtAmountPaid_LostFocus"
        '</EhHeader>

100     txtTotaltAmortization.Text = _
            txtAmortization.Text
102     Call Compute

        '<EhFooter>
        'TxtLog "Exited txtAmountPaid_LostFocus"
        Exit Sub

txtAmountPaid_LostFocus_Err:
        ErrReport Err.Description, _
            "LendingClientV2.frm_payment.txtAmountPaid_LostFocus" _
            & "--->" & txtOR.Text & "/" & _
            txtLoanID.Text & "/" & _
            lblCuCode.Caption, Erl

        Resume Next

        '</EhFooter>

End Sub

'**************************************
' Name: Count Days Between Two Dates (wi
'     th or without weekends)
' Description:Counts the number of days
'     between two dates with a choice to inclu
'     de/exclude the number weekend days in th
'     e total count. This can be used to calcu
'     late items like day-based thresholds.
'This can modified (by your own modifications) to exclude specific days like holidays.
' By: Todd Main (from psc cd)
'
'
' Inputs:dtFirstDate
'dtSecondDate
'fNoWeekend
'
' Returns:Integer number of days between
'     two dates.
'
'Assumes:None
'
'Side Effects:None known.
'**************************************
Public Function CountDays(dtFirstDate As Date, _
                          dtSecondDate As Date, _
                          Optional fNoWeekend As Boolean = True) As Integer

    Dim dtFirstDateTemp As Date 'Hold date to do calculations with

    dtFirstDateTemp = dtFirstDate

    Dim intWeekendDays As Integer 'Holds weekend days

    If dtFirstDate = dtSecondDate Then Exit _
        Function
    If dtFirstDate > dtSecondDate Then

        Exit Function 'Stops you from messing up this calculation, returns "0"

    Else

        If fNoWeekend = True Then

            Do

                If (Weekday(dtFirstDateTemp) = _
                    1) Then
                    intWeekendDays = _
                        intWeekendDays + 1
                End If

                dtFirstDateTemp = DateAdd("d", _
                    1, dtFirstDateTemp)
            Loop Until DateSerial(Year( _
                dtFirstDateTemp), Month( _
                dtFirstDateTemp), Day( _
                dtFirstDateTemp)) = DateSerial( _
                Year(dtSecondDate), Month( _
                dtSecondDate), Day( _
                dtSecondDate))

            CountDays = CInt(DateDiff("d", _
                dtFirstDate, dtSecondDate - ( _
                intWeekendDays)))
        Else
            CountDays = CInt(DateDiff("d", _
                dtFirstDate, dtSecondDate))
        End If
    End If

End Function

Private Sub EmergencyLoanSaveAfterPayment()

        '
        '<EhHeader>
        On Error GoTo _
            EmergencyLoanSaveAfterPayment_Err

        'TxtLog "Entered EmergencyLoanSaveAfterPayment"
        '</EhHeader>
100     If rsLoan.State = 1 Then rsLoan.Close
102     rsLoan.Open _
            "Select * from tblLoan where Code = " _
            & Val(txtCode.Text) & _
            " and Status = '" & "Good" & _
            "' and TotalAmortization > 0 and LoanType = 2 order by LoanID DESC"

104     With rsLoan
106         txtLoanID.Text = !LoanID
108         txtCollector.Text = !Collector
110         txtFCollector.Text = !CollectorFname
112         txtCustomer.Text = !Customer
114         txtFirstname.Text = !firstname
116         txtPrincipal.Text = !Principal
118         txtDateRelease.Text = !DateRelease
120         DTPicker2.Value = !DateRelease

            Dim NumberOfDays As Integer

            Dim strDate      As Date

122         strDate = Format(Now, "dd/MMM/yyyy")
124         NumberOfDays = CountDays( _
                !DateRelease, strDate, True)
            txtNumberOfDays = NumberOfDays

            'compute remaining balance
126         If NumberOfDays < 1 Then _
                NumberOfDays = 1
128         txtAmortization.Text = Int( _
                !Principal * NumberOfDays * _
                0.01) + !Principal

            'Dim RemainBalance, TotalBalNewPrincipal As Integer
            'edited
            'TODO: Remove unused variable
            Dim RemainBalance As Integer

130         RemainBalance = _
                txtAmortization.Text - _
                !TotalPayment
132         lblTotalPayment.Caption = _
                !TotalPayment

134         Select Case Val(RemainBalance)

                Case Is < !Principal
136                 txtAmortization.Text = ( _
                        !Principal * _
                        NumberOfDays * 0.01) + _
                        !Principal
138                 txtTotaltAmortization.Text _
                        = (!Principal * _
                        NumberOfDays * 0.01) + _
                        !Principal
140                 txtTotaltBalance = Val( _
                        txtTotaltAmortization.Text) _
                        - Val( _
                        lblTotalPayment.Caption)
142                 txtTotalBalance.Text = _
                        txtTotaltBalance
144                 txtPaymentmade = !TotalPayment
146                 lblTotalPayment.Caption = _
                        !TotalPayment

                    'TODO: old code if balance less than the principal
                    '
                    '                    'txtAmortization.Text = !TotalAmortization + ((Val(!TotalAmortization) * _
                    '                     0.01) * NumberOfDays)
                    '136                 TotalBalNewPrincipal = (RemainBalance * NumberOfDays * 0.01) + ( _
                    '                            !principal * 0.01) + !principal
                    '                    'TotalBalNewPrincipal = ((RemainBalance * NumberOfDays * 0.01) - RemainBalance) + !principal + RemainBalance
                    '                    'TotalBalanceOLDPrincipal = (!principal * NumberOfDays * 0.01) + !principal
                    '138                 txtAmortization.Text = TotalBalNewPrincipal
                    '140                 txtTotaltAmortization.Text = Val(txtAmortization.Text)
                    '142                 txtPaymentmade = !TotalPayment
                    '144                 lblTotalPayment.Caption = !TotalPayment
148             Case Is > !Principal
150                 txtAmortization.Text = ( _
                        !Principal * _
                        NumberOfDays * 0.01) + _
                        !Principal
152                 txtTotaltAmortization.Text _
                        = (!Principal * _
                        NumberOfDays * 0.01) + _
                        !Principal
154                 txtTotaltBalance = Val( _
                        txtTotaltAmortization.Text) _
                        - Val( _
                        lblTotalPayment.Caption)
156                 txtTotalBalance.Text = _
                        txtTotaltBalance
158                 txtPaymentmade = !TotalPayment
160                 lblTotalPayment.Caption = _
                        !TotalPayment

162             Case Is = !Principal
164                 txtAmortization.Text = ( _
                        !Principal * _
                        NumberOfDays * 0.01) + _
                        !Principal
166                 txtTotaltAmortization.Text _
                        = (!Principal * _
                        NumberOfDays * 0.01) + _
                        !Principal
            End Select

168         txtTotalBalance.Text = RemainBalance
            'txtMaturity.Text = strDate
            'txtTotalBalance.Text = txtTotaltBalance
170         lblCollectorCode.Caption = _
                !CollectorCode
            'lblCollectorFname.Caption = !CollectorFname
172         lblCuCode.Caption = !code
        End With

        '<EhFooter>
        'TxtLog "Exited EmergencyLoanSaveAfterPayment"
        Exit Sub

EmergencyLoanSaveAfterPayment_Err:
        ErrReport Err.Description, _
            "LendingClientV2.frm_payment.EmergencyLoanSaveAfterPayment" _
            & "--->" & txtOR.Text & "/" & _
            txtLoanID.Text & "/" & _
            lblCuCode.Caption, Erl

        Resume Next

        '</EhFooter>

End Sub

Private Sub RegularLoanDataDisplay()

        '<EhHeader>
        On Error GoTo RegularLoanDataDisplay_Err

        'TxtLog "Entered RegularLoanDataDisplay"
        '</EhHeader>
        'for regular loan saving
100     If rsLoan.State = 1 Then rsLoan.Close
102     rsLoan.Open _
            "Select * from tblLoan where Code = " _
            & Val(txtCode.Text) & _
            " and Status = '" & "Good" & _
            "' and TotalAmortization > 0 and LoanType <>2 order by LoanID DESC"

104     With rsLoan
106         txtLoanID.Text = !LoanID
108         txtCollector.Text = !Collector
110         txtFCollector.Text = !CollectorFname
112         txtCustomer.Text = !Customer
114         txtFirstname.Text = !firstname
116         txtPrincipal.Text = !Principal
118         txtAmortization.Text = !total ' is this really needed
120         txtTotaltAmortization.Text = !total
122         txtDateRelease.Text = !DateRelease 'is this needed check later
124         DTPicker2.Value = !DateRelease
126         txtMaturity.Text = !Maturity
            'txtTotalBalance.Text = !TotalAmortization
128         lblTotalPayment.Caption = _
                !TotalPayment
130         lblCollectorCode.Caption = _
                !CollectorCode
132         lblCollectorFname.Caption = _
                !CollectorFname
134         lblCuCode.Caption = !code
136         txtPaymentmade.Text = _
                lblTotalPayment.Caption
        End With

        '<EhFooter>
        'TxtLog "Exited RegularLoanDataDisplay"
        Exit Sub

RegularLoanDataDisplay_Err:
        ErrReport Err.Description, _
            "LendingClientV2.frm_payment.RegularLoanDataDisplay" _
            & "--->" & txtOR.Text & "/" & _
            txtLoanID.Text & "/" & _
            lblCuCode.Caption, Erl

        Resume Next

        '</EhFooter>

End Sub

'Private Sub txtCode_GotFocus()
'    '    refresh_form_payment
'End Sub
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

            'Searching for existing Loan based on Code and Loan Type first then check if they exit react based on that value
            'Regular loan first
118         If rsLoan.State = 1 Then rsLoan.Close
120         rsLoan.Open _
                "Select * from tblLoan where Code = " _
                & Val(txtCode.Text) & _
                " and Status = '" & "Good" & _
                "' and TotalAmortization > 0 and loantype <> 2 order by LoanID DESC"

            Dim NumberOfRegularLoanActive As _
                Integer

122         NumberOfRegularLoanActive = _
                rsLoan.RecordCount

            'check number of records if more than 1 then its invalid flag by displaying
124         Select Case NumberOfRegularLoanActive

                Case 0
                    'no record found
                    MsgBox _
                        "No Regular loan record found.", _
                        vbInformation
                    'txtCode.Text = ""
                    'refresh_form_payment
                    txtCode.SetFocus

126             Case 1
128                 lblLblLoanTypeDisplayFlash _
                        = _
                        lblLblLoanTypeDisplayFlash _
                        & _
                        " One Regular Loan for customer " _
                        & rsLoan!code

130             Case 2
132                 lblLblLoanTypeDisplayFlash _
                        = _
                        "Two Regular Loan for customer " _
                        & rsLoan!code & _
                        " - invalid please check"

134             Case Else
136                 lblLblLoanTypeDisplayFlash _
                        = _
                        "More than Two Regular Loan - so invalid please check"
            End Select

            'Emergency loan 2nd
138         If rsLoan.State = 1 Then rsLoan.Close
140         rsLoan.Open _
                "Select * from tblLoan where Code = " _
                & Val(txtCode.Text) & _
                " and Status = '" & "Good" & _
                "' and TotalAmortization > 0 and loantype = 2 order by LoanID DESC"

            Dim NumberOfEMERGENCYLoanActive As _
                Integer

142         NumberOfEMERGENCYLoanActive = _
                rsLoan.RecordCount

144         Select Case _
                NumberOfEMERGENCYLoanActive

                Case 0

146             Case 1
148                 lblLblLoanTypeDisplayFlash _
                        = _
                        "One EMERGENCY Loan for customer " _
                        & rsLoan!code

150             Case 2
152                 lblLblLoanTypeDisplayFlash _
                        = _
                        "Two EMERGENCY Loan - invalid please check for customer " _
                        & rsLoan!code

154             Case Else
156                 lblLblLoanTypeDisplayFlash _
                        = _
                        "More than Two EMERGENCY Loan - so invalid please check for customer " _
                        & rsLoan!code
            End Select

158         If NumberOfEMERGENCYLoanActive = 1 _
                And NumberOfRegularLoanActive = _
                1 Then

                Dim ForRegularPayment As Integer

160             ForRegularPayment = MsgBox( _
                    "Client No. " & rsLoan!code _
                    & _
                    " has 2 loans. A regualr loan and emergency . Is this for Regular loan repayment?", _
                    vbYesNo, "Question")

162             Select Case ForRegularPayment

                    Case vbYes
164                     Call _
                            RegularLoanDataDisplay
166                     lblLblLoanTypeDisplayFlash _
                            = "Regular Loan"

168                 Case vbNo
170                     Call _
                            EmergencyLoanSaveAfterPayment
172                     lblLblLoanTypeDisplayFlash _
                            = "Emergency Loan" _
                            & _
                            " for Client No. " _
                            & rsLoan!code
                End Select

174         ElseIf NumberOfEMERGENCYLoanActive _
                = 1 Then
176             Call EmergencyLoanSaveAfterPayment
178         ElseIf NumberOfRegularLoanActive = _
                1 Then
180             Call RegularLoanDataDisplay
182         ElseIf NumberOfEMERGENCYLoanActive _
                = 0 And _
                NumberOfRegularLoanActive = 0 _
                Then
                'no record found
184             lblLblLoanTypeDisplayFlash = _
                    "No Regular or EMERGENCY LOAN record found." _
                    & txtCode
186             txtCode.Text = ""
188             txtCode.SetFocus

                Exit Sub

            End If

190         Call CollectorDataSub
192         txtAmountPaid.SetFocus
194         txtPaymentmade.Text = _
                lblTotalPayment.Caption
196         Call Compute
198         txtAmountPaid.SetFocus
        Else
200         KeyAscii = 0
        End If

        '<EhFooter>
        'TxtLog "Exited txtCode_KeyPress"
        Exit Sub

txtCode_KeyPress_Err:
        ErrReport Err.Description, _
            "LendingClientV2.frm_payment.txtCode_KeyPress" _
            & "--->" & txtOR.Text & "/" & _
            txtLoanID.Text & "/" & _
            lblCuCode.Caption, Erl

        Resume Next

        '</EhFooter>

End Sub

Private Sub CollectorDataSub()

        '<EhHeader>
        On Error GoTo CollectorDataSub_Err

        'TxtLog "Entered CollectorDataSub"
        '</EhHeader>
        'Collector Data
100     If rsCollData.State = 1 Then _
            rsCollData.Close
102     rsCollData.Open _
            "Select * from tblColl_Data where Code = " _
            & Val(lblCollectorCode.Caption) & _
            " and  DateEmployed <= #" & _
            dtDate.Value & _
            "# order by DateEmployed DESC"

104     If rsCollData.RecordCount <> 0 Then
106         rsCollData.MoveFirst
108         txtCollector.Text = _
                rsCollData!lastname
110         lblCollectorFname.Caption = _
                rsCollData!firstname
112         txtFCollector.Text = _
                rsCollData!firstname
        Else
114         lblCollectorFname.Caption = ""
116         txtCollector.Text = ""
118         txtFCollector.Text = ""
        End If

        '<EhFooter>
        'TxtLog "Exited CollectorDataSub"
        Exit Sub

CollectorDataSub_Err:
        ErrReport Err.Description, _
            "LendingClientV2.frm_payment.CollectorDataSub" _
            & "--->" & txtOR.Text & "/" & _
            txtLoanID.Text & "/" & _
            lblCuCode.Caption, Erl

        Resume Next

        '</EhFooter>

End Sub

Private Sub cmdSOAStatement_Click()

        '<EhHeader>
        On Error GoTo cmdSOAStatement_Click_Err

        'TxtLog "Entered cmdSOAStatement_Click"
        '</EhHeader>
        If txtSearch.Text = "" Then
            MsgBox "Type Search first"
            txtSearch.Enabled = True
        End If

        txtSearch.SetFocus

        If rsPayment.RecordCount = 0 Then Exit Sub

100     With rsPayment
102         Unload rep_cpr

104         If rsPayment.EOF Then
106             lblLblLoanTypeDisplayFlash = _
                    "Please search customer first................. "
            Else
108             Call rep_cpr.pASScODE4SOA(!code)
            End If

110         rep_cpr.Show
        End With

        '<EhFooter>
        'TxtLog "Exited cmdSOAStatement_Click"
        Exit Sub

cmdSOAStatement_Click_Err:
        ErrReport Err.Description, _
            "LendingClientV2.frm_payment.cmdSOAStatement_Click" _
            & "--->" & txtOR.Text & "/" & _
            txtLoanID.Text & "/" & _
            lblCuCode.Caption, Erl

        Resume Next

        '</EhFooter>

End Sub

'Private Sub txtCode_LostFocus()
'    'txtCode_KeyPress (13)
'End Sub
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
                '104             rsPayment.Open "Select * from tblPayment where ((Customer like '" & _
                '                        txtSearch.Text & "%') and (Customer <> 'Over')) or ID like '" & _
                '                        Val(txtSearch.Text) & "%' or  loanid like '" & Val( _
                '                        txtSearch.Text) & "%' or((Code like '%" & Val(txtSearch.Text) & _
                '                        "%') and (Code <> -1)) or Date like '" & txtSearch.Text & _
                '                        "%' or DateEncoded like '" & txtSearch.Text & _
                '                        "%' Order By ID desc"
                '                        Select Case rsPayment.RecordCount
104             rsPayment.Open _
                    "Select * from tblPayment where Customer like '" _
                    & txtSearch.Text & _
                    "%' or ID like '" & Val( _
                    txtSearch.Text) & _
                    "%' or  loanid like '" & _
                    Val(txtSearch.Text) & _
                    "%' or Code like '" & Val( _
                    txtSearch.Text) & _
                    "%' Order By ID desc"

106             Select Case rsPayment.RecordCount

                    Case 0
108                     MsgBox "Not match"
                End Select

110             Set DataGrid1.DataSource = _
                    rsPayment
        End Select

        '<EhFooter>
        'TxtLog "Exited txtSearch_KeyPress"
        Exit Sub

txtSearch_KeyPress_Err:
        ErrReport Err.Description, _
            "LendingClientV2.frm_payment.txtSearch_KeyPress" _
            & "--->" & txtOR.Text & "/" & _
            txtLoanID.Text & "/" & _
            lblCuCode.Caption, Erl

        Resume Next

        '</EhFooter>

End Sub
