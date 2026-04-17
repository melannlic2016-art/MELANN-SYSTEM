VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form frm_Loan 
   BackColor       =   &H0080FF80&
   Caption         =   "frmLoan"
   ClientHeight    =   9870
   ClientLeft      =   210
   ClientTop       =   2580
   ClientWidth     =   20370
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   9870
   ScaleWidth      =   20370
   WindowState     =   2  'Maximized
   Begin VB.Frame Frame1 
      Caption         =   "REGULAR LOAN FILE  MAINTENANCE"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   10575
      Left            =   120
      TabIndex        =   0
      Top             =   480
      Width           =   20055
      Begin VB.CommandButton cmdPrintDisclosure 
         Caption         =   "Print Disclosure Statement"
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
         Left            =   9960
         TabIndex        =   106
         Top             =   8160
         Width           =   1815
      End
      Begin VB.CommandButton cmdGenerateDisclosure 
         Caption         =   "Generate Disclosure"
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
         Left            =   7650
         TabIndex        =   105
         Top             =   8160
         Width           =   1815
      End
      Begin VB.CommandButton cmdSOAStatement 
         Caption         =   "SOA(Statement of Account)"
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
         Left            =   5340
         TabIndex        =   103
         Top             =   8160
         Width           =   1815
      End
      Begin MSDataGridLib.DataGrid DataGrid1 
         Height          =   2055
         Left            =   120
         TabIndex        =   59
         Top             =   6000
         Width           =   19695
         _ExtentX        =   34740
         _ExtentY        =   3625
         _Version        =   393216
         AllowUpdate     =   -1  'True
         AllowArrows     =   -1  'True
         Enabled         =   -1  'True
         HeadLines       =   1
         RowHeight       =   15
         TabAction       =   1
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
      Begin VB.TextBox txtLifeInsurance 
         Alignment       =   2  'Center
         BackColor       =   &H0080FFFF&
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
         Height          =   405
         Left            =   8760
         TabIndex        =   94
         Top             =   4920
         Width           =   3975
      End
      Begin VB.TextBox txtMature 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H0080FFFF&
         Enabled         =   0   'False
         Height          =   375
         Left            =   8040
         TabIndex        =   80
         Top             =   2520
         Width           =   2175
      End
      Begin VB.Frame Period 
         Caption         =   "Period"
         Height          =   1215
         Left            =   240
         TabIndex        =   72
         Top             =   3960
         Width           =   4815
         Begin VB.TextBox txtPeriodPaMore 
            Height          =   405
            Left            =   2760
            TabIndex        =   104
            Top             =   720
            Width           =   1695
         End
         Begin VB.OptionButton OptMonth 
            Caption         =   "1.5 Months"
            Height          =   495
            Index           =   1
            Left            =   240
            TabIndex        =   77
            Top             =   600
            Width           =   1215
         End
         Begin VB.OptionButton OptMonth 
            Caption         =   "1 Month"
            Height          =   495
            Index           =   0
            Left            =   240
            TabIndex        =   76
            Top             =   240
            Value           =   -1  'True
            Width           =   1215
         End
         Begin VB.OptionButton OptMonth 
            Caption         =   "2 Months"
            Height          =   495
            Index           =   2
            Left            =   1440
            TabIndex        =   75
            Top             =   240
            Width           =   1215
         End
         Begin VB.OptionButton OptMonth 
            Caption         =   "3 Months"
            Height          =   495
            Index           =   4
            Left            =   2760
            TabIndex        =   74
            Top             =   240
            Width           =   1215
         End
         Begin VB.OptionButton OptMonth 
            Caption         =   "2.5 Months"
            Height          =   495
            Index           =   3
            Left            =   1440
            TabIndex        =   73
            Top             =   600
            Width           =   1215
         End
      End
      Begin VB.Frame Frame6 
         Caption         =   "LOAN TYPE"
         Height          =   855
         Left            =   240
         TabIndex        =   65
         Top             =   3000
         Width           =   3135
         Begin VB.OptionButton OptType 
            Caption         =   "Emergency"
            Height          =   495
            Index           =   1
            Left            =   1800
            TabIndex        =   67
            Top             =   240
            Visible         =   0   'False
            Width           =   1215
         End
         Begin VB.OptionButton OptType 
            Caption         =   "Regular"
            Height          =   255
            Index           =   0
            Left            =   360
            TabIndex        =   66
            Top             =   360
            Value           =   -1  'True
            Width           =   1215
         End
      End
      Begin VB.TextBox txtTerms 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H0080FFFF&
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   5520
         TabIndex        =   64
         TabStop         =   0   'False
         Text            =   "30"
         Top             =   3360
         Width           =   1335
      End
      Begin VB.TextBox txtInterestRate 
         Alignment       =   2  'Center
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   3720
         TabIndex        =   20
         Text            =   "6"
         Top             =   3360
         Width           =   1335
      End
      Begin VB.Frame Frame5 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1815
         Left            =   16080
         TabIndex        =   9
         Top             =   840
         Width           =   2415
         Begin VB.TextBox txtOverToCus 
            Height          =   405
            Left            =   240
            TabIndex        =   28
            TabStop         =   0   'False
            Text            =   "0"
            Top             =   720
            Width           =   1935
         End
         Begin VB.Label lblAddedTo 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Added to Total Charges"
            ForeColor       =   &H000000FF&
            Height          =   195
            Left            =   360
            TabIndex        =   84
            Top             =   360
            Width           =   1920
         End
         Begin VB.Label Label10 
            Caption         =   "Over to Customer:"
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
            Left            =   120
            TabIndex        =   27
            Top             =   0
            Width           =   2175
         End
      End
      Begin MSComCtl2.DTPicker DTPicker2 
         Height          =   495
         Left            =   18720
         TabIndex        =   56
         TabStop         =   0   'False
         Top             =   2640
         Visible         =   0   'False
         Width           =   1935
         _ExtentX        =   3413
         _ExtentY        =   873
         _Version        =   393216
         Format          =   249298945
         CurrentDate     =   41939
      End
      Begin VB.TextBox txtFCollector 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H0080FFFF&
         Enabled         =   0   'False
         Height          =   375
         Left            =   10560
         TabIndex        =   100
         TabStop         =   0   'False
         Top             =   600
         Width           =   2175
      End
      Begin VB.Frame lll 
         Caption         =   "Collector Charges"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1815
         Left            =   13320
         TabIndex        =   8
         Top             =   840
         Width           =   2535
         Begin VB.TextBox txtNotPosted 
            Height          =   375
            Left            =   1200
            TabIndex        =   33
            TabStop         =   0   'False
            Text            =   "0"
            Top             =   1200
            Width           =   1215
         End
         Begin VB.TextBox txtCharge 
            Height          =   405
            Left            =   1200
            MaxLength       =   4
            TabIndex        =   26
            TabStop         =   0   'False
            Text            =   "0"
            Top             =   720
            Width           =   1215
         End
         Begin VB.Label lblDeductedTo 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Deducted to Total Charges"
            ForeColor       =   &H000000FF&
            Height          =   195
            Left            =   360
            TabIndex        =   83
            Top             =   360
            Width           =   1920
         End
         Begin VB.Label lblLabel10 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Not Posted:"
            Height          =   195
            Left            =   120
            TabIndex        =   34
            Top             =   1320
            Width           =   840
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Height          =   195
            Left            =   360
            TabIndex        =   10
            Top             =   240
            Visible         =   0   'False
            Width           =   45
         End
         Begin VB.Label lblCharge 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Charge :"
            Height          =   195
            Left            =   120
            TabIndex        =   25
            Top             =   720
            Width           =   600
         End
      End
      Begin VB.TextBox txtCode 
         Enabled         =   0   'False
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
         Height          =   555
         Left            =   1920
         TabIndex        =   17
         Top             =   1080
         Width           =   3135
      End
      Begin VB.TextBox txtCustomer 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H0080FFFF&
         Enabled         =   0   'False
         Height          =   375
         Left            =   8040
         TabIndex        =   31
         TabStop         =   0   'False
         Top             =   1080
         Width           =   2175
      End
      Begin VB.TextBox txtCollector 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H0080FFFF&
         Enabled         =   0   'False
         Height          =   375
         Left            =   8040
         TabIndex        =   99
         TabStop         =   0   'False
         Top             =   600
         Width           =   2175
      End
      Begin VB.TextBox txtFirstname 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H0080FFFF&
         Enabled         =   0   'False
         Height          =   375
         Left            =   10560
         TabIndex        =   32
         TabStop         =   0   'False
         Top             =   1080
         Width           =   2175
      End
      Begin VB.TextBox txtLoanID 
         Appearance      =   0  'Flat
         BackColor       =   &H0080FFFF&
         Enabled         =   0   'False
         Height          =   285
         Left            =   18000
         TabIndex        =   97
         TabStop         =   0   'False
         Top             =   0
         Visible         =   0   'False
         Width           =   2175
      End
      Begin VB.TextBox txtSearch 
         Height          =   375
         Left            =   2040
         TabIndex        =   58
         Top             =   5520
         Width           =   3135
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
         Left            =   3030
         TabIndex        =   62
         Top             =   8160
         Width           =   1815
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
         Height          =   615
         Left            =   720
         TabIndex        =   61
         Top             =   8160
         Width           =   1815
      End
      Begin VB.Frame Frame4 
         Height          =   1695
         Left            =   13320
         TabIndex        =   36
         Top             =   2760
         Width           =   5295
         Begin VB.TextBox txtLoanTotal 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H0080FFFF&
            Enabled         =   0   'False
            Height          =   375
            Left            =   2880
            TabIndex        =   51
            TabStop         =   0   'False
            Text            =   "txtLoanTotal"
            Top             =   1200
            Width           =   2175
         End
         Begin VB.TextBox txtTotalCharges 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H0080FFFF&
            Enabled         =   0   'False
            Height          =   375
            Left            =   2880
            TabIndex        =   42
            TabStop         =   0   'False
            Text            =   "txtTotalCharges"
            Top             =   600
            Width           =   2175
         End
         Begin VB.TextBox txtP 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H0080FFFF&
            Enabled         =   0   'False
            Height          =   375
            Left            =   2880
            TabIndex        =   38
            TabStop         =   0   'False
            Text            =   "txtP"
            Top             =   120
            Width           =   2175
         End
         Begin VB.Label lblTxtLoanTotalAs 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "txtLoanTotal as Total Loan Released"
            Height          =   675
            Left            =   120
            TabIndex        =   93
            Top             =   1440
            Visible         =   0   'False
            Width           =   2625
         End
         Begin VB.Line Line2 
            BorderColor     =   &H0000C000&
            BorderWidth     =   7
            X1              =   2760
            X2              =   5160
            Y1              =   1080
            Y2              =   1080
         End
         Begin VB.Label Label22 
            Caption         =   "Total for Release:"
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
            Left            =   120
            TabIndex        =   50
            Top             =   1200
            Width           =   2295
         End
         Begin VB.Label Label21 
            Caption         =   "Less: Total Charges"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   120
            TabIndex        =   41
            Top             =   480
            Width           =   1815
         End
         Begin VB.Label Label20 
            AutoSize        =   -1  'True
            Caption         =   "Principal                      :"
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
            Left            =   120
            TabIndex        =   37
            Top             =   120
            Width           =   1815
         End
      End
      Begin VB.Frame Frame3 
         Caption         =   "Loan Breakdown Information"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   855
         Left            =   13680
         TabIndex        =   43
         Top             =   4440
         Width           =   4695
         Begin VB.TextBox txtTotalAmortization 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BackColor       =   &H0080FFFF&
            Enabled         =   0   'False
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
            Height          =   375
            Left            =   2400
            TabIndex        =   47
            TabStop         =   0   'False
            Top             =   360
            Width           =   2175
         End
         Begin VB.Label Label19 
            AutoSize        =   -1  'True
            Caption         =   "Total Amortization  :"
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
            Left            =   120
            TabIndex        =   49
            Top             =   480
            Width           =   1740
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "Charges Information"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1815
         Left            =   7080
         TabIndex        =   7
         Top             =   3000
         Width           =   5655
         Begin VB.TextBox txtPassbook 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Height          =   405
            Left            =   3960
            MaxLength       =   3
            TabIndex        =   90
            Top             =   1320
            Width           =   1575
         End
         Begin VB.TextBox txtServicefee 
            Alignment       =   1  'Right Justify
            Height          =   405
            Left            =   1560
            TabIndex        =   89
            Top             =   1320
            Width           =   1455
         End
         Begin VB.TextBox txtDelivery 
            Alignment       =   1  'Right Justify
            BackColor       =   &H000000FF&
            Enabled         =   0   'False
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   405
            Left            =   3960
            MaxLength       =   3
            TabIndex        =   88
            Top             =   360
            Visible         =   0   'False
            Width           =   1575
         End
         Begin VB.TextBox txtCollection 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   405
            Left            =   3960
            MaxLength       =   4
            TabIndex        =   87
            Top             =   840
            Width           =   1575
         End
         Begin VB.TextBox txtPenalty 
            Alignment       =   1  'Right Justify
            Enabled         =   0   'False
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   405
            Left            =   1560
            MaxLength       =   4
            TabIndex        =   22
            Top             =   885
            Width           =   1455
         End
         Begin VB.TextBox txtFireInsurance 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   405
            Left            =   1560
            MaxLength       =   5
            TabIndex        =   21
            Top             =   360
            Width           =   1455
         End
         Begin VB.Label Label15 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Service Fee    :"
            Height          =   195
            Left            =   240
            TabIndex        =   92
            Top             =   1440
            Width           =   1080
         End
         Begin VB.Label Label25 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Passbook         :"
            Height          =   195
            Left            =   3120
            TabIndex        =   91
            Top             =   1440
            Width           =   1155
         End
         Begin VB.Label Label17 
            AutoSize        =   -1  'True
            Caption         =   "Penalty             :"
            Height          =   195
            Left            =   240
            TabIndex        =   24
            Top             =   960
            Width           =   1155
         End
         Begin VB.Label Label14 
            Caption         =   "Collection             :"
            Height          =   255
            Left            =   3120
            TabIndex        =   23
            Top             =   960
            Width           =   1215
         End
         Begin VB.Label Label13 
            AutoSize        =   -1  'True
            Caption         =   "Delivery            :"
            Enabled         =   0   'False
            Height          =   195
            Left            =   3120
            TabIndex        =   14
            Top             =   480
            Visible         =   0   'False
            Width           =   1155
         End
         Begin VB.Label Label12 
            AutoSize        =   -1  'True
            Caption         =   "Insurance   :"
            Height          =   315
            Left            =   240
            TabIndex        =   13
            Top             =   480
            Width           =   1125
         End
      End
      Begin VB.TextBox txtTotal 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H0000FFFF&
         Enabled         =   0   'False
         Height          =   375
         Left            =   16200
         TabIndex        =   39
         TabStop         =   0   'False
         Text            =   "txtTotal"
         Top             =   360
         Visible         =   0   'False
         Width           =   2175
      End
      Begin VB.TextBox txtPrincipal 
         Alignment       =   1  'Right Justify
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   17.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   555
         Left            =   1920
         MaxLength       =   7
         TabIndex        =   18
         Top             =   1620
         Width           =   3135
      End
      Begin MSComCtl2.DTPicker DTPicker1 
         Height          =   375
         Left            =   18720
         TabIndex        =   98
         TabStop         =   0   'False
         Top             =   1080
         Visible         =   0   'False
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   661
         _Version        =   393216
         Enabled         =   0   'False
         Format          =   434569217
         CurrentDate     =   41866
      End
      Begin VB.Timer Timer1 
         Interval        =   1
         Left            =   4680
         Top             =   480
      End
      Begin MSComCtl2.DTPicker dtDateRelease 
         Height          =   615
         Left            =   1920
         TabIndex        =   19
         Top             =   2280
         Width           =   3135
         _ExtentX        =   5530
         _ExtentY        =   1085
         _Version        =   393216
         Enabled         =   0   'False
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   434569217
         CurrentDate     =   41870
      End
      Begin VB.Label lblFormattedPrincipal 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         BorderStyle     =   1  'Fixed Single
         Caption         =   "FormattedPrincipal"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   24
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   585
         Left            =   5445
         TabIndex        =   96
         Top             =   1680
         Width           =   4395
      End
      Begin VB.Label Label16 
         AutoSize        =   -1  'True
         BackColor       =   &H00000000&
         BackStyle       =   0  'Transparent
         Caption         =   "OLD BALANCE  :"
         Height          =   195
         Left            =   7200
         TabIndex        =   95
         Top             =   5040
         Width           =   1245
      End
      Begin VB.Label lblCodeMust 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Required Field"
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
         Left            =   600
         TabIndex        =   86
         Top             =   720
         Width           =   1335
      End
      Begin VB.Label lbl 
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
         Left            =   360
         TabIndex        =   85
         Top             =   720
         Width           =   180
      End
      Begin VB.Line Line3 
         BorderColor     =   &H000000FF&
         BorderStyle     =   4  'Dash-Dot
         X1              =   5280
         X2              =   5280
         Y1              =   360
         Y2              =   5160
      End
      Begin VB.Line Line1 
         BorderStyle     =   5  'Dash-Dot-Dot
         X1              =   240
         X2              =   18840
         Y1              =   5400
         Y2              =   5400
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Total                 :"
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
         Left            =   13560
         TabIndex        =   82
         Top             =   480
         Visible         =   0   'False
         Width           =   1695
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Maturity           :"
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
         Left            =   5640
         TabIndex        =   81
         Top             =   2520
         Width           =   1560
      End
      Begin VB.Label lblDays 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "days"
         Height          =   195
         Left            =   6000
         TabIndex        =   79
         Top             =   3960
         Width           =   450
      End
      Begin VB.Label lblLoanID2 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Loan ID"
         Height          =   195
         Left            =   14040
         TabIndex        =   78
         Top             =   240
         Width           =   1050
      End
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Interest Rate %"
         Height          =   195
         Left            =   3840
         TabIndex        =   71
         Top             =   3120
         Width           =   1080
      End
      Begin VB.Label lblTerms 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Terms"
         Height          =   195
         Left            =   5970
         TabIndex        =   70
         Top             =   3120
         Width           =   435
      End
      Begin VB.Label lbl1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Payment / Day"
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
         Left            =   11280
         TabIndex        =   69
         Top             =   1800
         Width           =   1740
      End
      Begin VB.Label lblPerDay 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "lblPerDay"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   435
         Left            =   11400
         TabIndex        =   68
         Top             =   2160
         Width           =   1725
      End
      Begin VB.Label lblInterestRate 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Interest Rate"
         Height          =   195
         Left            =   18840
         TabIndex        =   63
         Top             =   3240
         Visible         =   0   'False
         Width           =   915
      End
      Begin VB.Label lblLifeInsurance 
         Caption         =   "LifeInsurance"
         Height          =   375
         Left            =   18840
         TabIndex        =   46
         Top             =   3840
         Visible         =   0   'False
         Width           =   1815
      End
      Begin VB.Label lblDtrelease 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Height          =   195
         Left            =   5040
         TabIndex        =   52
         Top             =   3960
         Width           =   45
      End
      Begin VB.Label lblCuCode 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Height          =   195
         Left            =   5640
         TabIndex        =   48
         Top             =   3840
         Visible         =   0   'False
         Width           =   45
      End
      Begin VB.Label lblE 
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
         Height          =   795
         Left            =   1680
         TabIndex        =   54
         Top             =   1800
         Width           =   180
      End
      Begin VB.Label EE 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "SEARCH USING LOAN ID , CUSTOMER CODE OR CUSTOMER NAME"
         Height          =   195
         Left            =   5520
         TabIndex        =   55
         Top             =   5640
         Width           =   5205
      End
      Begin VB.Label lblCollectorFname 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "lblCollectorFname"
         Height          =   195
         Left            =   18600
         TabIndex        =   4
         Top             =   360
         Visible         =   0   'False
         Width           =   1245
      End
      Begin VB.Label lblCollectorCode 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "CollectorCode"
         Height          =   195
         Left            =   18840
         TabIndex        =   5
         Top             =   1680
         Visible         =   0   'False
         Width           =   990
      End
      Begin VB.Label lblCount 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "lblCount"
         Height          =   195
         Left            =   18960
         TabIndex        =   1
         Top             =   720
         Visible         =   0   'False
         Width           =   570
      End
      Begin VB.Label Label23 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Code must be numbers only.Then press ENTER"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   240
         TabIndex        =   12
         Top             =   360
         Width           =   4305
      End
      Begin VB.Label lblSearchHere 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Search Here :"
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
         TabIndex        =   57
         Top             =   5520
         Width           =   1470
      End
      Begin VB.Label Label24 
         AutoSize        =   -1  'True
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
         Left            =   1680
         TabIndex        =   11
         Top             =   1200
         Width           =   180
      End
      Begin VB.Label Label8 
         Caption         =   "Date Release :"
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
         TabIndex        =   44
         Top             =   2520
         Width           =   1695
      End
      Begin VB.Label Label6 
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
         Height          =   375
         Left            =   240
         TabIndex        =   35
         Top             =   1680
         Width           =   1815
      End
      Begin VB.Label Label5 
         Caption         =   "Customer    :"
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
         Left            =   5640
         TabIndex        =   30
         Top             =   1080
         Width           =   1335
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Code            :"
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
         TabIndex        =   16
         Top             =   1110
         Width           =   1350
      End
      Begin VB.Label Label3 
         Caption         =   "Collector      :"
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
         Left            =   5640
         TabIndex        =   6
         Top             =   660
         Width           =   1455
      End
      Begin VB.Label lbldate 
         AutoSize        =   -1  'True
         Caption         =   "lbldate"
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
         Left            =   7200
         TabIndex        =   3
         Top             =   240
         Width           =   1545
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Date Today:"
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
         Left            =   5640
         TabIndex        =   2
         Top             =   240
         Width           =   1290
      End
   End
   Begin VB.Label lblClickAdd 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Click add button to ad new Loan"
      Height          =   195
      Left            =   11520
      TabIndex        =   102
      Top             =   1920
      Width           =   3255
   End
   Begin VB.Label lblDisplayLoansTypeAndCount 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Display Loans Type And Count"
      BeginProperty Font 
         Name            =   "Arial Black"
         Size            =   14.25
         Charset         =   0
         Weight          =   900
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   405
      Left            =   840
      TabIndex        =   101
      Top             =   0
      Width           =   17625
      WordWrap        =   -1  'True
   End
   Begin VB.Label lblBalance 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      Height          =   435
      Left            =   8520
      TabIndex        =   60
      Top             =   1920
      Width           =   930
   End
   Begin VB.Label lblUser 
      Caption         =   "Label18"
      Height          =   255
      Left            =   10320
      TabIndex        =   53
      Top             =   840
      Width           =   1575
   End
   Begin VB.Label lblUserlevel 
      AutoSize        =   -1  'True
      Caption         =   "Label18"
      Height          =   195
      Left            =   12120
      TabIndex        =   40
      Top             =   960
      Width           =   3930
   End
   Begin VB.Label lblTime 
      Height          =   495
      Left            =   11520
      TabIndex        =   15
      Top             =   1320
      Width           =   135
   End
   Begin VB.Label lblLoanID 
      AutoSize        =   -1  'True
      Height          =   315
      Left            =   10920
      TabIndex        =   45
      Top             =   120
      Visible         =   0   'False
      Width           =   1485
   End
   Begin VB.Label lblPrincipal 
      Caption         =   "Label23"
      Height          =   255
      Left            =   7320
      TabIndex        =   29
      Top             =   840
      Width           =   2655
   End
End
Attribute VB_Name = "frm_Loan"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'<CSCC>
'--------------------------------------------------------------------------------
'    Component  : frm_Loan
'    Project    : LendingClient
'
'    Description: Lending Business Management System with Payroll
'
'    Modified   : Brayan Lee A. Bautista
'--------------------------------------------------------------------------------
'</CSCC>
Option Explicit

Function CheckNumberOfLoansAndCountTypes()

        '<EhHeader>
        On Error GoTo CheckNumberOfLoansAndCountTypes_Err

        '</EhHeader>
        'Searching for existing Loan based on Code and Loan Type first then check if they exist react based on that value
        'Regular loan first
100     If rsLoan.State = 1 Then rsLoan.Close
102     rsLoan.Open "Select * from tblLoan where Code = " & Val(txtCode.Text) & _
                " and Status = '" & "Good" & _
                "' and TotalAmortization > 0 and loantype = 1 or 0 order by LoanID DESC"

        Dim NumberOfRegularLoanActive As Integer

104     lblDisplayLoansTypeAndCount = " "
106     NumberOfRegularLoanActive = rsLoan.RecordCount

        'check number of records if more than 1 then its invalid flag by displaying
108     Select Case NumberOfRegularLoanActive

            Case 0
                'no record found
110             lblDisplayLoansTypeAndCount = _
                        "NOTIFICATION : No ACTIVE Regular loan found."

112         Case 1
114             lblDisplayLoansTypeAndCount = _
                        " NOTIFICATION : One ACTIVE Regular Loan FOUND"
116             OptType(1).Enabled = True
118             OptType(0) = True

120         Case 2
122             lblDisplayLoansTypeAndCount = _
                        "ALERT PLEASE NOTIFY BRAYAN Two ACTIVE Regular Loan!!!"

124         Case Else
126             lblDisplayLoansTypeAndCount = _
                        "ALERT PLEASE NOTIFY BRAYAN More than Two ACTIVE Regular Loan!!!"
        End Select

        'Emergency loan 2nd
128     If rsLoan.State = 1 Then rsLoan.Close
130     rsLoan.Open "Select * from tblLoan where Code = " & Val(txtCode.Text) & _
                " and Status = '" & "Good" & _
                "' and TotalAmortization > 0 and loantype = 2 order by LoanID DESC"

        Dim NumberOfEMERGENCYLoanActive As Integer

132     NumberOfEMERGENCYLoanActive = rsLoan.RecordCount

134     Select Case NumberOfEMERGENCYLoanActive

            Case 0
                'no record found
136             lblDisplayLoansTypeAndCount = lblDisplayLoansTypeAndCount & " " & _
                        "No EMERGENCY LOAN."
138             txtCode.SetFocus

                'Exit Sub
140         Case 1
142             lblDisplayLoansTypeAndCount = lblDisplayLoansTypeAndCount & " " & _
                        "One EMERGENCY Loan"

144         Case 2
146             lblDisplayLoansTypeAndCount = lblDisplayLoansTypeAndCount & " " & _
                        "ALERT PLEASE NOTIFY BRAYAN Two ACTIVE EMERGENCY Loan!!!"

148         Case Else
150             lblDisplayLoansTypeAndCount = lblDisplayLoansTypeAndCount & " " & _
                        "ALERT PLEASE NOTIFY BRAYAN More than Two ACTIVE EMERGENCY Loan!!!"
        End Select

152     If NumberOfEMERGENCYLoanActive = 1 And NumberOfRegularLoanActive = 1 Then
154         lblDisplayLoansTypeAndCount = _
                    "NOTIFICATION !!! This client has 2 ACTIVE loans. One regular loan and one emergency."
156         OptType(1).Enabled = False
158         OptType(0) = True
160     ElseIf NumberOfEMERGENCYLoanActive = 1 Then
162         lblDisplayLoansTypeAndCount = _
                    "NOTIFICATION !!! This client has 1 ACTIVE emergency loan."
164         OptType(1).Enabled = False
166         OptType(0) = True
168     ElseIf NumberOfRegularLoanActive = 1 Then
170         lblDisplayLoansTypeAndCount = _
                    "NOTIFICATION : This client has 1 ACTIVE Regular loan."
172     ElseIf NumberOfEMERGENCYLoanActive = 0 And NumberOfRegularLoanActive = 0 Then
            'no record found
174         lblDisplayLoansTypeAndCount = _
                    "NOTIFICATION : NO ACTIVE REGULAR or EMERGENCY LOAN."
176         txtCode.SetFocus

            Exit Function

        End If

        '<EhFooter>
        Exit Function

CheckNumberOfLoansAndCountTypes_Err:
        ErrReport Err.Description, _
                "LendingClientV2.frm_Loan.CheckNumberOfLoansAndCountTypes", Erl

        Resume Next

        '</EhFooter>

End Function

Public Function Comp_Interest_Principal_AmortizationLoan()

        '<EhHeader>
        On Error GoTo Comp_Interest_Principal_AmortizationLoan_Err

        '</EhHeader>
        Dim Interest As Double

        Dim Balance  As Double

100     Interest = Val(txtPrincipal.Text) * (Val(txtInterestRate) / 100)
102     Balance = Val(txtPrincipal.Text) + Val(Interest)
104     txtTotal.Text = Val(Balance)
106     txtTotalAmortization = Val(Balance)
108     txtP = txtPrincipal

        '<EhFooter>
        Exit Function

Comp_Interest_Principal_AmortizationLoan_Err:
        ErrReport Err.Description, _
                "LendingClientV2.frm_Loan.Comp_Interest_Principal_AmortizationLoan", Erl

        Resume Next

        '</EhFooter>

End Function

Public Function roundUp(dblValue As Double) As Double

        '<EhHeader>
        On Error GoTo roundUp_Err

        '</EhHeader>
        On Error GoTo PROC_ERR

        Dim myDec As Long

100     myDec = InStr(1, CStr(dblValue), ".", vbTextCompare)

102     If myDec > 0 Then
104         roundUp = CDbl(Left(CStr(dblValue), myDec)) + 1
        Else
106         roundUp = dblValue
        End If

PROC_EXIT:

        Exit Function

PROC_ERR:
108     MsgBox Err.Description, vbInformation, "Round Up"

        '<EhFooter>
        Exit Function

roundUp_Err:
        ErrReport Err.Description, "LendingClientV2.frm_Loan.roundUp", Erl

        Resume Next

        '</EhFooter>

End Function

'<CSCM>
'--------------------------------------------------------------------------------
' Project    :       LendingClient
' Procedure  :       sort
' Description:       [type_description_here]
' Created by :       Project Administrator
' Machine    :       LIGHT
' Date-Time  :       9/14/2017-8:42:01 AM
'
' Parameters :
'--------------------------------------------------------------------------------
'</CSCM>
Sub sort()

        '<EhHeader>
        On Error GoTo sort_Err

        '</EhHeader>
100     If rsLoan.State = 1 Then rsLoan.Close
        'Sort records descending
102     rsLoan.Open "Select * from tblLoan  Order By LoanID desc"
104     Set DataGrid1.DataSource = rsLoan
106     DataGrid1.Width = Me.Width
108     DataGrid1.Columns(5).Caption = "Encoded Date"
110     DataGrid1.Columns(0).Width = 700
112     DataGrid1.Columns(1).Width = 800
114     DataGrid1.Columns(2).Width = 700
116     DataGrid1.Columns(3).Width = 1000
118     DataGrid1.Columns(4).Width = 1300
120     DataGrid1.Columns(5).Width = 950
122     DataGrid1.Columns(6).Width = 750
124     DataGrid1.Columns(7).Width = 1000
126     DataGrid1.Columns(8).Width = 1300
128     DataGrid1.Columns(9).Width = 900
130     DataGrid1.Columns(10).Width = 700
132     DataGrid1.Columns(11).Width = 1100
134     DataGrid1.Columns(22).Width = 880

        '<EhFooter>
        Exit Sub

sort_Err:
        ErrReport Err.Description, "LendingClientV2.frm_Loan.sort", Erl

        Resume Next

        '</EhFooter>

End Sub

'<CSCM>
'--------------------------------------------------------------------------------
' Project    :       LendingClient
' Procedure  :       SumCharges
' Description:       for computation in loan form all txt box totals
' Created by :       Project Administrator
' Machine    :       LIGHT
' Date-Time  :       9/14/2017-8:42:01 AM
'
' Parameters :
'--------------------------------------------------------------------------------
'</CSCM>
Sub SumCharges()

        '<EhHeader>
        On Error GoTo SumCharges_Err

        '</EhHeader>
100     If btnAdd.Caption = "&Add" Then

            Exit Sub

        End If

102     If txtCode.Text = "" Then
104         MsgBox "Please Enter Customer Code"
106         txtCode.SetFocus

            Exit Sub

        End If

108     If txtCode.Text = "" Then
110         MsgBox "Enter  Customer Code"
112         txtCode.SetFocus

            Exit Sub

        End If

114     If Val(txtPrincipal.Text) = 0 Then
116         MsgBox _
                    "Dili Pwede blanko or Zero! Please enter Principal Amount more than Zero"
118         txtPrincipal.SetFocus

            Exit Sub

        End If

        'This procedure Automatically computes how much the total Charges
        Dim sum        As Double

        Dim Servicefee As Double

        'Computing the processing fee , depending how much the Principal or Loan
        ' pa ni processing fee
        'divideByFiveHundred = Val(txtPrincipal.Text) / 500
        'MAke it editable no computation for renewal fee
        'divideByFiveHundred = Val(txtPrincipal.Text) * 0.01 + 20
120     Servicefee = Val(txtServicefee)
        'txtLifeInsurance is the old balance in loan
122     txtLifeInsurance.Text = Format(CDbl(lblLifeInsurance.Caption) - (Val( _
                txtCharge.Text) + Val(txtNotPosted.Text)) + Val(txtOverToCus.Text), _
                "###,###,###,##")
124     txtServicefee.Text = Servicefee

126     If Val(txtTotalAmortization.Text) = 0 Then
128         txtTotalAmortization.Text = "0"
        End If

        'total amortization less collection or advance collection
130     Comp_Interest_Principal_AmortizationLoan
132     txtTotalAmortization = Format$(CDbl(txtTotalAmortization.Text) - Val( _
                txtCollection.Text), "###,###,###,##")

        'Computing the Sum of all charges
134     If OptType(1).Value = True Then
136         sum = 0 'EMERGENCY LOAN
            'Changes 5/19/2018 added
            'TODO: CHANGES
138         lblPerDay = roundUp(txtPrincipal * 0.01)
        Else

140         If txtLifeInsurance.Text = "" Then txtLifeInsurance.Text = 0
            
            'sum of charges
142         sum = Val(txtFireInsurance.Text) + Val(txtCollection.Text) + Val( _
                    txtServicefee.Text) + CDbl(txtLifeInsurance.Text) + Val( _
                    txtDelivery.Text) + Val(txtPenalty.Text) + Val(txtPassbook.Text)
        End If

144     txtTotalCharges.Text = sum

        Dim totalsum As Double

146     totalsum = Val(txtP.Text) - Val(txtTotalCharges.Text)
148     txtLoanTotal.Text = Val(totalsum)

        Dim LessSunday As Integer
' change from 30 to 35 days
150     LessSunday = Val(txtTerms) - ((Val(txtTerms) / 35) * 4)

152     If LessSunday = 0 Then

            Exit Sub

        End If

154     If OptType(1) = True Then
156         lblPerDay = roundUp(Val(CDbl(txtTotalAmortization)) - Val(txtPrincipal))
        Else

158         If Val(txtTotalAmortization) = 0 Then txtTotalAmortization = 0
160         lblPerDay = roundUp(Val(txtTotalAmortization / LessSunday))
        End If

        '<EhFooter>
        Exit Sub

SumCharges_Err:
        ErrReport Err.Description, "LendingClientV2.frm_Loan.SumCharges", Erl

        Resume Next

        '</EhFooter>

End Sub

'<CSCM>
'--------------------------------------------------------------------------------
' Project    :       LendingClient
' Procedure  :       btnAdd_Click
' Description:       [type_description_here]
' Created by :       Project Administrator
' Machine    :       LIGHT
' Date-Time  :       9/14/2017-8:42:01 AM
'
' Parameters :
'--------------------------------------------------------------------------------
'</CSCM>
Private Sub btnAdd_Click()

        '<EhHeader>
        On Error GoTo btnAdd_Click_Err

        '</EhHeader>

100     txtSearch.Enabled = False

        'add new loan not saving
102     If btnAdd.Caption = "&Add" Then
104         OptType_Click (0)
106         btnAdd.Caption = "&Save"
108         txtInterestRate = 9 '6
110         txtTerms = 35 '30
112         txtCode.Enabled = True
114         txtPrincipal.Enabled = True
116         dtDateRelease.Enabled = True
118         txtFireInsurance.Enabled = True
120         txtFireInsurance.Text = "0"
122         txtCollection.Enabled = True
124         txtPenalty.Enabled = True
126         txtDelivery.Enabled = False
128         DTPicker1.Enabled = True
130         txtCode.SetFocus
132         btnClose.Caption = "&Cancel"
134         txtCharge.Text = "0"
136         txtNotPosted.Text = "0"
138         txtOverToCus.Text = "0"
140         txtTotalAmortization.Text = "0"
142         txtP.Text = "0"
144         txtTotalCharges.Text = "0"
146         txtLoanTotal.Text = "0"
148         txtTotal.Text = "0"
150         lblPerDay.Caption = "0"
152         txtTerms.Text = "0"
            'txtInterestRate.Text = "0"
154         OptType_Click (0)
        Else ' saving loan

156         If txtCode.Text = "" Then
158             MsgBox "Enter  Customer Code"
160             txtCode.SetFocus

                Exit Sub

            End If

162         If txtPrincipal.Text = "" Then
164             MsgBox "Dili Pwede blanko! Please enter Principal Amount"
166             txtPrincipal.SetFocus

                Exit Sub

            End If

            'add also this code to code textbox to check immedietly if the customer record is reversed.
            'Recheck Computation
            'Mao ne ang mo check if ang customer gereverse na ba siya..
            'Kung gereverse na gane dle na siya makaloan ug balik
            'Pero ug wala pa ge reverse makaloan pa siya
168         If rsCustomer.State = 1 Then rsCustomer.Close
170         rsCustomer.Open "Select * from tblCustomer where Code = " & Val( _
                    txtCode.Text) & " and status = 'Reversed'"

172         If rsCustomer.RecordCount > 0 Then
174             MsgBox "Customer is already reversed. He/she cannot loan again."
            Else
                'if not reversed compute fields
176             Call SumCharges

178             If rsLoan.State = 1 Then rsLoan.Close
                'check if there is a loan same date, code and status
180             rsLoan.Open "Select * from tblLoan where DateRelease =  #" & _
                        dtDateRelease.Value & "# and Code = " & Val(lblCuCode.Caption) _
                        & " and Status = '" & "Good" & "'"

182             If rsLoan.RecordCount <> 0 Then
184                 MsgBox "This Customer already has a loan on " & rsLoan!DateRelease
186                 rsLoan.Close
188                 txtCode.SetFocus
190                 Call Timer1_Timer
                Else

                    'If Customer Code not provided
192                 If txtCode.Text = "" Then
194                     MsgBox "Code field is blank", vbInformation, _
                                "Webplus Lending Corporation"
196                     txtCode.SetFocus
                        'If any fields is empty
198                 ElseIf txtCollector.Text = "" Then
200                     MsgBox ( _
                                "There is still no collector assigned in that area during the date")
202                 ElseIf txtCustomer.Text = "" Then
204                     MsgBox "No Record Found", vbInformation, _
                                "Webplus Lending Corporation"
206                     txtCode.Text = ""
208                     txtCode.SetFocus
                        'check if nanubra ra ang total sa collector charges og not posted compara sa past balance
210                 ElseIf Val(txtLifeInsurance) < 0 Then
212                     MsgBox _
                                "Please check, inputed values. Specially the collector not posted and charges."
                        'If Loaned Amount is greater than the Total Deductions, it won't proceed the transaction
214                 ElseIf Val(txtTotalCharges.Text) > Val(txtPrincipal.Text) Then
216                     MsgBox "Principal amount is less than the total charges.", _
                                vbInformation, "Webplus Lending Corporation"
218                     txtPrincipal.SetFocus
                    Else 'Final Save

                        'Check if required fields are not blank
220                     Select Case Val(txtPrincipal)

                            Case 0
222                             MsgBox ("Please Fill-up required fields")
224                             txtPrincipal.SetFocus

                                Exit Sub

                        End Select

                        'Notify user if there are other changes before saving
226                     If MsgBox( _
                                "Are you sure you want to create a loan for this customer?", _
                                vbQuestion + vbYesNo, "Webplus Lending Corporation") = _
                                vbYes Then

                            'If yes
228                         If rsLoan.State = 1 Then rsLoan.Close
230                         rsLoan.Open "Select * from tblLoan where DateRelease =  #" _
                                    & dtDateRelease.Value & "# and Code = " & _
                                    lblCuCode.Caption & " and Status = '" & "Good" & "'"

                            ' check is release date is same as date today or if there is a loan released for today
232                         If rsLoan.RecordCount <> 0 Then
234                             MsgBox "This Customer is already loaned on " & _
                                        rsLoan!DateRelease
236                             rsLoan.Close
238                             txtCode.SetFocus
240                             Call Timer1_Timer
                            Else

242                             If rsLoan1.State = 1 Then rsLoan1.Close
244                             rsLoan1.Open " Select * from tblLoan where Code = " & _
                                        lblCuCode.Caption & _
                                        " and Status = 'Good' Order By LoanID Desc"

                                'and loanType = 1
246                             If rsLoan1.RecordCount <> 0 Then

                                    'Update as Fully Paid if the balance is not 0 only if its regular loan. If emergency loan then add a new loan
                                    'check if emergency loan type then dont update the regular loan data of any field
248                                 Select Case OptType(0)

                                            '''CCCCCCCCCCCCC this was applicable before when regular loan only. Now its affecting the emergency loan
                                        Case True ' Regular Loan this

250                                         If rsLoan1.State = 1 Then rsLoan1.Close
252                                         rsLoan1.Open _
                                                    " Select * from tblLoan where Code = " _
                                                    & lblCuCode.Caption & _
                                                    " and Status = 'Good' and loantype = 1 Order By LoanID Desc"

254                                         If rsLoan1.RecordCount = 0 Then
                                            Else

256                                             If rsLoan1!Loantype = 1 Then
258                                                 If rsLoan.State = 1 Then rsLoan.Close
                                                    'just to move the record to the right loan Id based on customer code
260                                                 rsLoan.Open _
                                                            "Select * from tblLoan where Code = " _
                                                            & lblCuCode.Caption & _
                                                            " and loanid = " & _
                                                            rsLoan1!LoanID & _
                                                            " and Status = '" & "Good" _
                                                            & "' and loantype = 1 "

262                                                 If rsLoan.RecordCount > 0 Then
264                                                     rsLoan1!Status = "Full Paid"
266                                                     rsLoan1.Update
268                                                     rsLoan1.Close
                                                    End If
                                                End If
                                            End If

270                                     Case False ' Emergency

272                                         Select Case rsLoan1.RecordCount

                                                Case 1

                                                    ' if active loan is emergency type then dont allow adding new emergency loan
274                                                 If rsLoan1!Loantype = 2 Then
276                                                     MsgBox ( _
                                                                "There is a existing emergency loan. Cant save if more than one.")

                                                        Exit Sub

                                                    Else 'loan is regular then add emergency loan
                                                    End If

278                                             Case 2
280                                                 MsgBox ( _
                                                            "There is a existing emergency loan. Cant save if more than one.")

                                                    Exit Sub

                                            End Select
                                    End Select

                                    Dim cCode As String

282                                 cCode = ""

                                    'This should include the collector's first name, last name, code
284                                 With rsLoan
286                                     .AddNew
288                                     !Collector = txtCollector.Text
290                                     !code = lblCuCode.Caption
292                                     cCode = lblCuCode.Caption
294                                     !Customer = txtCustomer.Text
296                                     !firstname = txtFirstname.Text
298                                     !Principal = txtPrincipal.Text
300                                     !total = txtTotal.Text
302                                     !LoanDate = lbldate.Caption ' DATE ENCODED
304                                     !DateRelease = dtDateRelease.Value
306                                     !Status = "Good"
308                                     !FireInsurance = Val(txtFireInsurance.Text)
310                                     !CollectorCharge = Val(txtCharge.Text)
312                                     !delivery = Val(txtDelivery.Text)
314                                     !collection = Val(txtCollection.Text)
316                                     !Servicefee = Val(txtServicefee.Text)

318                                     Select Case OptType(0)

                                            Case True ' Regular Loan
320                                             !Balance = CDbl(txtLifeInsurance.Text) ' balance previous loan
322                                             !Maturity = txtMature.Text

324                                         Case False ' Emergency
                                        End Select

326                                     !Penalty = Val(txtPenalty.Text)
328                                     !Passbook = Val(txtPassbook.Text)
330                                     !TotalAmortization = CDbl( _
                                                txtTotalAmortization.Text)
332                                     !TotalCharges = Val(txtTotalCharges.Text)
334                                     !LoanTotal = Val(txtLoanTotal.Text) ' total released
336                                     !CollectorCode = lblCollectorCode.Caption
338                                     !CollectorFname = lblCollectorFname.Caption
340                                     !User = lblUser.Caption
342                                     !LoanStatus = "Good"
344                                     !TotalPayment = Val(txtCollection.Text)
346                                     !NotPosted = Val(txtNotPosted.Text)
348                                     !OverToCus = Val(txtOverToCus.Text)

                                        Dim LoanTypeVar As Integer

350                                     Select Case OptType(0)

                                            Case True ' Regular Loan
352                                             LoanTypeVar = 1 '"Regular"

354                                         Case False ' Emergency
356                                             LoanTypeVar = 2 '"Emergency"
                                        End Select

358                                     !Loantype = LoanTypeVar
360                                     !LoanPeriod = Val(txtTerms)
362                                     !InterestRate = Val(txtInterestRate)
364                                     !PaymentPerDay = Val(lblPerDay.Caption)
366                                     .Update
                                    End With

                                    'update this to customer balanace
                                Else

368                                 With rsLoan
370                                     .AddNew
                                        'This should include the collector's first name, last name, code
372                                     !Collector = txtCollector.Text
374                                     !code = lblCuCode.Caption
376                                     cCode = lblCuCode.Caption
378                                     !Customer = txtCustomer.Text
380                                     !firstname = txtFirstname.Text
382                                     !Principal = txtPrincipal.Text
384                                     !total = txtTotal.Text
386                                     !LoanDate = lbldate.Caption
388                                     !DateRelease = dtDateRelease.Value
390                                     !Maturity = txtMature.Text
392                                     !CollectorCharge = Val(txtCharge.Text)
394                                     !Status = "Good"
396                                     !FireInsurance = Val(txtFireInsurance.Text)
                                        '!delivery = Val(txtDelivery.Text)
398                                     !collection = Val(txtCollection.Text)
400                                     !Servicefee = Val(txtServicefee.Text)
402                                     !Balance = CDbl(txtLifeInsurance.Text) 'old balance
404                                     !Penalty = Val(txtPenalty.Text)
406                                     !Passbook = Val(txtPassbook.Text)
408                                     !TotalAmortization = CDbl( _
                                                txtTotalAmortization.Text)
410                                     !CollectorCode = lblCollectorCode.Caption
412                                     !CollectorFname = lblCollectorFname.Caption
414                                     !TotalCharges = Val(txtTotalCharges.Text)
416                                     !LoanTotal = Val(txtLoanTotal.Text)
418                                     !User = lblUser.Caption
420                                     !LoanStatus = "Good"
422                                     !TotalPayment = Val(txtCollection.Text)
424                                     !NotPosted = Val(txtNotPosted.Text)
426                                     !OverToCus = Val(txtOverToCus.Text)

428                                     Select Case OptType(0)

                                            Case True ' Regular Loan
430                                             LoanTypeVar = 1 '"Regular"

432                                         Case False ' Emergency
434                                             LoanTypeVar = 2 '"Emergency"
                                        End Select

436                                     !Loantype = LoanTypeVar
438                                     !LoanPeriod = Val(txtTerms)
440                                     !InterestRate = Val(txtInterestRate)
442                                     !PaymentPerDay = Val(lblPerDay.Caption)
444                                     .Update
                                    End With

                                End If

                                'Updates the New Balance of the Customer
446                             If rsCustomer.State = 1 Then rsCustomer.Close
448                             rsCustomer.Open _
                                        "Select * from tblCustomer where Code = " & _
                                        cCode & ""

450                             Select Case OptType(0)

                                    Case True ' Regular Loan
452                                     rsCustomer!Balance = (rsLoan!TotalAmortization)

454                                 Case False ' Emergency
456                                     rsCustomer!EMERGENCYBalance = ( _
                                                rsLoan!TotalAmortization) 'disk or network error. wow.
                                End Select

458                             rsCustomer.Update

'460                             If rsTrail.State = 1 Then rsTrail.Close
'462                             rsTrail.Open "Select * from tblTrail "
                                'Records when adding a Loan
                                '464                             With rsTrail
                                '466                                 .AddNew
                                '468                                 !UserName = lblUser.Caption
                                '470                                 !userlevel = lblUserlevel.Caption
                                '472                                 !Activity = "Add New Loan - " & rsLoan!LoanID & " - " & "Code = " & rsLoan!code
                                '474                                 !Time = lblTime.Caption
                                '476                                 !Date = lbldate.Caption
                                '478                                 .Update
                                '                                End With
480                             lblDisplayLoansTypeAndCount = _
                                        "New Loan successfully created!"

482                             Form_Load
484                             lblBalance.Caption = "0"
                                'initialize fields to zero so it will not affect new transactions
486                             btnClose_Click
488                             frm_Loan.lblUser.Caption = MDIform1.lblusername.Caption
490                             frm_Loan.lblUserlevel.Caption = _
                                        MDIform1.lblUserlevel.Caption
492                             DataGrid1.Refresh
494                             Me.Show
496                             btnClose.Caption = "&Close"
498                             txtSearch.Enabled = True
                            End If

                            'Print lblCuCode.Caption
500                         Print cCode

                            'update latest loan total ammortization to costumer balance
502                         If rsLoan1.State = 1 Then rsLoan1.Close
504                         rsLoan1.Open " Select * from tblLoan where Code = " & cCode _
                                    & " and Status = 'Good' Order By LoanID Desc"

506                         If rsLoan1.RecordCount <> 0 Then
508                             rsLoan1.MoveFirst 'move to loan with highest id

510                             If rsCustomer2.State = 1 Then rsCustomer2.Close
512                             rsCustomer2.Open _
                                        "Select * from tblCustomer where Code = " & _
                                        cCode & ""
                                'rsCustomer2!Balance = rsLoan1!TotalAmortization
514                             rsCustomer2.Update
516                             rsCustomer2.Close
518                             rsLoan1.Close
                            End If

520                         cCode = 0
                            'nag yes jud siya sa payment diri.
                        End If
                    End If
                End If
            End If
        End If

522     Call txtTerms_Change

        '<EhFooter>
        Exit Sub

btnAdd_Click_Err:
        ErrReport Err.Description, "LendingClientV2.frm_Loan.btnAdd_Click", Erl

        Resume Next

        '</EhFooter>

End Sub

'<CSCM>
'--------------------------------------------------------------------------------
' Project    :       LendingClient
' Procedure  :       btnClose_Click
' Description:       [type_description_here]
' Created by :       Project Administrator
' Machine    :       LIGHT
' Date-Time  :       9/14/2017-8:42:01 AM
'
' Parameters :
'--------------------------------------------------------------------------------
'</CSCM>
Private Sub btnClose_Click()

        '<EhHeader>
        On Error GoTo btnClose_Click_Err

        '</EhHeader>
100     If btnClose.Caption = "&Close" Then
102         Unload Me
104         MDIform1.Picture1.Visible = True
        Else
106         Unload Me
108         Load Me
110         txtSearch.Enabled = True
112         btnClose.Caption = "&Close"
114         btnAdd.Caption = "&Add"
116         txtCode.Text = ""
118         txtCollector.Text = ""
120         txtServicefee.Text = "0"
122         txtLifeInsurance.Text = "0"
124         txtMature.Text = "0"
126         txtFirstname.Text = ""
128         txtFCollector.Text = ""
130         txtPrincipal.Text = "0"
132         txtTotal.Text = ""
134         txtCustomer.Text = ""
136         txtFireInsurance.Text = ""
138         txtCollection.Text = "0"
140         txtServicefee.Text = "0"
142         txtDelivery.Text = "0"
144         txtPenalty.Text = "0"
146         txtPassbook.Text = "0"
148         txtCharge.Text = "0"
150         dtDateRelease.Enabled = False
152         txtCode.Enabled = False
154         txtPrincipal.Enabled = False
156         Call sort
158         Call Timer1_Timer
        End If

        '<EhFooter>
        Exit Sub

btnClose_Click_Err:
        ErrReport Err.Description, "LendingClientV2.frm_Loan.btnClose_Click", Erl

        Resume Next

        '</EhFooter>

End Sub

Private Sub cmdSOAStatement_Click()

        '<EhHeader>
        On Error GoTo cmdSOAStatement_Click_Err

        '</EhHeader>
100     With rsLoan
102         Unload rep_cpr

104         If rsLoan.EOF Then
106             lblDisplayLoansTypeAndCount = _
                        "Please search customer first................. "
            Else
108             Call rep_cpr.pASScODE4SOA(!code)
            End If

110         rep_cpr.Show
        End With

        '<EhFooter>
        Exit Sub

cmdSOAStatement_Click_Err:
        ErrReport Err.Description, "LendingClientV2.frm_Loan.cmdSOAStatement_Click", Erl

        Resume Next

        '</EhFooter>

End Sub

'<CSCM>
'--------------------------------------------------------------------------------
' Project    :       LendingClient
' Procedure  :       DataGrid1_KeyPress
' Description:       [type_description_here]
' Created by :       Project Administrator
' Machine    :       LIGHT
' Date-Time  :       9/14/2017-8:42:01 AM
'
' Parameters :       KeyAscii (Integer)
'--------------------------------------------------------------------------------
'</CSCM>
Private Sub DataGrid1_KeyPress(KeyAscii As Integer)

        '<EhHeader>
        On Error GoTo DataGrid1_KeyPress_Err

        '</EhHeader>

100     KeyAscii = 0

        '<EhFooter>
        Exit Sub

DataGrid1_KeyPress_Err:
        ErrReport Err.Description, "LendingClientV2.frm_Loan.DataGrid1_KeyPress", Erl

        Resume Next

        '</EhFooter>

End Sub

'<CSCM>
'--------------------------------------------------------------------------------
' Project    :       LendingClient
' Procedure  :       dtDaterelease_Change
' Description:       [type_description_here]
' Created by :       Project Administrator
' Machine    :       LIGHT
' Date-Time  :       9/14/2017-8:42:01 AM
'
' Parameters :
'--------------------------------------------------------------------------------
'</CSCM>
Private Sub dtDaterelease_Change()

        '<EhHeader>
        On Error GoTo dtDaterelease_Change_Err

        '</EhHeader>
100     If btnAdd.Caption = "&Add" Then

            Exit Sub

        End If

102     txtTerms_Change

104     If rsLoan.State = 1 Then rsLoan.Close
106     rsLoan.Open "Select * from tblLoan where DateRelease =  #" & _
                dtDateRelease.Value & "# and Code = " & Val(lblCuCode.Caption) & _
                " and Status = '" & "Good" & "'"

        ' dada = rsLoan!DateRelease
108     If rsLoan.RecordCount <> 0 Then
110         If Val(txtCode) = 0 Then

                Exit Sub

            End If

112         MsgBox "This Customer is already loaned on " & rsLoan!DateRelease
114         txtCode.SetFocus
116         Call Timer1_Timer
        Else
        End If

        'txtMature.Text = DateAdd("m", 2, dtDaterelease.Value)
118     If rsCollData.State = 1 Then rsCollData.Close
120     rsCollData.Open "Select * from tblColl_Data where Code = " & Val( _
                lblCollectorCode.Caption) & " and  DateEmployed <= #" & _
                dtDateRelease.Value & "# order by DateEmployed DESC"

122     If rsCollData.RecordCount <> 0 Then
124         rsCollData.MoveFirst
126         lblCollectorFname.Caption = rsCollData!firstname
128         txtFCollector.Text = rsCollData!firstname
130         txtCollector.Text = rsCollData!lastname
        Else
132         lblCollectorFname.Caption = ""
134         txtFCollector.Text = ""
136         txtCollector.Text = ""
        End If

        '<EhFooter>
        Exit Sub

dtDaterelease_Change_Err:
        ErrReport Err.Description, "LendingClientV2.frm_Loan.dtDaterelease_Change", Erl

        Resume Next

        '</EhFooter>

End Sub

'<CSCM>
'--------------------------------------------------------------------------------
' Project    :       LendingClient
' Procedure  :       dtDaterelease_Click
' Description:       [type_description_here]
' Created by :       Project Administrator
' Machine    :       LIGHT
' Date-Time  :       9/14/2017-8:42:01 AM
'
' Parameters :
'--------------------------------------------------------------------------------
'</CSCM>
Private Sub dtDaterelease_Click()

        '<EhHeader>
        On Error GoTo dtDaterelease_Click_Err

        '</EhHeader>

100     txtMature.Text = DateAdd("m", 2, dtDateRelease.Value)

        '<EhFooter>
        Exit Sub

dtDaterelease_Click_Err:
        ErrReport Err.Description, "LendingClientV2.frm_Loan.dtDaterelease_Click", Erl

        Resume Next

        '</EhFooter>

End Sub

Private Sub dtDateRelease_KeyDown(KeyCode As Integer, Shift As Integer)

        '<EhHeader>
        On Error GoTo dtDateRelease_KeyDown_Err

        '</EhHeader>

100     dtDaterelease_KeyPress (13)

        '<EhFooter>
        Exit Sub

dtDateRelease_KeyDown_Err:
        ErrReport Err.Description, "LendingClientV2.frm_Loan.dtDateRelease_KeyDown", Erl

        Resume Next

        '</EhFooter>

End Sub

'<CSCM>
'--------------------------------------------------------------------------------
' Project    :       LendingClient
' Procedure  :       dtDaterelease_KeyPress
' Description:       [type_description_here]
' Created by :       Project Administrator
' Machine    :       LIGHT
' Date-Time  :       9/14/2017-8:42:01 AM
'
' Parameters :       KeyAscii (Integer)
'--------------------------------------------------------------------------------
'</CSCM>
Private Sub dtDaterelease_KeyPress(KeyAscii As Integer)

        '<EhHeader>
        On Error GoTo dtDaterelease_KeyPress_Err

        '</EhHeader>
100     If KeyAscii = 13 Then
102         btnAdd.SetFocus
        End If

        '<EhFooter>
        Exit Sub

dtDaterelease_KeyPress_Err:
        ErrReport Err.Description, "LendingClientV2.frm_Loan.dtDaterelease_KeyPress", Erl

        Resume Next

        '</EhFooter>

End Sub

'<CSCM>
'--------------------------------------------------------------------------------
' Project    :       LendingClient
' Procedure  :       Form_Load
' Description:       [type_description_here]
' Created by :       Project Administrator
' Machine    :       LIGHT
' Date-Time  :       9/14/2017-8:42:01 AM
'
' Parameters :
'--------------------------------------------------------------------------------
'</CSCM>
Private Sub Form_Load()

        '<EhHeader>
        On Error GoTo Form_Load_Err

        '</EhHeader>

        '
100     lblDisplayLoansTypeAndCount = "NOTIFICATION"
102     txtLifeInsurance.Text = "0"
104     lblLifeInsurance = 0
106     Call txtTerms_Change
108     Call connect
110     Call Customer
112     Call payment
114     Call Loan
116     Call Trail
118     Call Collector
120     Call Loan1
122     Call Customer2
124     Call CollCode
126     Call CollData
128     Me.Show
130     lblLifeInsurance.Visible = True
132     Me.SetFocus
        'Me.WindowState = vbNormal
134     lblFormattedPrincipal.Caption = "0"

136     If rsLoan.State = 1 Then rsLoan.Close
        'Sort records to descending
138     rsLoan.Open _
                "Select LoanID,Code,Principal,DateRelease,LoanType,InterestRate,LoanPeriod,Customer,FirstName,Maturity,TotalAmortization,TotalCharges,Status,LoanStatus  from tblLoan Order By LoanID desc"
        'DataGrid1.Columns.Add (33)
140     Set DataGrid1.DataSource = rsLoan
        'DataGrid1.Columns(1).Caption = "TYPE"
        'DataGrid1.Columns(5).Caption = "Encoded Date"
142     DataGrid1.Width = Frame1.Width - 150
144     DataGrid1.Columns(1).Width = 800
146     DataGrid1.Columns(2).Width = 800
148     DataGrid1.Columns(3).Width = 1000
150     DataGrid1.Columns(5).Width = 1000
152     DataGrid1.Columns(6).Width = 1150
154     DataGrid1.Columns(7).Width = 1200
156     DataGrid1.Columns(9).Width = 1100
158     DataGrid1.Columns(10).Width = 1100
160     DataGrid1.Columns(11).Width = 1100
        '158     With Me
        '160         .Top = (MDIForm1.Height - .Height)
        '162         .Left = (MDIForm1.Width - .Width)
        '        End With
162     Me.WindowState = vbMaximized
        ' txtDelivery.Text = rsDelivery!delivery
        'txtDelivery.Text = 0
164     txtP.Text = Val(txtPrincipal.Text)
166     lblPerDay.Caption = "0"
168     btnAdd.SetFocus

        '<EhFooter>
        Exit Sub

Form_Load_Err:
        ErrReport Err.Description, "LendingClientV2.frm_Loan.Form_Load", Erl

        Resume Next

        '</EhFooter>

End Sub

Private Sub lblPerDay_Change()
MsgBox ("Stop")
End Sub

Private Sub OptMonth_Click(Index As Integer)

        '<EhHeader>
        On Error GoTo OptMonth_Click_Err

        '</EhHeader>
100     Select Case Index

            Case 0
102             txtTerms = 35 '30

104         Case 1
106             txtTerms = 52 '45

108         Case 2
110             txtTerms = 70 '60

112         Case 3
114             txtTerms = 87 '75

116         Case 4
118             txtTerms = 105 '90
        End Select

        '<EhFooter>
        Exit Sub

OptMonth_Click_Err:
        ErrReport Err.Description, "LendingClientV2.frm_Loan.OptMonth_Click", Erl

        Resume Next

        '</EhFooter>

End Sub

Private Sub OptType_Click(Index As Integer)

        '<EhHeader>
        On Error GoTo OptType_Click_Err

        '</EhHeader>
        'If txtCode = "" Then Exit Sub
100     Select Case Index

            Case 0 'Regular Loan
102             Period.Visible = 1
104             txtInterestRate = Val(9) 'Val(6)
106             txtTerms.Visible = 1
108             txtMature.Visible = 1
110             Frame2.Visible = True
112             Period.Visible = True
114             txtTerms = 35 '30
116             OptMonth(0) = True

118         Case 1 ' Emergency
120             Period.Visible = False
122             txtInterestRate = Val(1)
124             txtTerms.Visible = True
126             txtMature.Visible = False
128             txtFireInsurance = ""
                'Initialize fields for emergency loan type
130             Frame2.Visible = False
132             Period.Visible = False
134             txtTerms = 1
136             lblPerDay = txtPrincipal * 0.01

138             If OptType(1).Value = True Then txtTotalCharges.Text = 0
140             txtLoanTotal.Text = Val(txtPrincipal)
        End Select

        '<EhFooter>
        Exit Sub

OptType_Click_Err:
        ErrReport Err.Description, "LendingClientV2.frm_Loan.OptType_Click", Erl

        Resume Next

        '</EhFooter>

End Sub

'<CSCM>
'--------------------------------------------------------------------------------
' Project    :       LendingClient
' Procedure  :       Timer1_Timer
' Description:       [type_description_here]
' Created by :       Project Administrator
' Machine    :       LIGHT
' Date-Time  :       9/14/2017-8:42:01 AM
'
' Parameters :
'--------------------------------------------------------------------------------
'</CSCM>
Private Sub Timer1_Timer()

    '<EhHeader>
    On Error Resume Next

    '</EhHeader>

    lbldate.Caption = Now
    lblTime.Caption = Time
    dtDateRelease.Value = Date
    Timer1.Enabled = False
End Sub

'<CSCM>
'--------------------------------------------------------------------------------
' Project    :       LendingClient
' Procedure  :       txtCharge_KeyPress
' Description:       [type_description_here]
' Created by :       Project Administrator
' Machine    :       LIGHT
' Date-Time  :       9/14/2017-8:42:01 AM
'
' Parameters :       KeyAscii (Integer)
'--------------------------------------------------------------------------------
'</CSCM>
Private Sub txtCharge_KeyPress(KeyAscii As Integer)

        '<EhHeader>
        On Error GoTo txtCharge_KeyPress_Err

        '</EhHeader>
        Dim strvalid As String

100     strvalid = "0987654321"

102     If InStr(1, strvalid, Chr$(KeyAscii)) Then
104     ElseIf KeyAscii = 8 Then
106         KeyAscii = 8
108     ElseIf KeyAscii = 13 Then
        Else
110         KeyAscii = 0
        End If

        '<EhFooter>
        Exit Sub

txtCharge_KeyPress_Err:
        ErrReport Err.Description, "LendingClientV2.frm_Loan.txtCharge_KeyPress", Erl

        Resume Next

        '</EhFooter>

End Sub

'<CSCM>
'--------------------------------------------------------------------------------
' Project    :       LendingClient
' Procedure  :       txtCharge_LostFocus
' Description:       [type_description_here]
' Created by :       Project Administrator
' Machine    :       LIGHT
' Date-Time  :       9/14/2017-8:42:01 AM
'
' Parameters :
'--------------------------------------------------------------------------------
'</CSCM>
Private Sub txtCharge_LostFocus()

        '<EhHeader>
        On Error GoTo txtCharge_LostFocus_Err

        '</EhHeader>
100     If btnAdd.Caption = "&Add" Then

            Exit Sub

        End If

102     Call SumCharges

        '<EhFooter>
        Exit Sub

txtCharge_LostFocus_Err:
        ErrReport Err.Description, "LendingClientV2.frm_Loan.txtCharge_LostFocus", Erl

        Resume Next

        '</EhFooter>

End Sub

'<CSCM>
'--------------------------------------------------------------------------------
' Project    :       LendingClient
' Procedure  :       txtCode_KeyPress
' Description:       [type_description_here]
' Created by :       Project Administrator
' Machine    :       LIGHT
' Date-Time  :       9/14/2017-8:42:01 AM
'
' Parameters :       KeyAscii (Integer)
'--------------------------------------------------------------------------------
'</CSCM>
Private Sub txtCode_KeyPress(KeyAscii As Integer)

        '<EhHeader>
        On Error GoTo txtCode_KeyPress_Err

        '</EhHeader>
        Dim strvalid As String

100     strvalid = "0987654321"

102     If InStr(1, strvalid, Chr$(KeyAscii)) Then
104     ElseIf KeyAscii = 8 Then
106         KeyAscii = 8
108     ElseIf KeyAscii = 13 Then
110         CheckNumberOfLoansAndCountTypes
            'remove not needed 00000 in start of code ----Call lenth
            'initialize textbox to blank
112         txtCharge.Text = "0"
114         txtNotPosted.Text = "0"
116         txtOverToCus.Text = "0"
118         txtTotalAmortization.Text = "0"
120         txtP.Text = "0"
122         txtTotalCharges.Text = "0"
124         txtLoanTotal.Text = "0"
126         txtTotal.Text = "0"
128         lblPerDay.Caption = "0"

            'txtTerms.Text = "0"
            'txtInterestRate.Text = "0"
            'add also this code to code textbox to check immedietly if the customer record is reversed.
            'Recheck Computation
            'Mao ne ang mo check if ang customer gereverse na ba siya..
            'Kung gereverse na gane dle na siya makaloan ug balik
            'Pero ug wala pa ge reverse makaloan pa siya
130         If rsCustomer.State = 1 Then rsCustomer.Close
            'TODO: old balance formating issue and convertion
132         rsCustomer.Open "Select * from tblCustomer where Code = " & Val( _
                    txtCode.Text) & " and status = 'Reversed'"

134         If rsCustomer.RecordCount > 0 Then
136             MsgBox _
                        "Customer is already reversed. He/she cannot make loan unless you make a New record for the customer."
138             txtCode.SetFocus

                Exit Sub

            End If

            'Searching for Existing Customer record based on Customer Code
140         If rsCustomer.State = 1 Then rsCustomer.Close
142         rsCustomer.Open "Select * from tblCustomer where Code = " & Val( _
                    txtCode.Text) & ""

            'Validate if customer exist then take action
144         If rsCustomer.RecordCount < 1 Then
146             If txtCode.Text = "" Then

                    Exit Sub

                End If

148             MsgBox "Customer record not found!"
150             txtCode.Text = ""
152             txtCode.SetFocus

                Exit Sub

            End If

            'Search if there is existing loan based on daterelease
154         If rsLoan.State = 1 Then rsLoan.Close
156         rsLoan.Open "Select * from tblLoan where DateRelease = #" & _
                    dtDateRelease.Value & "# and Code = " & txtCode.Text & _
                    " and Status = '" & "Good" & "'"

158         If rsCustomer.RecordCount = 0 Then
160             MsgBox "No Record Found !", vbInformation
162             txtCode.Text = ""
                'If there is existing loan today, can't add more on the same date
164         ElseIf rsLoan.RecordCount <> 0 Then
166             MsgBox "This Customer is already loaned Today  Can't add more loan "
168             txtCode.Text = ""
            Else

                'If the Customer record exist
170             If OptType(0) = True Then
                Else
                    'txtPrincipal.SetFocus
                    'Exit Sub
                End If

172             With rsCustomer
                    'txtCollector.Text = !Collector
174                 txtCustomer.Text = !lastname
176                 txtFirstname.Text = !firstname
178                 txtLifeInsurance.Text = Format$(!Balance, "###,###,###,##")

180                 If IsNull(!Balance) Then !Balance = 0
182                 lblLifeInsurance.Caption = Val(!Balance)
184                 lblBalance.Caption = Val(!Balance)
186                 lblCollectorCode.Caption = !CollectorCode
                    'lblCollectorFname.Caption = !CollectorFirstname
188                 lblCuCode.Caption = !code 'Alera
                    'txtFCollector.Text = !CollectorFirstname
                End With

190             If rsCollData.State = 1 Then rsCollData.Close
192             rsCollData.Open "Select * from tblColl_Data where Code = " & _
                        lblCollectorCode.Caption & " and  DateEmployed <= #" & _
                        dtDateRelease.Value & "# order by DateEmployed DESC"

194             If rsCollData.RecordCount <> 0 Then
196                 rsCollData.MoveFirst
198                 lblCollectorFname.Caption = rsCollData!firstname
200                 txtFCollector.Text = rsCollData!firstname
202                 txtCollector.Text = rsCollData!lastname
                Else
204                 lblCollectorFname.Caption = ""
206                 txtFCollector.Text = ""
208                 txtCollector.Text = ""
                End If

                'Pointing to Principal Field
210             txtPrincipal.SetFocus
            End If

        Else
212         KeyAscii = 0
        End If

        'End If
        '<EhFooter>
        Exit Sub

txtCode_KeyPress_Err:
        ErrReport Err.Description, "LendingClientV2.frm_Loan.txtCode_KeyPress", Erl

        Resume Next

        '</EhFooter>

End Sub

Private Sub txtCode_LostFocus()
    '100         Call txtCode_KeyPress(13)
End Sub

Private Sub txtCollection_KeyPress(KeyAscii As Integer)

        '<EhHeader>
        On Error GoTo txtCollection_KeyPress_Err

        '</EhHeader>
        Dim strvalid As String

100     strvalid = "0987654321"

102     If InStr(1, strvalid, Chr$(KeyAscii)) Then
104     ElseIf KeyAscii = 8 Then
106         KeyAscii = 8
108     ElseIf txtCollection.Text = "" Then
110         MsgBox "Please put the exact amount.", vbInformation
112         txtCollection.SetFocus
114     ElseIf KeyAscii = 13 Then
116         txtServicefee.SetFocus
        Else
118         KeyAscii = 0
        End If

        '<EhFooter>
        Exit Sub

txtCollection_KeyPress_Err:
        ErrReport Err.Description, "LendingClientV2.frm_Loan.txtCollection_KeyPress", Erl

        Resume Next

        '</EhFooter>

End Sub

'<CSCM>
'--------------------------------------------------------------------------------
' Project    :       LendingClient
' Procedure  :       txtCollection_LostFocus
' Description:       [type_description_here]
' Created by :       Project Administrator
' Machine    :       LIGHT
' Date-Time  :       9/14/2017-8:42:01 AM
'
' Parameters :
'--------------------------------------------------------------------------------
'</CSCM>
Private Sub txtCollection_LostFocus()

        '<EhHeader>
        On Error GoTo txtCollection_LostFocus_Err

        '</EhHeader>
100     If btnAdd.Caption = "&Add" Then

            Exit Sub

        End If

102     If txtCollection.Text = "" Then
        Else
104         Call SumCharges
        End If

        '<EhFooter>
        Exit Sub

txtCollection_LostFocus_Err:
        ErrReport Err.Description, "LendingClientV2.frm_Loan.txtCollection_LostFocus", Erl

        Resume Next

        '</EhFooter>

End Sub

'<CSCM>
'--------------------------------------------------------------------------------
' Project    :       LendingClient
' Procedure  :       txtCollection_MouseDown
' Description:       [type_description_here]
' Created by :       Project Administrator
' Machine    :       LIGHT
' Date-Time  :       9/14/2017-8:42:01 AM
'
' Parameters :       Button (Integer)
'                    Shift (Integer)
'                    x (Single)
'                    Y (Single)
'--------------------------------------------------------------------------------
'</CSCM>
Private Sub txtCollection_MouseDown(Button As Integer, _
                                    Shift As Integer, _
                                    X As Single, _
                                    Y As Single)

        '<EhHeader>
        On Error GoTo txtCollection_MouseDown_Err

        '</EhHeader>
100     If Button = vbRightButton Then
102         txtCollection.Locked = True
        Else
104         txtCollection.Locked = False
        End If

        '<EhFooter>
        Exit Sub

txtCollection_MouseDown_Err:
        ErrReport Err.Description, "LendingClientV2.frm_Loan.txtCollection_MouseDown", Erl

        Resume Next

        '</EhFooter>

End Sub

'<CSCM>
'--------------------------------------------------------------------------------
' Project    :       LendingClient
' Procedure  :       txtDelivery_KeyPress
' Description:       [type_description_here]
' Created by :       Project Administrator
' Machine    :       LIGHT
' Date-Time  :       9/14/2017-8:42:01 AM
'
' Parameters :       KeyAscii (Integer)
'--------------------------------------------------------------------------------
'</CSCM>
Private Sub txtDelivery_KeyPress(KeyAscii As Integer)

        '<EhHeader>
        On Error GoTo txtDelivery_KeyPress_Err

        '</EhHeader>
100     If KeyAscii = 13 Then
102         txtPenalty.SetFocus
        End If

        '<EhFooter>
        Exit Sub

txtDelivery_KeyPress_Err:
        ErrReport Err.Description, "LendingClientV2.frm_Loan.txtDelivery_KeyPress", Erl

        Resume Next

        '</EhFooter>

End Sub

'<CSCM>
'--------------------------------------------------------------------------------
' Project    :       LendingClient
' Procedure  :       txtDelivery_LostFocus
' Description:       [type_description_here]
' Created by :       Project Administrator
' Machine    :       LIGHT
' Date-Time  :       9/14/2017-8:42:01 AM
'
' Parameters :
'--------------------------------------------------------------------------------
'</CSCM>
Private Sub txtDelivery_LostFocus()

        '<EhHeader>
        On Error GoTo txtDelivery_LostFocus_Err

        '</EhHeader>
100     If btnAdd.Caption = "&Add" Then

            Exit Sub

        End If

102     Call SumCharges

        '<EhFooter>
        Exit Sub

txtDelivery_LostFocus_Err:
        ErrReport Err.Description, "LendingClientV2.frm_Loan.txtDelivery_LostFocus", Erl

        Resume Next

        '</EhFooter>

End Sub

'<CSCM>
'--------------------------------------------------------------------------------
' Project    :       LendingClient
' Procedure  :       txtDelivery_MouseDown
' Description:       [type_description_here]
' Created by :       Project Administrator
' Machine    :       LIGHT
' Date-Time  :       9/14/2017-8:42:01 AM
'
' Parameters :       Button (Integer)
'                    Shift (Integer)
'                    x (Single)
'                    Y (Single)
'--------------------------------------------------------------------------------
'</CSCM>
Private Sub txtDelivery_MouseDown(Button As Integer, _
                                  Shift As Integer, _
                                  X As Single, _
                                  Y As Single)

        '<EhHeader>
        On Error GoTo txtDelivery_MouseDown_Err

        '</EhHeader>
100     If Button = vbRightButton Then
102         txtDelivery.Locked = True
        Else
104         txtDelivery.Locked = False
        End If

        '<EhFooter>
        Exit Sub

txtDelivery_MouseDown_Err:
        ErrReport Err.Description, "LendingClientV2.frm_Loan.txtDelivery_MouseDown", Erl

        Resume Next

        '</EhFooter>

End Sub

'<CSCM>
'--------------------------------------------------------------------------------
' Project    :       LendingClient
' Procedure  :       txtFireInsurance_KeyPress
' Description:       [type_description_here]
' Created by :       Project Administrator
' Machine    :       LIGHT
' Date-Time  :       9/14/2017-8:42:01 AM
'
' Parameters :       KeyAscii (Integer)
'--------------------------------------------------------------------------------
'</CSCM>
Private Sub txtFireInsurance_KeyPress(KeyAscii As Integer)

        '<EhHeader>
        On Error GoTo txtFireInsurance_KeyPress_Err

        '</EhHeader>
        Dim strvalid As String

100     strvalid = "0987654321"

102     If InStr(1, strvalid, Chr$(KeyAscii)) Then
104     ElseIf KeyAscii = 8 Then
106         KeyAscii = 8
108     ElseIf txtFireInsurance.Text = "" Then
110         MsgBox "Please put the exact amount.", vbInformation
112         txtFireInsurance.SetFocus
114     ElseIf KeyAscii = 13 Then
116         Call SumCharges
            'txtCollection.Enabled = True
            '120         txtCollection.SetFocus
        Else
118         KeyAscii = 0
        End If

        '<EhFooter>
        Exit Sub

txtFireInsurance_KeyPress_Err:
        ErrReport Err.Description, _
                "LendingClientV2.frm_Loan.txtFireInsurance_KeyPress", Erl

        Resume Next

        '</EhFooter>

End Sub

'<CSCM>
'--------------------------------------------------------------------------------
' Project    :       LendingClient
' Procedure  :       txtFireInsurance_LostFocus
' Description:       [type_description_here]
' Created by :       Project Administrator
' Machine    :       LIGHT
' Date-Time  :       9/14/2017-8:42:01 AM
'
' Parameters :
'--------------------------------------------------------------------------------
'</CSCM>
Private Sub txtFireInsurance_LostFocus()

        '<EhHeader>
        On Error GoTo txtFireInsurance_LostFocus_Err

        '</EhHeader>
100     If btnAdd.Caption = "&Add" Then

            Exit Sub

        End If

102     If txtFireInsurance.Text = "" Then
        Else

104         If btnAdd.Caption = "&Add" Then

                Exit Sub

            End If

106         Call SumCharges
        End If

        '<EhFooter>
        Exit Sub

txtFireInsurance_LostFocus_Err:
        ErrReport Err.Description, _
                "LendingClientV2.frm_Loan.txtFireInsurance_LostFocus", Erl

        Resume Next

        '</EhFooter>

End Sub

'<CSCM>
'--------------------------------------------------------------------------------
' Project    :       LendingClient
' Procedure  :       txtFireInsurance_MouseDown
' Description:       [type_description_here]
' Created by :       Project Administrator
' Machine    :       LIGHT
' Date-Time  :       9/14/2017-8:42:01 AM
'
' Parameters :       Button (Integer)
'                    Shift (Integer)
'                    x (Single)
'                    Y (Single)
'--------------------------------------------------------------------------------
'</CSCM>
Private Sub txtFireInsurance_MouseDown(Button As Integer, _
                                       Shift As Integer, _
                                       X As Single, _
                                       Y As Single)

        '<EhHeader>
        On Error GoTo txtFireInsurance_MouseDown_Err

        '</EhHeader>
100     If Button = vbRightButton Then
102         txtFireInsurance.Locked = True
        Else
104         txtFireInsurance.Locked = False
        End If

        '<EhFooter>
        Exit Sub

txtFireInsurance_MouseDown_Err:
        ErrReport Err.Description, _
                "LendingClientV2.frm_Loan.txtFireInsurance_MouseDown", Erl

        Resume Next

        '</EhFooter>

End Sub

Private Sub txtInterestRate_Change()

        '<EhHeader>
        On Error GoTo txtInterestRate_Change_Err

        '</EhHeader>
100     If OptType(1) = True Then

            Exit Sub

        End If

102     If btnAdd.Caption = "&Add" Then

            Exit Sub

        End If

104     If Val(txtPrincipal.Text) = 0 Then

            Exit Sub

        End If

106     Call SumCharges
108     txtPrincipal_Change

        '<EhFooter>
        Exit Sub

txtInterestRate_Change_Err:
        ErrReport Err.Description, "LendingClientV2.frm_Loan.txtInterestRate_Change", Erl

        Resume Next

        '</EhFooter>

End Sub

Private Sub txtInterestRate_GotFocus()

        '<EhHeader>
        On Error GoTo txtInterestRate_GotFocus_Err

        '</EhHeader>
100     If btnAdd.Caption = "&Add" Then

            Exit Sub

        End If

102     Call SumCharges
104     txtPrincipal_Change

        '<EhFooter>
        Exit Sub

txtInterestRate_GotFocus_Err:
        ErrReport Err.Description, "LendingClientV2.frm_Loan.txtInterestRate_GotFocus", _
                Erl

        Resume Next

        '</EhFooter>

End Sub

Private Sub txtInterestRate_KeyPress(KeyAscii As Integer)

        '<EhHeader>
        On Error GoTo txtInterestRate_KeyPress_Err

        '</EhHeader>

100     Call SumCharges
102     txtPrincipal_Change

        '<EhFooter>
        Exit Sub

txtInterestRate_KeyPress_Err:
        ErrReport Err.Description, "LendingClientV2.frm_Loan.txtInterestRate_KeyPress", _
                Erl

        Resume Next

        '</EhFooter>

End Sub

Private Sub txtInterestRate_LostFocus()

        '<EhHeader>
        On Error GoTo txtInterestRate_LostFocus_Err

        '</EhHeader>
100     If btnAdd.Caption = "&Add" Then

            Exit Sub

        End If

102     Call SumCharges

        '<EhFooter>
        Exit Sub

txtInterestRate_LostFocus_Err:
        ErrReport Err.Description, _
                "LendingClientV2.frm_Loan.txtInterestRate_LostFocus", Erl

        Resume Next

        '</EhFooter>

End Sub

Private Sub txtLifeInsurance_Change()

        '<EhHeader>
        On Error GoTo txtLifeInsurance_Change_Err

        '</EhHeader>
100     If btnAdd.Caption = "&Add" Then

            Exit Sub

        End If

102     If Val(txtLifeInsurance.Text) <> 0 Then
104         OptType(1).Visible = True
        Else
106         OptType(1).Visible = False
        End If

        '<EhFooter>
        Exit Sub

txtLifeInsurance_Change_Err:
        ErrReport Err.Description, "LendingClientV2.frm_Loan.txtLifeInsurance_Change", Erl

        Resume Next

        '</EhFooter>

End Sub

'<CSCM>
'--------------------------------------------------------------------------------
' Project    :       LendingClient
' Procedure  :       txtLifeInsurance_KeyPress
' Description:       current regular loan balance
' Created by :       Project Administrator
' Machine    :       LIGHT
' Date-Time  :       9/14/2017-8:42:01 AM
'
' Parameters :       KeyAscii (Integer)
'--------------------------------------------------------------------------------
'</CSCM>
Private Sub txtLifeInsurance_KeyPress(KeyAscii As Integer)

        '<EhHeader>
        On Error GoTo txtLifeInsurance_KeyPress_Err

        '</EhHeader>
        Dim strvalid As String

100     strvalid = "0987654321"

102     If InStr(1, strvalid, Chr$(KeyAscii)) Then
104     ElseIf KeyAscii = 8 Then
106         KeyAscii = 8
108     ElseIf txtLifeInsurance.Text = "" Then
110         MsgBox "Please put the exact amount.", vbInformation
112         txtLifeInsurance.SetFocus
114     ElseIf KeyAscii = 13 Then
116         txtPenalty.SetFocus
        End If

        '<EhFooter>
        Exit Sub

txtLifeInsurance_KeyPress_Err:
        ErrReport Err.Description, _
                "LendingClientV2.frm_Loan.txtLifeInsurance_KeyPress", Erl

        Resume Next

        '</EhFooter>

End Sub

'<CSCM>
'--------------------------------------------------------------------------------
' Project    :       LendingClient
' Procedure  :       txtLifeInsurance_LostFocus
' Description:       [type_description_here]
' Created by :       Project Administrator
' Machine    :       LIGHT
' Date-Time  :       9/14/2017-8:42:01 AM
'
' Parameters :
'--------------------------------------------------------------------------------
'</CSCM>
Private Sub txtLifeInsurance_LostFocus()

        '<EhHeader>
        On Error GoTo txtLifeInsurance_LostFocus_Err

        '</EhHeader>
100     If btnAdd.Caption = "&Add" Then

            Exit Sub

        End If

102     If txtLifeInsurance.Text = "" Then
        Else
104         Call SumCharges
        End If

        '<EhFooter>
        Exit Sub

txtLifeInsurance_LostFocus_Err:
        ErrReport Err.Description, _
                "LendingClientV2.frm_Loan.txtLifeInsurance_LostFocus", Erl

        Resume Next

        '</EhFooter>

End Sub

Private Sub txtMature_Change()

'MsgBox ("stop")



End Sub

'<CSCM>
'--------------------------------------------------------------------------------
' Project    :       LendingClient
' Procedure  :       txtNotPosted_KeyPress
' Description:       [type_description_here]
' Created by :       Project Administrator
' Machine    :       LIGHT
' Date-Time  :       9/14/2017-8:42:01 AM
'
' Parameters :       KeyAscii (Integer)
'--------------------------------------------------------------------------------
'</CSCM>
Private Sub txtNotPosted_KeyPress(KeyAscii As Integer)

        '<EhHeader>
        On Error GoTo txtNotPosted_KeyPress_Err

        '</EhHeader>
        Dim strvalid As String

100     strvalid = "0987654321"

102     If InStr(1, strvalid, Chr$(KeyAscii)) Then
104     ElseIf KeyAscii = 8 Then
106         KeyAscii = 8
108     ElseIf KeyAscii = 13 Then
        Else
110         KeyAscii = 0
        End If

        '<EhFooter>
        Exit Sub

txtNotPosted_KeyPress_Err:
        ErrReport Err.Description, "LendingClientV2.frm_Loan.txtNotPosted_KeyPress", Erl

        Resume Next

        '</EhFooter>

End Sub

'<CSCM>
'--------------------------------------------------------------------------------
' Project    :       LendingClient
' Procedure  :       txtNotPosted_LostFocus
' Description:       [type_description_here]
' Created by :       Project Administrator
' Machine    :       LIGHT
' Date-Time  :       9/14/2017-8:42:01 AM
'
' Parameters :
'--------------------------------------------------------------------------------
'</CSCM>
Private Sub txtNotPosted_LostFocus()

        '<EhHeader>
        On Error GoTo txtNotPosted_LostFocus_Err

        '</EhHeader>
100     If btnAdd.Caption = "&Add" Then

            Exit Sub

        End If

102     Call SumCharges

        '<EhFooter>
        Exit Sub

txtNotPosted_LostFocus_Err:
        ErrReport Err.Description, "LendingClientV2.frm_Loan.txtNotPosted_LostFocus", Erl

        Resume Next

        '</EhFooter>

End Sub

'<CSCM>
'--------------------------------------------------------------------------------
' Project    :       LendingClient
' Procedure  :       txtOverToCus_KeyPress
' Description:       [type_description_here]
' Created by :       Project Administrator
' Machine    :       LIGHT
' Date-Time  :       9/14/2017-8:42:01 AM
'
' Parameters :       KeyAscii (Integer)
'--------------------------------------------------------------------------------
'</CSCM>
Private Sub txtOverToCus_KeyPress(KeyAscii As Integer)

        '<EhHeader>
        On Error GoTo txtOverToCus_KeyPress_Err

        '</EhHeader>
        Dim strvalid As String

100     strvalid = "0987654321"

102     If InStr(1, strvalid, Chr$(KeyAscii)) Then
104     ElseIf KeyAscii = 8 Then
106         KeyAscii = 8
108     ElseIf KeyAscii = 13 Then
        Else
110         KeyAscii = 0
        End If

        '<EhFooter>
        Exit Sub

txtOverToCus_KeyPress_Err:
        ErrReport Err.Description, "LendingClientV2.frm_Loan.txtOverToCus_KeyPress", Erl

        Resume Next

        '</EhFooter>

End Sub

'<CSCM>
'--------------------------------------------------------------------------------
' Project    :       LendingClient
' Procedure  :       txtOverToCus_LostFocus
' Description:       [type_description_here]
' Created by :       Project Administrator
' Machine    :       LIGHT
' Date-Time  :       9/14/2017-8:42:01 AM
'
' Parameters :
'--------------------------------------------------------------------------------
'</CSCM>
Private Sub txtOverToCus_LostFocus()

        '<EhHeader>
        On Error GoTo txtOverToCus_LostFocus_Err

        '</EhHeader>
100     If btnAdd.Caption = "&Add" Then

            Exit Sub

        End If

102     Call SumCharges

        '<EhFooter>
        Exit Sub

txtOverToCus_LostFocus_Err:
        ErrReport Err.Description, "LendingClientV2.frm_Loan.txtOverToCus_LostFocus", Erl

        Resume Next

        '</EhFooter>

End Sub

'<CSCM>
'--------------------------------------------------------------------------------
' Project    :       LendingClient
' Procedure  :       txtPassbook_KeyPress
' Description:       [type_description_here]
' Created by :       Project Administrator
' Machine    :       LIGHT
' Date-Time  :       9/14/2017-8:42:01 AM
'
' Parameters :       KeyAscii (Integer)
'--------------------------------------------------------------------------------
'</CSCM>
Private Sub txtPassbook_KeyPress(KeyAscii As Integer)

        '<EhHeader>
        On Error GoTo txtPassbook_KeyPress_Err

        '</EhHeader>
        Dim strvalid As String

100     strvalid = "0987654321"

102     If InStr(1, strvalid, Chr$(KeyAscii)) Then
104     ElseIf KeyAscii = 8 Then
106         KeyAscii = 8
108     ElseIf KeyAscii = 13 Then
            'Call SumCharges
110         Call btnAdd.SetFocus
        Else
112         KeyAscii = 13
        End If

        '<EhFooter>
        Exit Sub

txtPassbook_KeyPress_Err:
        ErrReport Err.Description, "LendingClientV2.frm_Loan.txtPassbook_KeyPress", Erl

        Resume Next

        '</EhFooter>

End Sub

'<CSCM>
'--------------------------------------------------------------------------------
' Project    :       LendingClient
' Procedure  :       txtPassbook_LostFocus
' Description:       [type_description_here]
' Created by :       Project Administrator
' Machine    :       LIGHT
' Date-Time  :       9/14/2017-8:42:01 AM
'
' Parameters :
'--------------------------------------------------------------------------------
'</CSCM>
Private Sub txtPassbook_LostFocus()

        '<EhHeader>
        On Error GoTo txtPassbook_LostFocus_Err

        '</EhHeader>
100     If btnAdd.Caption = "&Add" Then

            Exit Sub

        End If

102     Call SumCharges

        '<EhFooter>
        Exit Sub

txtPassbook_LostFocus_Err:
        ErrReport Err.Description, "LendingClientV2.frm_Loan.txtPassbook_LostFocus", Erl

        Resume Next

        '</EhFooter>

End Sub

'<CSCM>
'--------------------------------------------------------------------------------
' Project    :       LendingClient
' Procedure  :       txtPassbook_MouseDown
' Description:       [type_description_here]
' Created by :       Project Administrator
' Machine    :       LIGHT
' Date-Time  :       9/14/2017-8:42:01 AM
'
' Parameters :       Button (Integer)
'                    Shift (Integer)
'                    x (Single)
'                    Y (Single)
'--------------------------------------------------------------------------------
'</CSCM>
Private Sub txtPassbook_MouseDown(Button As Integer, _
                                  Shift As Integer, _
                                  X As Single, _
                                  Y As Single)

        '<EhHeader>
        On Error GoTo txtPassbook_MouseDown_Err

        '</EhHeader>
100     If Button = vbRightButton Then
102         txtPassbook.Locked = True
        Else
104         txtPassbook.Locked = False
        End If

        '<EhFooter>
        Exit Sub

txtPassbook_MouseDown_Err:
        ErrReport Err.Description, "LendingClientV2.frm_Loan.txtPassbook_MouseDown", Erl

        Resume Next

        '</EhFooter>

End Sub

'<CSCM>
'--------------------------------------------------------------------------------
' Project    :       LendingClient
' Procedure  :       txtPenalty_KeyPress
' Description:       [type_description_here]
' Created by :       Project Administrator
' Machine    :       LIGHT
' Date-Time  :       9/14/2017-8:42:01 AM
'
' Parameters :       KeyAscii (Integer)
'--------------------------------------------------------------------------------
'</CSCM>
Private Sub txtPenalty_KeyPress(KeyAscii As Integer)

        '<EhHeader>
        On Error GoTo txtPenalty_KeyPress_Err

        '</EhHeader>
        Dim strvalid As String

100     strvalid = "0987654321"

102     If InStr(1, strvalid, Chr$(KeyAscii)) Then
104     ElseIf KeyAscii = 8 Then
106         KeyAscii = 8
108     ElseIf KeyAscii = 13 Then
            '  Sum = Val(txtFireInsurance.Text) + Val(txtCollection.Text) + Val(txtServicefee.Text) + Val(txtLifeInsurance.Text) + Val(txtDelivery.Text) + Val(txtPenalty.Text) + Val(txtPassbook.Text)
            '
            ' Summ = Val(txtPrincipal.Text) - Val(txtTotalCharges.Text)
            '  txtLoanTotal.Text = Val(Summ)
110         txtPassbook.SetFocus
        Else
112         KeyAscii = 0
        End If

        '<EhFooter>
        Exit Sub

txtPenalty_KeyPress_Err:
        ErrReport Err.Description, "LendingClientV2.frm_Loan.txtPenalty_KeyPress", Erl

        Resume Next

        '</EhFooter>

End Sub

'<CSCM>
'--------------------------------------------------------------------------------
' Project    :       LendingClient
' Procedure  :       txtPenalty_LostFocus
' Description:       [type_description_here]
' Created by :       Project Administrator
' Machine    :       LIGHT
' Date-Time  :       9/14/2017-8:42:01 AM
'
' Parameters :
'--------------------------------------------------------------------------------
'</CSCM>
Private Sub txtPenalty_LostFocus()

        '<EhHeader>
        On Error GoTo txtPenalty_LostFocus_Err

        '</EhHeader>
100     If btnAdd.Caption = "&Add" Then

            Exit Sub

        End If

102     Call SumCharges
104     txtPassbook.SetFocus

        '<EhFooter>
        Exit Sub

txtPenalty_LostFocus_Err:
        ErrReport Err.Description, "LendingClientV2.frm_Loan.txtPenalty_LostFocus", Erl

        Resume Next

        '</EhFooter>

End Sub

'<CSCM>
'--------------------------------------------------------------------------------
' Project    :       LendingClient
' Procedure  :       txtPenalty_MouseDown
' Description:       [type_description_here]
' Created by :       Project Administrator
' Machine    :       LIGHT
' Date-Time  :       9/14/2017-8:42:01 AM
'
' Parameters :       Button (Integer)
'                    Shift (Integer)
'                    x (Single)
'                    Y (Single)
'--------------------------------------------------------------------------------
'</CSCM>
Private Sub txtPenalty_MouseDown(Button As Integer, _
                                 Shift As Integer, _
                                 X As Single, _
                                 Y As Single)

        '<EhHeader>
        On Error GoTo txtPenalty_MouseDown_Err

        '</EhHeader>
100     If Button = vbRightButton Then
102         txtPenalty.Locked = True
        Else
104         txtPenalty.Locked = False
        End If

        '<EhFooter>
        Exit Sub

txtPenalty_MouseDown_Err:
        ErrReport Err.Description, "LendingClientV2.frm_Loan.txtPenalty_MouseDown", Erl

        Resume Next

        '</EhFooter>

End Sub

Private Sub txtPeriodPaMore_Change()

        '<EhHeader>
        On Error GoTo txtPeriodPaMore_Change_Err

        '</EhHeader>

100     txtTerms = Val(txtPeriodPaMore) * 30
102     SumCharges

        '<EhFooter>
        Exit Sub

txtPeriodPaMore_Change_Err:
        ErrReport Err.Description, "LendingClientV2.frm_Loan.txtPeriodPaMore_Change", Erl

        Resume Next

        '</EhFooter>

End Sub

'<CSCM>
'--------------------------------------------------------------------------------
' Project    :       LendingClient
' Procedure  :       txtPrincipal_Change
' Description:       [type_description_here]
' Created by :       Project Administrator
' Machine    :       LIGHT
' Date-Time  :       9/14/2017-8:42:01 AM
'
' Parameters :
'--------------------------------------------------------------------------------
'</CSCM>
Private Sub txtPrincipal_Change()

        '<EhHeader>
        On Error GoTo txtPrincipal_Change_Err

        '</EhHeader>

100     lblFormattedPrincipal = Format(txtPrincipal, "###,###,###.00")

102     If btnAdd.Caption = "&Add" Then

            Exit Sub

        End If

104     If Val(txtPrincipal.Text) = 0 Then

            Exit Sub

        End If

106     Call Comp_Interest_Principal_AmortizationLoan

'108     Select Case txtInterestRate
'
'            Case 9 '6
'110             txtFireInsurance.Text = Val(txtPrincipal) * 0.02
'
'112         Case 13.5 '9
'114             txtFireInsurance.Text = Val(txtPrincipal) * 0.03
'
'116         Case 18 '12
'118             txtFireInsurance.Text = Val(txtPrincipal) * 0.04
'
'120         Case 22.5 '15
'122             txtFireInsurance.Text = Val(txtPrincipal) * 0.05
'
'124         Case 27 '18
'126             txtFireInsurance.Text = Val(txtPrincipal) * 0.06
'
'128         Case Else
'130             txtFireInsurance.Text = Val(txtPrincipal) * 0.06
'        End Select

132     Call SumCharges

        '<EhFooter>
        Exit Sub

txtPrincipal_Change_Err:
        ErrReport Err.Description, "LendingClientV2.frm_Loan.txtPrincipal_Change", Erl

        Resume Next

        '</EhFooter>

End Sub

'<CSCM>
'--------------------------------------------------------------------------------
' Project    :       LendingClient
' Procedure  :       txtPrincipal_KeyPress
' Description:       [type_description_here]
' Created by :       Project Administrator
' Machine    :       LIGHT
' Date-Time  :       9/14/2017-8:42:01 AM
'
' Parameters :       KeyAscii (Integer)
'--------------------------------------------------------------------------------
'</CSCM>
Private Sub txtPrincipal_KeyPress(KeyAscii As Integer)

        '<EhHeader>
        On Error GoTo txtPrincipal_KeyPress_Err

        '</EhHeader>
        Dim strvalid As String

100     strvalid = "0987654321"

102     If InStr(1, strvalid, Chr$(KeyAscii)) Then
104     ElseIf KeyAscii = 8 Then
106         KeyAscii = 8
108     ElseIf KeyAscii = 13 Then
110         txtP.Text = Val(txtPrincipal.Text)
112         dtDateRelease.SetFocus
        Else
114         KeyAscii = 0
        End If

        '<EhFooter>
        Exit Sub

txtPrincipal_KeyPress_Err:
        ErrReport Err.Description, "LendingClientV2.frm_Loan.txtPrincipal_KeyPress", Erl

        Resume Next

        '</EhFooter>

End Sub

'<CSCM>
'--------------------------------------------------------------------------------
' Project    :       LendingClient
' Procedure  :       txtPrincipal_LostFocus
' Description:       [type_description_here]
' Created by :       Project Administrator
' Machine    :       LIGHT
' Date-Time  :       9/14/2017-8:42:01 AM
'
' Parameters :
'--------------------------------------------------------------------------------
'</CSCM>
Private Sub txtPrincipal_LostFocus()

        '<EhHeader>
        On Error GoTo txtPrincipal_LostFocus_Err

        '</EhHeader>
100     If txtPrincipal.Text = "" Or Val(txtPrincipal.Text) = 0 Then
102         MsgBox _
                    "Dili Pwede blanko or Zero! Please enter Principal Amount more than Zero"

            'txtPrincipal.SetFocus
            Exit Sub

        End If

104     If btnAdd.Caption = "&Add" Then

            Exit Sub

        End If

106     txtP.Text = txtPrincipal.Text

108     If Val(txtPrincipal.Text) = 0 Then

            Exit Sub

        End If

110     Call SumCharges

        '<EhFooter>
        Exit Sub

txtPrincipal_LostFocus_Err:
        ErrReport Err.Description, "LendingClientV2.frm_Loan.txtPrincipal_LostFocus", Erl

        Resume Next

        '</EhFooter>

End Sub

'<CSCM>
'--------------------------------------------------------------------------------
' Project    :       LendingClient
' Procedure  :       txtPrincipal_MouseDown
' Description:       [type_description_here]
' Created by :       Project Administrator
' Machine    :       LIGHT
' Date-Time  :       9/14/2017-8:42:01 AM
'
' Parameters :       Button (Integer)
'                    Shift (Integer)
'                    x (Single)
'                    Y (Single)
'--------------------------------------------------------------------------------
'</CSCM>
Private Sub txtPrincipal_MouseDown(Button As Integer, _
                                   Shift As Integer, _
                                   X As Single, _
                                   Y As Single)

        '<EhHeader>
        On Error GoTo txtPrincipal_MouseDown_Err

        '</EhHeader>
100     If Button = vbRightButton Then
102         txtPrincipal.Locked = True
        Else
104         txtPrincipal.Locked = False
        End If

        '<EhFooter>
        Exit Sub

txtPrincipal_MouseDown_Err:
        ErrReport Err.Description, "LendingClientV2.frm_Loan.txtPrincipal_MouseDown", Erl

        Resume Next

        '</EhFooter>

End Sub

Private Sub txtSearch_KeyPress(KeyAscii As Integer)

        '<EhHeader>
        On Error GoTo txtSearch_KeyPress_Err

        '</EhHeader>
100     If KeyAscii <> 13 Then

            Exit Sub

        End If

102     If rsLoan.State = 1 Then rsLoan.Close
104     rsLoan.Open "Select * from tblLoan where Customer like '" & txtSearch.Text & _
                "%' or Code like '" & txtSearch.Text & "%' or LoanID like '" & _
                txtSearch.Text & "%' or FirstName like '" & txtSearch.Text & _
                "%' Order by LoanID Desc"
106     Set DataGrid1.DataSource = rsLoan

        '<EhFooter>
        Exit Sub

txtSearch_KeyPress_Err:
        ErrReport Err.Description, "LendingClientV2.frm_Loan.txtSearch_KeyPress", Erl

        Resume Next

        '</EhFooter>

End Sub

'<CSCM>
'--------------------------------------------------------------------------------
' Project    :       LendingClient
' Procedure  :       txtServicefee_KeyPress
' Description:       [type_description_here]
' Created by :       Project Administrator
' Machine    :       LIGHT
' Date-Time  :       9/14/2017-8:42:01 AM
'
' Parameters :       KeyAscii (Integer)
'--------------------------------------------------------------------------------
'</CSCM>
Private Sub txtServicefee_KeyPress(KeyAscii As Integer)

        '<EhHeader>
        On Error GoTo txtServicefee_KeyPress_Err

        '</EhHeader>
        Dim strvalid As String

100     strvalid = "0987654321"

102     If InStr(1, strvalid, Chr$(KeyAscii)) Then
104     ElseIf KeyAscii = 8 Then
106         KeyAscii = 8
108     ElseIf txtServicefee.Text = "" Then
110         MsgBox "Please put the exact amount.", vbInformation
112         txtServicefee.SetFocus
114     ElseIf KeyAscii = 13 Then
116         txtPenalty.SetFocus
        Else
118         KeyAscii = 0
        End If

        '<EhFooter>
        Exit Sub

txtServicefee_KeyPress_Err:
        ErrReport Err.Description, "LendingClientV2.frm_Loan.txtServicefee_KeyPress", Erl

        Resume Next

        '</EhFooter>

End Sub

'<CSCM>
'--------------------------------------------------------------------------------
' Project    :       LendingClient
' Procedure  :       txtServicefee_LostFocus
' Description:       [type_description_here]
' Created by :       Project Administrator
' Machine    :       LIGHT
' Date-Time  :       9/14/2017-8:42:01 AM
'
' Parameters :
'--------------------------------------------------------------------------------
'</CSCM>
Private Sub txtServicefee_LostFocus()

        '<EhHeader>
        On Error GoTo txtServicefee_LostFocus_Err

        '</EhHeader>
100     If btnAdd.Caption = "&Add" Then

            Exit Sub

        End If

102     If txtServicefee.Text = "" Then
        Else
104         Call SumCharges
        End If

        '<EhFooter>
        Exit Sub

txtServicefee_LostFocus_Err:
        ErrReport Err.Description, "LendingClientV2.frm_Loan.txtServicefee_LostFocus", Erl

        Resume Next

        '</EhFooter>

End Sub

Private Sub txtTerms_Change()

        '<EhHeader>
        On Error GoTo txtTerms_Change_Err

        '</EhHeader>
100     If btnAdd.Caption = "&Add" Then

            Exit Sub

        End If

        'SumCharges
102     If OptType(0).Value = True Then
        Else

            Exit Sub

        End If

104     txtPrincipal_Change

        'If txtCode = "" Then Exit Sub
        'todo add exit sub condition if no principal yet
106     Select Case txtTerms

            Case 35 '30 '1 month
108             txtInterestRate = 9 '6
110             txtMature.Text = DateAdd("d", 35, dtDateRelease.Value)

112         Case 52 '45 '1.5 months
114             txtInterestRate = 13.5  '9
116             txtMature.Text = DateAdd("d", 52, dtDateRelease.Value)

118         Case 70 '60 '2 months
120             txtInterestRate = 18 '12
122             txtMature.Text = DateAdd("d", 70, dtDateRelease.Value)

124         Case 87 '75 '2.5 months
126             txtInterestRate = 22.5 '15
128             txtMature.Text = DateAdd("d", 87, dtDateRelease.Value)

130         Case 105 '90 ' 3 months
132             txtInterestRate = 27 '18
134             txtMature.Text = DateAdd("d", 105, dtDateRelease.Value)

136         Case 0

                'txtInterestRate = 0
138         Case Else ' more than 3 months
                'MsgBox ("Invalid value please type again")
140             txtMature.Text = DateAdd("d", Val(txtTerms), dtDateRelease.Value)
142             txtInterestRate = 27 '18
        End Select

        '<EhFooter>
        Exit Sub

txtTerms_Change_Err:
        ErrReport Err.Description, "LendingClientV2.frm_Loan.txtTerms_Change", Erl

        Resume Next

        '</EhFooter>

End Sub

'<CSCM>
'--------------------------------------------------------------------------------
' Project    :       LendingClient
' Procedure  :       txtTotal_KeyPress
' Description:       [type_description_here]
' Created by :       Project Administrator
' Machine    :       LIGHT
' Date-Time  :       9/14/2017-8:42:00 AM
'
' Parameters :       KeyAscii (Integer)
'--------------------------------------------------------------------------------
'</CSCM>
Private Sub txtTotal_KeyPress(KeyAscii As Integer)

        '<EhHeader>
        On Error GoTo txtTotal_KeyPress_Err

        '</EhHeader>
        Dim strvalid As String

100     strvalid = "0987654321"

102     If InStr(1, strvalid, Chr$(KeyAscii)) Then
104     ElseIf KeyAscii = 8 Then
106         KeyAscii = 8
        Else
108         KeyAscii = 0
        End If

        '<EhFooter>
        Exit Sub

txtTotal_KeyPress_Err:
        ErrReport Err.Description, "LendingClientV2.frm_Loan.txtTotal_KeyPress", Erl

        Resume Next

        '</EhFooter>

End Sub
