VERSION 5.00
Begin VB.Form frmBackupDB 
   Caption         =   "Backup System"
   ClientHeight    =   3135
   ClientLeft      =   28860
   ClientTop       =   405
   ClientWidth     =   4680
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
   ScaleHeight     =   3135
   ScaleWidth      =   4680
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Timer Timer1 
      Interval        =   7000
      Left            =   240
      Top             =   120
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Backup Data"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1935
      Left            =   1080
      TabIndex        =   0
      Top             =   720
      Width           =   2655
   End
End
Attribute VB_Name = "frmBackupDB"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Command1_Click()

        '<EhHeader>
        On Error GoTo Command1_Click_Err

        '</EhHeader>

100     Call BACKUP

        '<EhFooter>
        Exit Sub

Command1_Click_Err:
        ErrReport Err.Description, _
            "LendingJajavi3.frmBackupDB.Command1_Click", _
            Erl

        Resume Next

        '</EhFooter>

End Sub

Sub BACKUP()

        '<EhHeader>
        On Error GoTo BackuP_Err

        '</EhHeader>
        Dim SourceFile, DestinationFile, _
            tryagain, result

        Dim strBackupEXT As String

100     MousePointer = vbHourglass
102     strBackupEXT = Format(Format(Date, _
            "MMddyyyy"), "000000") & " " & _
            Format(Time, "HHMMSS")

        'Backup Database
        On Error GoTo handler

        'local
104     SourceFile = ServerPath & _
            "\DB\JCASHDB.MDB" ' Define source file name.
106     DestinationFile = ServerPath & _
            "\DB\BKUP\BACKUP-MELANN" & _
            strBackupEXT & ".BAK" '
        'Define target file name.
108     result = apiCopyFile(SourceFile, _
            DestinationFile, False)
        'USB location drive z:
110     SourceFile = ServerPath & _
            "\DB\JCASHDB.MDB" ' Define source file name.
112     DestinationFile = _
            "z:\BKUP\BACKUP-MELANN-" & _
            strBackupEXT & ".BAK" '
        'Define target file name.
114     result = apiCopyFile(SourceFile, _
            DestinationFile, False)

116     If result = 0 Then

118         Do Until result = 1
120             tryagain = MsgBox( _
                    "Back-up failed.... PLEASE CHECK USB FLASH DRIVE Z: IS CONNECTED", _
                    vbRetryCancel)

122             If tryagain = vbRetry Then
124                 result = apiCopyFile( _
                        SourceFile, _
                        DestinationFile, False)

126                 If result = 1 Then
128                     MsgBox _
                            "Back-up complete !!"
130                     MousePointer = vbNormal
                    End If

                Else
132                 MsgBox ( _
                        "WARNING - NO BACK-UP DONE - please call Brayan - 0915-891-8530 / 09476282259 !!!!")
134                 result = 1
136                 MousePointer = vbNormal
                End If

            Loop

        Else
            ' MsgBox "Back-up complete !!"
138         MousePointer = vbNormal
        End If

140     Err.Clear

        Exit Sub

handler:

142     Select Case Err.Number

            Case 70
144             MsgBox "Error No. > " & _
                    Err.Number & " / " & _
                    Err.Description

146             Resume Next

148         Case 75

150             Resume Next

152         Case Else
154             MsgBox "Error No. > " & _
                    Err.Number & " / " & _
                    Err.Description
        End Select

        '<EhFooter>
        Exit Sub

BackuP_Err:
        ErrReport Err.Description, _
            "LendingClientV2.frmBackupDB.BackuP", _
            Erl

        Resume Next

        '</EhFooter>

End Sub

Private Sub Form_Load()

        '<EhHeader>
        On Error GoTo Form_Load_Err

        '</EhHeader>

100     Timer1.Interval = CLng(1000) * 60  ' 5 minutes

        '<EhFooter>
        Exit Sub

Form_Load_Err:
        ErrReport Err.Description, _
            "LendingJajavi3.frmBackupDB.Form_Load", _
            Erl

        Resume Next

        '</EhFooter>

End Sub

Private Sub Timer1_Timer()

    '<EhHeader>
    On Error Resume Next

    '</EhHeader>
    Static lngMinutes As Long

    Print Timer1.Interval
    lngMinutes = lngMinutes + 1
    Print lngMinutes

    If lngMinutes = 120 Then ' replace 5 with desired interval
        lngMinutes = 0
        ' code runs every 5 minutes here
        BACKUP
        lngMinutes = 0
    End If

End Sub
