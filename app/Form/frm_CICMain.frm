VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "MSCOMCTL.OCX"
Begin VB.Form frmCICMain 
   BackColor       =   &H80000010&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Monthly CIC Report Generator"
   ClientHeight    =   8925
   ClientLeft      =   1860
   ClientTop       =   2055
   ClientWidth     =   7275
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
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8925
   ScaleWidth      =   7275
   Begin VB.CheckBox chkWithField 
      BackColor       =   &H0080FF80&
      Caption         =   "With Field Names  (for easier checking)"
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
      Left            =   960
      TabIndex        =   5
      Top             =   6240
      Width           =   5355
   End
   Begin VB.Timer Timer1 
      Left            =   5520
      Top             =   6675
   End
   Begin MSComctlLib.ProgressBar ProgressBar1 
      Height          =   645
      Left            =   1020
      TabIndex        =   3
      Top             =   6840
      Width           =   5235
      _ExtentX        =   9234
      _ExtentY        =   1138
      _Version        =   393216
      Appearance      =   1
   End
   Begin VB.CommandButton cmdGenerateCIC 
      Caption         =   "Generate CIC Report"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1215
      Left            =   352
      TabIndex        =   1
      Top             =   7560
      Width           =   6570
   End
   Begin MSComCtl2.MonthView MonthView1 
      Height          =   5370
      Left            =   292
      TabIndex        =   0
      Top             =   720
      Width           =   6690
      _ExtentX        =   11800
      _ExtentY        =   9472
      _Version        =   393216
      ForeColor       =   -2147483630
      BackColor       =   -2147483632
      Appearance      =   1
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   20.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      StartOfWeek     =   140640257
      CurrentDate     =   45548
   End
   Begin VB.Label lblElapsedTime 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "lblElapsedTime"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   1575
      TabIndex        =   4
      Top             =   10035
      Width           =   2355
   End
   Begin VB.Label lblMonthlyCIC 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Monthly CIC Report Generator"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   1252
      TabIndex        =   2
      Top             =   120
      Width           =   4770
   End
End
Attribute VB_Name = "frmCICMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
    ' Constants for file paths and database connection
    Const DB_PATH As String = "\\serverpc\lendingv2Melan\DB\jcashdb.mdb"
    Const DB_PASSWORD As String = "kim123"
    Const SCHEMA_FILE_NAME As String = "Schema.ini"
    Const CSV_FILE_NAME As String = "PF022730_CSDF_YYMMDDMILITARYTIME.xls"
    Const SelectAllYesNo As Boolean = 1
    Dim CountCIGoodActive As Integer
    Dim countFullPaidLoans As Integer
    Dim countID As Integer
    Dim strSQL1Customer As String
    Dim strSQL1CI As String
    Dim startTime As Single


Private Sub Form_Load()
    ' Initialize the Timer
    Timer1.Interval = 1000 ' 1 second
    Timer1.Enabled = False
End Sub

Private Sub Timer1_Timer()
    ' Update the elapsed time label
    lblElapsedTime.Caption = "Elapsed Time: " & Format(Timer - startTime, "0.00") & " seconds"
End Sub

Private Sub useLoop2()

    Dim DBConn     As Object

    Dim rs         As Object

    Dim FileSystem As Object

    Dim SchemaFile As Object

    Dim CSVFile    As Object

    Dim SchemaPath As String

    Dim CSVPath    As String

    Dim i          As Integer

    Dim lastDay    As Date

    Dim firstday   As Date

    On Error GoTo ErrorHandler ' Set up error handling

    ' Change the mouse pointer to an hourglass
    Screen.MousePointer = vbHourglass
    ' Initialize the ProgressBar
    ProgressBar1.Min = 0
    ProgressBar1.Max = 100
    ProgressBar1.Value = 10
    ' Capture the start time
    startTime = Timer
    ' Start the Timer
    Timer1.Enabled = True

    
    Dim CurrentDateTime As String
    Dim FormattedDateTime As String

    ' Get current date and time
    CurrentDateTime = Now()

    ' Format as YYMMDD military time
    FormattedDateTime = Format(CurrentDateTime, "yymmdd") & Format(CurrentDateTime, "hhmm")

    ' Construct full file name
    CSVPath = App.Path & "\PF022730_CSDF_" & FormattedDateTime & ".txt"

    ' Create FileSystemObject
    Set FileSystem = CreateObject("Scripting.FileSystemObject")
    ' Define paths
    SchemaPath = App.Path & "\" & SCHEMA_FILE_NAME
    'CSVPath = App.Path & "\" & CSV_FILE_NAME
    ' Create Schema.ini file
    CreateSchemaFile FileSystem, SchemaPath

    ' Delete existing CSV file if it exists
    If FileSystem.FileExists(CSVPath) Then
        FileSystem.DeleteFile CSVPath
    End If

    ' Open database connection
    Set DBConn = CreateObject("ADODB.Connection")
    DBConn.Open "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & DB_PATH & ";Jet OLEDB:Database Password=" & DB_PASSWORD
    ' Create CSV file
    Set CSVFile = FileSystem.CreateTextFile(CSVPath, True)
    ' Set date range
    lastDay = Format(DateSerial(Year(MonthView1.Value), Month(MonthView1.Value) + 1, 0), "MM/DD/YYYY")
    firstday = Format(DateSerial(Year(MonthView1.Value), Month(MonthView1.Value), 1), "MM/DD/YYYY")
    ' Write header record
    WriteHeader CSVFile, lastDay
    ' Write customer data Active loan
    WriteCustomerData4 CSVFile, DBConn, lastDay, firstday
    ' Update the progress bar
    ProgressBar1.Value = 20

    DoEvents
    ' Write customer data Fully Paid loan
    'WriteCustomerDataFullyPaid CSVFile, DBConn, lastDay, firstday
    ' Write Active or good loans data
    WriteGoodLoansData9 CSVFile, DBConn, lastDay, firstday
    ' Update the progress bar
    ProgressBar1.Value = 50

    DoEvents
    ' Write full paid loans data
    WriteFullPaidLoansData1 CSVFile, DBConn, firstday, lastDay
    'WriteNegativeEvent CSVFile, DBConn, firstday, lastDay
    ' Update the progress bar
    ProgressBar1.Value = 80

    DoEvents
    ' Write footer record
    WriteFooter CSVFile, lastDay
    ' Open the CSV file in Notepad
    CreateObject("WScript.Shell").Run "notepad.exe " & CSVPath
    ' Update the progress bar
    ProgressBar1.Value = 100

    DoEvents
    ' Stop the Timer
    Timer1.Enabled = False
    ' Restore the mouse pointer to default
    Screen.MousePointer = vbDefault
Cleanup:

    ' Close objects and clean up
    If Not rs Is Nothing Then rs.Close
    If Not CSVFile Is Nothing Then CSVFile.Close
    If Not DBConn Is Nothing Then DBConn.Close
    Set rs = Nothing
    Set DBConn = Nothing
    Set FileSystem = Nothing
    Set SchemaFile = Nothing
    Set CSVFile = Nothing

    Exit Sub

ErrorHandler:
    MsgBox "An error occurred: " & Err.Description, vbExclamation

    Resume Cleanup

End Sub




'Private Sub useLoop1()
'
'    Dim DBConn As Object
'    Dim rs As Object
'    Dim FileSystem As Object
'    Dim SchemaFile As Object
'    Dim CSVFile As Object
'    Dim SchemaPath As String
'    Dim CSVPath As String
'    Dim i As Integer
'    Dim lastDay As Date
'    Dim firstday As Date
'
'    On Error GoTo ErrorHandler ' Set up error handling
'
'    ' Change the mouse pointer to an hourglass
'    Screen.MousePointer = vbHourglass
'
'    ' Initialize the ProgressBar
'    ProgressBar1.Min = 0
'    ProgressBar1.Max = 100
'    ProgressBar1.Value = 0
'
'    ' Create FileSystemObject
'    Set FileSystem = CreateObject("Scripting.FileSystemObject")
'
'    ' Define paths
'    SchemaPath = App.Path & "\" & SCHEMA_FILE_NAME
'    CSVPath = App.Path & "\" & CSV_FILE_NAME
'
'    ' Create Schema.ini file
'    CreateSchemaFile FileSystem, SchemaPath
'
'    ' Delete existing CSV file if it exists
'    If FileSystem.FileExists(CSVPath) Then
'        FileSystem.DeleteFile CSVPath
'    End If
'
'    ' Open database connection
'    Set DBConn = CreateObject("ADODB.Connection")
'    DBConn.Open "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & DB_PATH & ";Jet OLEDB:Database Password=" & DB_PASSWORD
'
'    ' Create CSV file
'    Set CSVFile = FileSystem.CreateTextFile(CSVPath, True)
'
'    ' Set date range
'    lastDay = Format(DateSerial(Year(MonthView1.Value), Month(MonthView1.Value) + 1, 0), "MM/DD/YYYY")
'    firstday = Format(DateSerial(Year(MonthView1.Value), Month(MonthView1.Value), 1), "MM/DD/YYYY")
'
'    ' Write header record
'    WriteHeader CSVFile, lastDay
'
'    ' Write customer data Active loan
'    WriteCustomerData4 CSVFile, DBConn, lastDay, firstday
'
'    ' Update the progress bar
'    ProgressBar1.Value = 20
'    DoEvents
'
'    ' Write customer data Fully Paid loan
'    'WriteCustomerDataFullyPaid CSVFile, DBConn, lastDay, firstday
'
'    ' Write Active or good loans data
'    WriteGoodLoansData9 CSVFile, DBConn, lastDay, firstday
'
'    ' Update the progress bar
'    ProgressBar1.Value = 50
'    DoEvents
'
'    ' Write full paid loans data
'    WriteFullPaidLoansData1 CSVFile, DBConn, firstday, lastDay
'
'    'WriteNegativeEvent CSVFile, DBConn, firstday, lastDay
'
'    ' Update the progress bar
'    ProgressBar1.Value = 80
'    DoEvents
'
'    ' Write footer record
'    WriteFooter CSVFile, lastDay
'
'    ' Open the CSV file in Notepad
'    CreateObject("WScript.Shell").Run "notepad.exe " & CSVPath
'
'    ' Update the progress bar
'    ProgressBar1.Value = 100
'    DoEvents
'
'    ' Restore the mouse pointer to default
'    Screen.MousePointer = vbDefault
'
'Cleanup:
'    ' Close objects and clean up
'    If Not rs Is Nothing Then rs.Close
'    If Not CSVFile Is Nothing Then CSVFile.Close
'    If Not DBConn Is Nothing Then DBConn.Close
'    Set rs = Nothing
'    Set DBConn = Nothing
'    Set FileSystem = Nothing
'    Set SchemaFile = Nothing
'    Set CSVFile = Nothing
'    Exit Sub
'
'ErrorHandler:
'    MsgBox "An error occurred: " & Err.Description, vbExclamation
'    Resume Cleanup
'End Sub


'Private Sub useLoop()
'
'    Dim DBConn As Object
'    Dim rs As Object
'    Dim FileSystem As Object
'    Dim SchemaFile As Object
'    Dim CSVFile As Object
'    Dim SchemaPath As String
'    Dim CSVPath As String
'    Dim i As Integer
'    Dim lastDay As Date
'    Dim firstday As Date
'
'
'    On Error GoTo ErrorHandler ' Set up error handling
'
'    ' Create FileSystemObject
'    Set FileSystem = CreateObject("Scripting.FileSystemObject")
'
'    ' Define paths
'    SchemaPath = App.Path & "\" & SCHEMA_FILE_NAME
'    CSVPath = App.Path & "\" & CSV_FILE_NAME
'
'    ' Create Schema.ini file
'    CreateSchemaFile FileSystem, SchemaPath
'
'    ' Delete existing CSV file if it exists
'    If FileSystem.FileExists(CSVPath) Then
'        FileSystem.DeleteFile CSVPath
'    End If
'
'    ' Open database connection
'    Set DBConn = CreateObject("ADODB.Connection")
'    DBConn.Open "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & DB_PATH & ";Jet OLEDB:Database Password=" & DB_PASSWORD
'
'    ' Create CSV file
'    Set CSVFile = FileSystem.CreateTextFile(CSVPath, True)
'
'    ' Set date range
'    lastDay = Format(DateSerial(Year(MonthView1.Value), Month(MonthView1.Value) + 1, 0), "MM/DD/YYYY")
'    firstday = Format(DateSerial(Year(MonthView1.Value), Month(MonthView1.Value), 1), "MM/DD/YYYY")
'
'    ' Write header record
'    WriteHeader CSVFile, lastDay
'
'    ' Write customer data Active loan
'    WriteCustomerData4 CSVFile, DBConn, lastDay, firstday
'
'    ' Write customer data Fully Paid loan
'    'WriteCustomerDataFullyPaid CSVFile, DBConn, lastDay, firstday
'
'    ' Write Active or good loans data
'    WriteGoodLoansData9 CSVFile, DBConn, lastDay, firstday
'
'    ' Write full paid loans data
'    WriteFullPaidLoansData1 CSVFile, DBConn, firstday, lastDay
'
'    'WriteNegativeEvent CSVFile, DBConn, firstday, lastDay
'
'
'    ' Write footer record
'    WriteFooter CSVFile, lastDay
'
'    ' Open the CSV file in Notepad
'    CreateObject("WScript.Shell").Run "notepad.exe " & CSVPath
'
'
'
''MsgBox ("FINISH PROCESSING AND GENERATING CIC REPORT")
'
'Cleanup:
'    ' Close objects and clean up
'    If Not rs Is Nothing Then rs.Close
'    If Not CSVFile Is Nothing Then CSVFile.Close
'    If Not DBConn Is Nothing Then DBConn.Close
'    Set rs = Nothing
'    Set DBConn = Nothing
'    Set FileSystem = Nothing
'    Set SchemaFile = Nothing
'    Set CSVFile = Nothing
'    Exit Sub
'
'ErrorHandler:
'    MsgBox "An error occurred: " & Err.Description, vbExclamation
'    Resume Cleanup
'End Sub

Private Sub CreateSchemaFile(FileSystem As Object, SchemaPath As String)
    Dim SchemaFile As Object
    Set SchemaFile = FileSystem.CreateTextFile(SchemaPath, True)
    With SchemaFile
        .WriteLine "[Export1.csv]"
        .WriteLine "Format=Delimited(|)"
        .WriteLine "ColNameHeader=True"
        .Close
    End With
End Sub

Private Sub WriteHeader(CSVFile As Object, lastDay As Date)
    CSVFile.Write "HD|PF022730|" & Format(lastDay, "ddmmyyyy") & "|1.0|1|" & Format(lastDay, "MMMM YYYY") & " Report"
    CSVFile.WriteLine
End Sub

Private Sub WriteCustomerData4(CSVFile As Object, DBConn As Object, lastDay As Date, firstday As Date)

    Dim rs As Object
    Set rs = CreateObject("ADODB.Recordset")
    ' Open the recordset with the corrected SQL query
    
    Dim strSQL2 As String
    
    strSQL1Customer = "SELECT DISTINCT " & _
         "'ID|' & 'PF022730|' AS ID, " & _
         "Format(#" & Format(lastDay, "mm/dd/yyyy") & "#, 'ddmmyyyy') AS DateReportMonth, " & _
         "c.Code, '' AS Title , " & _
         "c.FirstName, c.Lastname, " & _
         "'' AS MiddleInitial, '||' AS Space2, " & _
         "IIf(c.Gender Is Null, '', Switch(c.Gender = 'Female', 'F', c.Gender = 'Male', 'M')) AS Gender1, " & _
         "Format(c.Birthday, 'ddmmyyyy') AS Birthday, '' AS PlaceBirth, " & _
         "'PH|PH|1' AS PHPCurrency, " & _
         "IIf(c.MaritalStatus Is Null, '', Switch(c.MaritalStatus = 'Widow','4', c.MaritalStatus = 'Single', '1', c.MaritalStatus = 'Married', '2', c.MaritalStatus = 'Divorced/Separated', '3')) AS CivilStatus, " & _
         "'||||||||||||MI ' AS sp3, TRIM(c.Address) , '|||||||1||AI', TRIM(c.Address) AS Address2, " & _
         "'||||||||' AS EmptyField, ID1Type, ID1Number, '|||' AS EmptyField1, ID2type, ID2Number, " & _
         "Format(c.ID2IssuedDate, 'ddmmyyyy') as ID2IssuedDate, IIf(IsNull(ID2type),' ','PH'), " & _
         "Format(c.ID2ExpiryDate, 'ddmmyyyy') as ID2ExpiryDate, ID2IssuedBy, '|||||||||||', IIf(Len(Trim(c.PhoneNumber)) = 0, '', '3') as PhoneType , IIf(IsNull(c.PhoneNumber), '', c.PhoneNumber) as PhoneNumber , " & _
         "'||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||' AS EndField "


'IIf(IsNull(c.IDDocument), '',c.IDDocument) as IDDocument
'IIf(Gender1 Is Null, '', IIf(Gender1 = 'F', 11, IIf(Gender1 = 'M', 10, ''))) AS Title

strSQL2 = " FROM (tblCustomer c INNER JOIN tblLoan l ON c.Code = l.Code) LEFT JOIN tblPayment p ON l.LoanID = p.LoanID " & _
         " WHERE c.MarkCICReporting = True  " & _
         " AND l.DateRelease < #" & Format(DateAdd("m", 1, firstday), "mm/dd/yyyy") & "# " & _
         " GROUP BY l.LoanID, c.Code, l.DateRelease, Total, l.Maturity, l.Principal, l.LoanPeriod, c.Birthday, c.FirstName, c.Lastname, c.MiddleInitial, c.Gender, c.MaritalStatus, c.Address, c.IDDocument, c.PhoneNumber, p.status,  ID1Type, ID1Number, ID2type,ID2Number,  ID2IssuedDate, ID2ExpiryDate, ID2IssuedBy" & _
         " HAVING (Total - SUM(IIf(p.Date <= #" & Format(lastDay, "mm/dd/yyyy") & "#, IIf(IsNull(p.PaymentsMade), 0, p.PaymentsMade), 0))) > 0 " & _
         " or p.status = 'Full Paid' "
'" AND p.Date BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "#" & _
'" AND p.Date BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "#" & _
'       strSQL2 = " FROM (tblCustomer c INNER JOIN tblLoan l ON c.Code = l.Code) INNER JOIN tblPayment p ON l.LoanID = p.LoanID " & _
'         " WHERE c.MarkCICReporting = True " & _
'         " AND l.DateRelease < #" & Format(DateAdd("m", 1, firstday), "mm/dd/yyyy") & "# " & _
'         " GROUP BY l.LoanID, c.Code, l.DateRelease, Total, l.Maturity , l.Principal, l.LoanPeriod , c.Birthday, c.FirstName, c.Lastname, c.MiddleInitial, c.Gender ,c.MaritalStatus, c.Address, c.IDDocument, c.PhoneNumber " & _
'         " HAVING (Total - SUM(IIf(p.Date <= #" & Format(lastDay, "mm/dd/yyyy") & "#, IIf(IsNull(p.PaymentsMade), 0, p.PaymentsMade), 0))) > 0"
'
         rs.Open strSQL1Customer & "" & strSQL2, DBConn, adOpenStatic, adLockReadOnly
         
         '"Switch(Nz(Gender1, '') = 'F', 11, Nz(Gender1, '') = 'M', 10, True, 0) AS Title, " & _

         
         'Old filter with Full paid and date releease filtering
         '"WHERE (l.Status = 'Good' OR l.Status = 'Full Paid') AND c.MarkCICReporting = " & IIf(SelectAllYesNo, "True", "False") & _
         " AND l.DateRelease BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "#", _
         DBConn, adOpenStatic, adLockReadOnly
         
    countID = rs.RecordCount
     ' Write data rows to CSV with field names alongside their data
        If chkWithField.Value = 1 Then
            WriteFieldNamesAndData CSVFile, rs
        Else
            WriteDataRows CSVFile, rs, ""
        End If
'    'WriteDataRows CSVFile, rs, ""
'    WriteFieldNamesAndData CSVFile, rs
    rs.Close
    
End Sub

'Private Sub WriteCustomerDataFullyPaid(CSVFile As Object, _
'                                       DBConn As Object, _
'                                       lastDay As Date, _
'                                       firstday As Date)
'
'    Dim rs As Object
'
'    Set rs = CreateObject("ADODB.Recordset")
'
'    ' Open the recordset with the corrected SQL query
'    Dim strSQL2 As String
'
'    '    strSQL1Customer = "SELECT " & _
'    '         "'ID|' & 'PF022730|' AS ID, " & _
'    '         "Format(#" & Format(lastDay, "mm/dd/yyyy") & "#, 'ddmmyyyy') AS DateReportMonth, " & _
'    '         "IIf(Gender1 Is Null, '', IIf(Gender1 = 'F', 11, IIf(Gender1 = 'M', 10, ''))) AS Title , " & _
'    '         "c.Code, '', c.FirstName, c.Lastname, " & _
'    '         "IIf(IsNull(c.MiddleInitial), ' ', c.MiddleInitial) AS MiddleInitial, '||' AS Space2, " & _
'    '         "Switch(c.Gender = 'Female', 'F', c.Gender = 'Male', 'M') AS Gender1, " & _
'    '         "Format(c.Birthday, 'ddmmyyyy') AS Birthday, ' ' AS PlaceBirth, " & _
'    '         "'PH|PH|1' AS PHPCurrency, " & _
'    '         "Switch(c.MaritalStatus = 'Single', '1', c.MaritalStatus = 'Married', '2', c.MaritalStatus = 'Divorced/Separated', '3') AS CivilStatus, " & _
'    '         "'||SpouseFN||||||||||MI' AS Space1, c.Address, '|||||||1||AI', c.Address AS Address2, " & _
'    '         "'||||||||' AS EmptyField, IIf(IsNull(c.IDDocument), '',c.IDDocument) as IDDocument , IIf(IsNull(c.PhoneNumber), '', c.PhoneNumber) as PhoneNumber , " & _
'    '         "'||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||END' AS EndField "
'    strSQL2 = _
'        " FROM (tblCustomer c INNER JOIN tblLoan l ON c.Code = l.Code) INNER JOIN tblPayment p ON l.LoanID = p.LoanID " _
'        & _
'        " WHERE c.MarkCICReporting = True AND p.status = 'Full Paid'" _
'        & " AND p.Date BETWEEN #" & Format( _
'        firstday, "yyyy-mm-dd") & "# AND #" & _
'        Format(lastDay, "yyyy-mm-dd") & "#" & _
'        " GROUP BY l.LoanID, c.Code, l.DateRelease, Total, l.Maturity , l.Principal, l.LoanPeriod , c.Birthday, c.FirstName, c.Lastname, c.MiddleInitial, c.Gender ,c.MaritalStatus, c.Address, c.IDDocument, c.PhoneNumber "
'    rs.Open strSQL1Customer & "" & strSQL2, _
'        DBConn, adOpenStatic, adLockReadOnly
'    '"Switch(Nz(Gender1, '') = 'F', 11, Nz(Gender1, '') = 'M', 10, True, 0) AS Title, " & _
'    'Old filter with Full paid and date releease filtering
'    '"WHERE (l.Status = 'Good' OR l.Status = 'Full Paid') AND c.MarkCICReporting = " & IIf(SelectAllYesNo, "True", "False") & _
'     " AND l.DateRelease BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "#", _
'     DBConn, adOpenStatic, adLockReadOnly
'    countID = rs.RecordCount
'    'WriteDataRows CSVFile, rs, ""
'    WriteFieldNamesAndData CSVFile, rs
'    rs.Close
'End Sub






Private Sub WriteNegativeEvent(CSVFile As Object, DBConn As Object, lastDay As Date, firstday As Date)
    Dim rs As Object
    Set rs = CreateObject("ADODB.Recordset")

    ' Construct the SQL query
    Dim strSQL As String
   strSQL = "SELECT c.Code, '|B' as Role, l.LoanID, '22' as ContractType, " & _
    "Switch(l.status = 'Good', 'AC', l.status = 'Full Paid', 'CL') AS ContractPhase, " & _
    "Switch(l.Pastdue = true, 'PD', l.Pastdue = false, '') AS ContractStatus, " & _
    "'PHP|PHP', FORMAT(l.DateRelease, 'ddmmyyyy') as ContractStartDate, FORMAT(l.DateRelease, 'ddmmyyyy') as ContractRequestDate, " & _
    "SUM(IIf(p.Date BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "#, IIf(IsNull(p.PaymentsMade), 0, p.PaymentsMade), 0)) AS TotalPaymentThisMonth, " & _
    "FORMAT(l.LoanDate, 'ddmmyyyy') AS LoanDate, " & _
    "FORMAT(l.Maturity, 'ddmmyyyy') AS Maturity, " & _
    "l.Principal " & _
    "FROM (tblCustomer c " & _
    "LEFT JOIN tblLoan l ON c.Code = l.Code) " & _
    "LEFT JOIN tblPayment p ON l.LoanID = p.LoanID " & _
    "WHERE (l.pastdue = true) AND l.Status = 'Good' AND c.MarkCICReporting = " & IIf(SelectAllYesNo, "True", "False") & " " & _
    "GROUP BY c.Code, l.Status, l.LoanID, l.Principal, l.Pastdue,   " & _
    "l.LoanDate, l.Maturity, l.DateRelease"

    ' Open the recordset
    rs.Open strSQL, DBConn, adOpenForwardOnly, adLockReadOnly

    ' Write data rows to CSV
    WriteDataRows CSVFile, rs, "NE|PF022730||" & Format(lastDay, "ddmmyyyy") & "|"
    ' Clean up
    rs.Close
    Set rs = Nothing
End Sub







'    strSQL = "SELECT l.DateRelease, c.Code, 'B' AS Role, l.LoanID, '22' AS ContractType, " & _
'         " 'AC' AS ContractPhase,  'PHP|PHP' AS Currency1, " & _
'         "FORMAT(l.DateRelease, 'ddmmyyyy') AS ContractStartDate, " & _
'         "'|' AS ContractRequestDate, " & _
'         "FORMAT(l.Maturity, 'ddmmyyyy') AS ContractEndPlannedDate, " & _
'         "'|' AS ContractEndActualDate, " & _
'"FORMAT(MAX(IIf(p.Date BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "#, p.Date, NULL)), 'ddmmyyyy') AS LastPaymentDate, " & _
'"'||' AS space1, l.Principal, l.LoanPeriod, 'NA|23|D|CAS' AS CAS, " & _
'"Int((l.Total / l.LoanPeriod) * 30) AS MonthlyPaymentAmount, " & _
'"FORMAT(MIN(IIf(p.Date BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "#, p.Date, NULL)), 'ddmmyyyy') AS FirstPaymentDate, " & _
'"SUM(IIf(p.Date BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "#, IIf(IsNull(p.PaymentsMade), 0, p.PaymentsMade), 0)) AS LastPaymentAmount," & _
'"(SELECT SUM(IIf(p2.PaymentsMade IS NULL OR p2.PaymentsMade = 0 , 0 , p2.PaymentsMade)) FROM tblPayment p2 WHERE p2.LoanID = l.LoanID AND p2.Date <= (SELECT MAX(p3.Date) FROM tblPayment p3 WHERE p3.LoanID = l.LoanID AND p3.Date BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "#)) AS SumPaymentAmountUntilLast," & _
'"(SELECT COUNT(IIf(p2.PaymentsMade IS NULL OR p2.PaymentsMade = 0 , 0 , p2.PaymentsMade)) FROM tblPayment p2 WHERE p2.LoanID = l.LoanID AND p2.Date <= (SELECT MAX(p3.Date) FROM tblPayment p3 WHERE p3.LoanID = l.LoanID AND p3.Date BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "#)) AS cOUNTPaymentAmountUntilLast," & _
'"(Total - SUM(IIf(p.Date <= #" & Format(lastDay, "mm/dd/yyyy") & "# , IIf(IsNull(p.PaymentsMade), 0 , p.PaymentsMade), 0))) AS RunningBalance," & _
'"IIF(SUM(IIf(p.Date BETWEEN #" & Format(firstday, "mm/dd/yyyy") & "# AND #" & Format(lastDay, "mm/dd/yyyy") & "# AND l.Pastdue = true , 1 , 0)) > 0 , CStr(OutstandingPayments) + '| ' + CStr(OutstandingBalance), '') AS OverduePaymentNumberANDOverduePaymentsAmount , " & _
'    "IIf(FORMAT(MAX(Date), 'ddmmyyyy') > FORMAT(l.Maturity, 'ddmmyyyy') , 'PD', 'Not PD') AS LoanStatus" & _
'      " FROM (tblCustomer c INNER JOIN tblLoan l ON c.Code = l.Code) INNER JOIN tblPayment p ON l.LoanID = p.LoanID " & _
'         " WHERE c.MarkCICReporting = True " & _
'         " AND l.DateRelease <= #" & Format(DateAdd("m", 1, firstday), "mm/dd/yyyy") & "# " & _
'         " GROUP BY l.LoanID, c.Code, l.DateRelease, Total, l.Maturity , l.Principal, l.LoanPeriod " & _
'         " HAVING (Total - SUM(IIf(p.Date <= #" & Format(lastDay, "mm/dd/yyyy") & "#, IIf(IsNull(p.PaymentsMade), 0, p.PaymentsMade), 0))) > 0"

  '       "SUM(IIf(p.Date <= #" & Format(lastDay, "mm/dd/yyyy") & "#, IIf(IsNull(p.PaymentsMade), 0, p.PaymentsMade), 0) AS OutstandingPayments " & _

  'sELECT ALL GOOD FIRST SEPERATE THE FULLY PAID LOANS
' strSQL = "SELECT l.DateRelease, c.Code, 'B' AS Role, l.LoanID, '22' AS ContractType, " & _
'         "'AC' AS ContractPhase, 'PHP|PHP' AS Currency1, " & _
'         "FORMAT(l.DateRelease, 'ddmmyyyy') AS ContractStartDate, " & _
'         "'|' AS ContractRequestDate, " & _
'         "FORMAT(l.Maturity, 'ddmmyyyy') AS ContractEndPlannedDate, " & _
'         "'|' AS ContractEndActualDate, " & _
'         "FORMAT(MAX(IIf(p.Date BETWEEN #" & Format(firstday, "mm/dd/yyyy") & "# AND #" & Format(lastDay, "mm/dd/yyyy") & "#, p.Date, NULL)), 'ddmmyyyy') AS LastPaymentDate, " & _
'         "'||' AS space1, l.Principal, l.LoanPeriod, 'NA|23|D|CAS' AS CAS, " & _
'         "Int((l.Total / l.LoanPeriod) * 30) AS MonthlyPaymentAmount, " & _
'         "FORMAT(MIN(IIf(p.Date BETWEEN #" & Format(firstday, "mm/dd/yyyy") & "# AND #" & Format(lastDay, "mm/dd/yyyy") & "# , p.Date , NULL)), 'ddmmyyyy') AS FirstPaymentDate, " & _
'         "SUM(IIf(p.Date BETWEEN #" & Format(firstday, "mm/dd/yyyy") & "# AND #" & Format(lastDay, "mm/dd/yyyy") & "# , IIf(IsNull(p.PaymentsMade), 0 , p.PaymentsMade), 0)) AS LastPaymentAmount," & _
'         "(SELECT SUM(IIf(p2.PaymentsMade IS NULL OR p2.PaymentsMade = 0 , 0 , p2.PaymentsMade)) FROM tblPayment p2 WHERE p2.LoanID = l.LoanID AND p2.Date <= (SELECT MAX(p3.Date) FROM tblPayment p3 WHERE p3.LoanID = l.LoanID AND p3.Date BETWEEN #" & Format(firstday, "mm/dd/yyyy") & "# AND #" & Format(lastDay, "mm/dd/yyyy") & "#)) AS SumPaymentAmountUntilLast," & _
'         "(SELECT COUNT(IIf(p2.PaymentsMade IS NULL OR p2.PaymentsMade = 0 , 0 , p2.PaymentsMade)) FROM tblPayment p2 WHERE p2.LoanID = l.LoanID AND p2.Date <= (SELECT MAX(p3.Date) FROM tblPayment p3 WHERE p3.LoanID = l.LoanID AND p3.Date BETWEEN #" & Format(firstday, "mm/dd/yyyy") & "# AND #" & Format(lastDay, "mm/dd/yyyy") & "#)) AS CountPaymentAmountUntilLast," & _
'         "(l.LoanPeriod - CountPaymentAmountUntilLast) AS OutstandingPayments," & _
'         "(l.Total - Int(SumPaymentAmountUntilLast)) AS OutstandingBalance," & _
'         "IIF(SUM(IIf(p.Date BETWEEN #" & Format(firstday, "mm/dd/yyyy") & "# AND #" & Format(lastDay, "mm/dd/yyyy") & "# AND l.Pastdue = true , 1 , 0)) > 0 , CStr(OutstandingPayments) + '| ' + CStr(OutstandingBalance), '') AS OverduePaymentNumberANDOverduePaymentsAmount, " & _
        ' "IIF(SUM(IIf(p.Date BETWEEN #" & Format(firstday, "mm/dd/yyyy") & "# AND #" & Format(lastDay, "mm/dd/yyyy") & "# AND l.Pastdue = true , 1 , 0)) > 0 , CStr(OutstandingPayments) + '| ' + CStr(OutstandingBalance), '') AS OverduePaymentNumberANDOverduePaymentsAmount , " & _
'         "SUM(IIf(p.Date <= #" & Format(lastDay, "mm/dd/yyyy") & "# , IIf(IsNull(p.PaymentsMade), 0 , p.PaymentsMade), 0)) AS TotalPayments," & _
'         "(Total - SUM(IIf(p.Date <= #" & Format(lastDay, "mm/dd/yyyy") & "# , IIf(IsNull(p.PaymentsMade), 0 , p.PaymentsMade), 0))) AS RunningBalance," & _
'         IIf("FORMAT(MAX(IIf(p.Date <= l.Maturity AND MAX(IIf(p.Date BETWEEN #" + Format(firstday,"mm/dd/yyyy") + "# AND #" + Format(lastDay,"mm/dd/yyyy") + "# , p.Date , NULL)), 'ddmmyyyy')) < l.Maturity", "'PD', 'Not PD') AS LoanStatus" & _
'         " FROM (tblCustomer c INNER JOIN tblLoan l ON c.Code = l.Code) INNER JOIN tblPayment p ON l.LoanID = p.LoanID" & _
'         " WHERE c.MarkCICReporting = True" & _
'         " AND l.DateRelease <= #" + Format(DateAdd("m", 1, firstday), "mm/dd/yyyy") + "#" & _
'         " GROUP BY l.LoanID , c.Code , l.DateRelease , L.Total , p.Newbalance , l.Maturity , l.Principal , l.LoanPeriod, l.Pastdue" & _
'         " HAVING (Total - SUM(IIf(p.Date <= #" & Format(lastDay,"mm/dd/yyyy") & "#, IIf(IsNull(p.PaymentsMade), 0, p.PaymentsMade), 0))) <> 0"
'        " HAVING (Total - SUM(IIf(p.Date <= #" & Format(lastDay,"mm/dd/yyyy") & "#, IIf(IsNull(p.PaymentsMade), 0, p.PaymentsMade), 0))) > 0"
  
'  strSQL = "SELECT l.DateRelease, c.Code, 'B' AS Role, l.LoanID, '22' AS ContractType, " & _
'         " 'AC' AS ContractPhase,  'PHP|PHP' AS Currency1, " & _
'         "FORMAT(l.DateRelease, 'ddmmyyyy') AS ContractStartDate, " & _
'         "'|' AS ContractRequestDate, " & _
'         "FORMAT(l.Maturity, 'ddmmyyyy') AS ContractEndPlannedDate, " & _
'         "'|' AS ContractEndActualDate, " & _
'"FORMAT(MAX(IIf(p.Date BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "#, p.Date, NULL)), 'ddmmyyyy') AS LastPaymentDate, " & _
'"'||' AS space1, l.Principal, l.LoanPeriod, 'NA|23|D|CAS' AS CAS, " & _
'"Int((l.Total / l.LoanPeriod) * 30) AS MonthlyPaymentAmount, " & _
'"FORMAT(MIN(IIf(p.Date BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "#, p.Date, NULL)), 'ddmmyyyy') AS FirstPaymentDate, " & _
'"SUM(IIf(p.Date BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "#, IIf(IsNull(p.PaymentsMade), 0, p.PaymentsMade), 0)) AS LastPaymentAmount," & _
'"(SELECT SUM(IIf(p2.PaymentsMade IS NULL OR p2.PaymentsMade = 0 , 0 , p2.PaymentsMade)) FROM tblPayment p2 WHERE p2.LoanID = l.LoanID AND p2.Date <= (SELECT MAX(p3.Date) FROM tblPayment p3 WHERE p3.LoanID = l.LoanID AND p3.Date BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "#)) AS SumPaymentAmountUntilLast," & _
'"(SELECT COUNT(IIf(p2.PaymentsMade IS NULL OR p2.PaymentsMade = 0 , 0 , p2.PaymentsMade)) FROM tblPayment p2 WHERE p2.LoanID = l.LoanID AND p2.Date <= (SELECT MAX(p3.Date) FROM tblPayment p3 WHERE p3.LoanID = l.LoanID AND p3.Date BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "#)) AS cOUNTPaymentAmountUntilLast," & _
'"(l.LoanPeriod - cOUNTPaymentAmountUntilLast) AS OutstandingPayments," & _
'"(l.Total - Int(SumPaymentAmountUntilLast)) AS OutstandingBalance," & _
'         "SUM(IIf(p.Date <= #" & Format(lastDay, "mm/dd/yyyy") & "#, IIf(IsNull(p.PaymentsMade), 0, p.PaymentsMade), 0)) AS TotalPayments, " & _
'         "(Total - SUM(IIf(p.Date <= #" & Format(lastDay, "mm/dd/yyyy") & "#, IIf(IsNull(p.PaymentsMade), 0, p.PaymentsMade), 0)) ) AS RunningBalance " & _
'         "FROM (tblCustomer c INNER JOIN tblLoan l ON c.Code = l.Code) " & _
'         "INNER JOIN tblPayment p ON l.LoanID = p.LoanID " & _
'         "WHERE c.MarkCICReporting = True " & _
'         "AND l.DateRelease <= #" & Format(DateAdd("m", 1, firstday), "mm/dd/yyyy") & "# " & _
'         "GROUP BY l.LoanID, c.Code, l.DateRelease, Total, l.Maturity , l.Principal, l.LoanPeriod " & _
'         "HAVING (Total - SUM(IIf(p.Date <= #" & Format(lastDay, "mm/dd/yyyy") & "#, IIf(IsNull(p.PaymentsMade), 0, p.PaymentsMade), 0))) > 0"
'

        '"Switch(p.Newbalance <> 0, 'AC', p.Newbalance = 0, 'CL') AS ContractPhase, " & _
         "Switch(SUM(IIf(p.Date BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "# AND l.Pastdue = true, 1, 0)) > 0, 'PD', " & _
         "SUM(IIf(p.Date BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "# AND l.Pastdue = false, 1, 0)) > 0, '') AS ContractStatus, " & _
         "'PHP|PHP' AS Currency1, " & _
         "FORMAT(l.DateRelease, 'ddmmyyyy') AS ContractStartDate, " & _
         "'|' AS ContractRequestDate, " & _
         "FORMAT(l.Maturity, 'ddmmyyyy') AS ContractEndPlannedDate, " & _
         "'|' AS ContractEndActualDate, " & _
         "FORMAT(MAX(IIf(p.Date BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "#, p.Date, NULL)), 'ddmmyyyy') AS LastPaymentDate, " & _
         "'||' AS space1, l.Principal, l.LoanPeriod, 'NA|23|D|CAS', " & _
         "l.Total, l.LoanPeriod, " & _
         "Int((l.Total / l.LoanPeriod) * 30) AS MonthlyPaymentAmount, " & _
         "FORMAT(MIN(IIf(p.Date BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "#, p.Date, NULL)), 'ddmmyyyy') AS FirstPaymentDate, " & _
         "COUNT(IIf(p.Date BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "#, IIf(IsNull(p.PaymentsMade), 0, p.PaymentsMade), NULL)) AS CountPaymentBasedOnDatePayment," & _
         "SUM(IIf(p.Date BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "#, IIf(IsNull(p.PaymentsMade), 0, p.PaymentsMade), 0)) AS LastPaymentAmount," & _
         "(SELECT SUM(IIf(p2.PaymentsMade IS NULL OR p2.PaymentsMade = 0 , 0 , p2.PaymentsMade)) FROM tblPayment p2 WHERE p2.LoanID = l.LoanID AND p2.Date <= (SELECT MAX(p3.Date) FROM tblPayment p3 WHERE p3.LoanID = l.LoanID AND p3.Date BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "#)) AS SumPaymentAmountUntilLast," & _
        "(SELECT COUNT(IIf(p2.PaymentsMade IS NULL OR p2.PaymentsMade = 0 , 0 , p2.PaymentsMade)) FROM tblPayment p2 WHERE p2.LoanID = l.LoanID AND p2.Date <= (SELECT MAX(p3.Date) FROM tblPayment p3 WHERE p3.LoanID = l.LoanID AND p3.Date BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "#)) AS cOUNTPaymentAmountUntilLast," & _
         "(l.LoanPeriod - cOUNTPaymentAmountUntilLast) AS OutstandingPayments," & _
         "(l.Total - Int(SumPaymentAmountUntilLast)) AS OutstandingBalance," & _
         "IIF(SUM(IIf(p.Date BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "# AND l.Pastdue = true , 1 , 0)) > 0 , CStr(OutstandingPayments) + '| ' + CStr(OutstandingBalance), '') AS OverduePaymentNumberANDOverduePaymentsAmount" & _



        '" WHERE (l.Status = 'Good' OR l.Status = 'Full Paid') AND p.NewBalance <> 0 AND c.MarkCICReporting = " & IIf(SelectAllYesNo, "True", "False") & _
         " AND p.Date BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "#" & _
        ' " AND P.DATE BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "#" & _


'  'Working
'  strSQL = "SELECT l.DateRelease, c.Code, 'B' AS Role, l.LoanID, '22' AS ContractType, " & _
'         "SUM(IIf(p.Date BETWEEN #" & Format(firstday, "mm/dd/yyyy") & "# AND #" & Format(lastDay, "mm/dd/yyyy") & "#, IIf(IsNull(p.PaymentsMade), 0, p.PaymentsMade), 0)) AS LastPaymentAmount, " & _
'         "SUM(IIf(p.Date <= #" & Format(lastDay, "mm/dd/yyyy") & "#, IIf(IsNull(p.PaymentsMade), 0, p.PaymentsMade), 0)) AS TotalPayments, " & _
'         "(Total - SUM(IIf(p.Date <= #" & Format(lastDay, "mm/dd/yyyy") & "#, IIf(IsNull(p.PaymentsMade), 0, p.PaymentsMade), 0)) ) AS RunningBalance " & _
'         "FROM (tblCustomer c INNER JOIN tblLoan l ON c.Code = l.Code) " & _
'         "INNER JOIN tblPayment p ON l.LoanID = p.LoanID " & _
'         "WHERE c.MarkCICReporting = True " & _
'         "AND l.DateRelease <= #" & Format(DateAdd("m", 1, firstday), "mm/dd/yyyy") & "# " & _
'         "AND l.DateRelease <= #" & Format(lastDay, "mm/dd/yyyy") & "# " & _
'         "GROUP BY l.LoanID, c.Code, l.DateRelease, Total " & _
'         "HAVING (Total - SUM(IIf(p.Date <= #" & Format(lastDay, "mm/dd/yyyy") & "#, IIf(IsNull(p.PaymentsMade), 0, p.PaymentsMade), 0))) <> 0"
         
Private Sub WriteGoodLoansData9(CSVFile As Object, DBConn As Object, lastDay As Date, firstday As Date)

 ' Change the mouse pointer to an hourglass
    Screen.MousePointer = vbHourglass
    
      ' Initialize the ProgressBar
    ProgressBar1.Min = 0
    ProgressBar1.Max = 100
    ProgressBar1.Value = 25
    
    Dim rs As Object
    Set rs = CreateObject("ADODB.Recordset")
'version 2 with back dating but still having issues
'focus on the current monthly cant do back dating
   
    ' Construct the SQL query
    Dim strSQL2 As String
  
DoEvents

            '"IIF(DATEDIFF(DAY,#" & Format(lastDay, "mm/dd/yyyy") & "# ,l.Maturity) <= 0,'0', IIF(DATEDIFF(DAY,#" & Format(lastDay, "mm/dd/yyyy") & "# ,l.Maturity) <= 30,'1', IIF(DATEDIFF(DAY,#" & Format(lastDay, "mm/dd/yyyy") & "# ,l.Maturity) <= 60,'2', IIF(DATEDIFF(DAY,#" & Format(lastDay, "mm/dd/yyyy") & "# ,l.Maturity) <= 90,'3', IIF(DATEDIFF(DAY,#" & Format(lastDay, "mm/dd/yyyy") & "# ,l.Maturity) <= 180,'4', IIF(DATEDIFF(DAY,#" & Format(lastDay, "mm/dd/yyyy") & "# ,l.Maturity) <= 365,'5','6')))))) as OverdueDays " & _


strSQL1CI = "SELECT c.Code, 'B' AS Role, l.LoanID, '22' AS ContractType, " & _
            "'AC' AS ContractPhase, " & _
            "IIf(#" & Format(lastDay, "mm/dd/yyyy") & "# > l.Maturity, 'PD', '') AS ContractStatus," & _
            "'PHP|PHP' AS Currency1, " & _
            "FORMAT(l.DateRelease, 'ddmmyyyy') AS ContractStartDate, " & _
            "' ' AS ContractRequestDate, " & _
            "FORMAT(l.Maturity, 'ddmmyyyy') AS ContractEndPlannedDate, " & _
            "' ' AS ContractEndActualDate, " & _
            "FORMAT(MAX(IIf(p.Date BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "#, p.Date, NULL)), 'ddmmyyyy') AS LastPaymentDate, " & _
            "'|' AS space1, l.Principal, l.LoanPeriod, 'NA|23|D|CAS' AS CAS, " & _
            "Int(int(l.Total / l.LoanPeriod + 0.999999999) * 30) AS MonthlyPaymentAmount, " & _
            "FORMAT(MIN(IIf(p.Date BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "#, p.Date, NULL)), 'ddmmyyyy') AS FirstPaymentDate, " & _
            "SUM(IIf(p.Date BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "#, IIf(IsNull(p.PaymentsMade), 0, p.PaymentsMade), 0)) AS LastPaymentAmount," & _
            "'|' AS SPACE3, (l.LoanPeriod - (SELECT COUNT(*) FROM tblPayment p2 WHERE  p2.LoanID = l.LoanID AND p2.Date >= (SELECT MIN(p3.Date) FROM tblPayment p3 WHERE p3.LoanID = p2.LoanID) AND p2.Date <= #" & Format(lastDay, "mm/dd/yyyy") & "#)) AS OutstandingPayments," & _
            "(Total - SUM(IIf(p.Date <= #" & Format(lastDay, "mm/dd/yyyy") & "# , IIf(IsNull(p.PaymentsMade), 0 , p.PaymentsMade), 0))) AS OutstandingBalance, " & _
            "IIF(ContractStatus = 'PD', CStr(OutstandingPayments) + '|' + CStr(OutstandingBalance), '0|0') AS Outstanding1 , " & _
            "IIF(ContractStatus = 'PD', IIF(DATEDIFF('d', l.Maturity, #" & Format(lastDay, "mm/dd/yyyy") & "#) <= 30, '1', IIF(DATEDIFF('d', l.Maturity, #" & Format(lastDay, "mm/dd/yyyy") & "#) <= 60, '2', IIF(DATEDIFF('d', l.Maturity, #" & Format(lastDay, "mm/dd/yyyy") & "#) <= 90, '3', IIF(DATEDIFF('d', l.Maturity, #" & Format(lastDay, "mm/dd/yyyy") & "#) <= 180, '4', IIF(DATEDIFF('d', l.Maturity, #" & Format(lastDay, "mm/dd/yyyy") & "#) <= 365, '5', '6'))))), '0') AS OVERDAYS, " & _
            "'||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||'" & _
            "FROM (tblCustomer c INNER JOIN tblLoan l ON c.Code = l.Code) INNER JOIN tblPayment p ON l.LoanID = p.LoanID "

' "'|' AS SPACE3, (l.LoanPeriod - (SELECT COUNT(*) FROM tblPayment p2 WHERE p2.status <> 'Reversed' AND p2.status <> 'Reversing'  AND p2.LoanID = l.LoanID AND p2.Date >= (SELECT MIN(p3.Date) FROM tblPayment p3 WHERE p3.LoanID = p2.LoanID) AND p2.Date <= #" & Format(lastDay, "mm/dd/yyyy") & "#)) AS OutstandingPayments," & _
'DATEDIFF('d',l.Maturity, #" & Format(lastDay, "mm/dd/yyyy") & "# ) as Difference ,
'"SWITCH((IIf(#" & Format(lastDay, "mm/dd/yyyy") & "# > l.Maturity,'PD','') = 'PD' AND DATEDIFF(DAY,#" & Format(lastDay, "mm/dd/yyyy") & "#, l.Maturity) <= 0), '0', (IIf(#" & Format(lastDay, "mm/dd/yyyy") & "# > l.Maturity,'PD','') = 'PD' AND DATEDIFF(DAY,#" & Format(lastDay, "mm/dd/yyyy") & "#, l.Maturity) <= 30), '1', (IIf(#" & Format(lastDay, "mm/dd/yyyy") & "# > l.Maturity,'PD','') = 'PD' AND DATEDIFF(DAY,#" & Format(lastDay, "mm/dd/yyyy") & "#, l.Maturity) <= 60), '2', (IIf(#" & Format(lastDay, "mm/dd/yyyy") & "# > l.Maturity,'PD','') = 'PD' AND DATEDIFF(DAY,#" & Format(lastDay, "mm/dd/yyyy") & "#, l.Maturity) <= 90), '3', (IIf(#" & Format(lastDay, "mm/dd/yyyy") & "# > l.Maturity,'PD','') = 'PD' AND DATEDIFF(DAY,#" & Format(lastDay, "mm/dd/yyyy") & "#, l.Maturity) <= 180), '4', (IIf(#" & Format(lastDay, "mm/dd/yyyy") & "# > l.Maturity,'PD','') = 'PD' AND DATEDIFF(DAY,#" & Format(lastDay, "mm/dd/yyyy") & "#, l.Maturity) <= 365), '5', '6') " & _
'#" & Format(lastDay, "mm/dd/yyyy") & "#

'SWITCH((IIf(#" & Format(lastDay, "mm/dd/yyyy") & "# > l.Maturity,'PD','') = 'PD' AND DATEDIFF(DAY,#" & Format(lastDay, "mm/dd/yyyy") & "#, l.Maturity) <= 0), '0', (IIf(#" & Format(lastDay, "mm/dd/yyyy") & "# > l.Maturity,'PD','') = 'PD' AND DATEDIFF(DAY,#" & Format(lastDay, "mm/dd/yyyy") & "#, l.Maturity) <= 30), '1', (IIf(#" & Format(lastDay, "mm/dd/yyyy") & "# > l.Maturity,'PD','') = 'PD' AND DATEDIFF(DAY,#" & Format(lastDay, "mm/dd/yyyy") & "#, l.Maturity) <= 60), '2', (IIf(#" & Format(lastDay, "mm/dd/yyyy") & "# > l.Maturity,'PD','') = 'PD' AND DATEDIFF(DAY,#" & Format(lastDay, "mm/dd/yyyy") & "#, l.Maturity) <= 90), '3', (IIf(#" & Format(lastDay, "mm/dd/yyyy") & "# > l.Maturity,'PD','') = 'PD' AND DATEDIFF(DAY,#" & Format(lastDay, "mm/dd/yyyy") & "#, l.Maturity) <= 180), '4', (IIf(#" & Format(lastDay, "mm/dd/yyyy") & "# > l.Maturity,'PD','') = 'PD' AND DATEDIFF(DAY,#" & Format(lastDay, "mm/dd/yyyy") & "#, l.Maturity) <= 365), '5', '6')

' "IIF(ContractStatus = 'PD', IIF(DATEDIFF(DAY, LastDay, l.Maturity) <= 0, '0', IIF(DATEDIFF(DAY, LastDay, l.Maturity) <= 30, '1', IIF(DATEDIFF(DAY, LastDay, l.Maturity) <= 60, '2', IIF(DATEDIFF(DAY, LastDay, l.Maturity) <= 90, '3', IIF(DATEDIFF(DAY, LastDay, l.Maturity) <= 180, '4', IIF(DATEDIFF(DAY, LastDay, l.Maturity) <= 365, '5', '6')))))) , '0|0') " & _
'"IIF(DATEDIFF(DAY, LastDay, l.Maturity) <= 0, '0', IIF(DATEDIFF(DAY, LastDay, l.Maturity) <= 30, '1', IIF(DATEDIFF(DAY, LastDay, l.Maturity) <= 60, '2', IIF(DATEDIFF(DAY, LastDay, l.Maturity) <= 90, '3', IIF(DATEDIFF(DAY, LastDay, l.Maturity) <= 180, '4', IIF(DATEDIFF(DAY, LastDay, l.Maturity) <= 365, '5', '6'))))))" & _
'"IIF(ContractStatus = 'PD', CStr(OutstandingPayments) + '| ' + CStr(OutstandingBalance) +  , '0|0|0|||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||') AS OverduePaymentNumberANDOverduePaymentsAmount " & _
'"(SELECT COUNT(*) FROM tblPayment p2 WHERE p2.status <> 'Reversed' AND p2.status <> 'Reversing' AND p2.LoanID = l.LoanID AND p2.Date >= (SELECT MIN(p3.Date) FROM tblPayment p3 WHERE p3.LoanID = p2.LoanID) AND p2.Date <= #" & Format(lastDay, "mm/dd/yyyy") & "#) AS cOUNTPaymentAmountUntilLast," & _

         strSQL2 = " WHERE c.MarkCICReporting = True " & _
         " AND l.DateRelease < #" & Format(DateAdd("m", 1, firstday), "mm/dd/yyyy") & "# " & _
         " GROUP BY l.LoanID, c.Code, l.DateRelease, Total, l.Maturity , l.Principal, l.LoanPeriod " & _
         " HAVING (Total - SUM(IIf(p.Date <= #" & Format(lastDay, "mm/dd/yyyy") & "#, IIf(IsNull(p.PaymentsMade), 0, p.PaymentsMade), 0))) > 0 "


    ' Open the recordset
    'RS.Open strSQL, DBConn, adOpenForwardOnly, adLockReadOnly
    rs.Open strSQL1CI & strSQL2, DBConn, adOpenStatic, adLockReadOnly
     CountCIGoodActive = rs.RecordCount
    
        ' Write data rows to CSV with field names alongside their data
        If chkWithField.Value = 1 Then
            WriteFieldNamesAndData CSVFile, rs
        Else
            WriteDataRows CSVFile, rs, "CI|PF022730||" & Format(lastDay, "ddmmyyyy") & "|"
        End If
    'WriteFieldNamesAndData CSVFile, rs
    
    
    ' Clean up
    rs.Close
    Set rs = Nothing
    
      ' Restore the mouse pointer to default
    Screen.MousePointer = vbDefault
    
End Sub



'    strSQL1CI = "SELECT c.Code, 'B' AS Role, l.LoanID, '22' AS ContractType, " & _
'         " 'AC' AS ContractPhase,  'PHP|PHP' AS Currency1, " & _
'         "FORMAT(l.DateRelease, 'ddmmyyyy') AS ContractStartDate, " & _
'         "'|' AS ContractRequestDate, " & _
'         "FORMAT(l.Maturity, 'ddmmyyyy') AS ContractEndPlannedDate, " & _
'         "'|' AS ContractEndActualDate, " & _
'         "FORMAT(MAX(IIf(p.Date BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "#, p.Date, NULL)), 'ddmmyyyy') AS LastPaymentDate, " & _
'         "'||' AS space1, l.Principal, l.LoanPeriod, 'NA|23|D|CAS' AS CAS, " & _
'         "Int(int(l.Total / l.LoanPeriod + 0.999999999) * 30) AS MonthlyPaymentAmount, " & _
'         "FORMAT(MIN(IIf(p.Date BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "#, p.Date, NULL)), 'ddmmyyyy') AS FirstPaymentDate, " & _
'         "SUM(IIf(p.Date BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "#, IIf(IsNull(p.PaymentsMade), 0, p.PaymentsMade), 0)) AS LastPaymentAmount," & _
'         "COUNT(IIf(p.Date >= (SELECT MIN(p2.Date) FROM tblPayment p2 WHERE p2.LoanID = p.LoanID) AND p.Date <= #" & Format(lastDay, "mm/dd/yyyy") & "#, IIf(Not IsNull(p.PaymentsMade), 1, Null), Null)) AS cOUNTPaymentAmountUntilLast, " & _
'         "COUNT(IIf(p.Date >= #" & Format(lastDay, "mm/dd/yyyy") & "#, IIf(IsNull(p.PaymentsMade), 0, p.PaymentsMade), 0)) AS cOUNTaLLpAYMENTS, " & _
'         "(l.LoanPeriod - cOUNTPaymentAmountUntilLast) AS OutstandingPayments," & _
'         "(Total - SUM(IIf(p.Date <= #" & Format(lastDay, "mm/dd/yyyy") & "# , IIf(IsNull(p.PaymentsMade), 0 , p.PaymentsMade), 0))) AS OutstandingBalance," & _
'         " IIf(#" & Format(lastDay, "mm/dd/yyyy") & "#  > l.Maturity, 'PD', 'Not PD') AS LoanStatus " & _
'         " FROM (tblCustomer c INNER JOIN tblLoan l ON c.Code = l.Code) INNER JOIN tblPayment p ON l.LoanID = p.LoanID "
'
'SumPaymentAmountUntilLast
'"(SELECT SUM(IIf(p2.PaymentsMade IS NULL OR p2.PaymentsMade = 0 , 0 , p2.PaymentsMade)) FROM tblPayment p2 WHERE p2.LoanID = l.LoanID AND p2.Date <= (SELECT MAX(p3.Date) FROM tblPayment p3 WHERE p3.LoanID = l.LoanID AND p3.Date BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "#)) AS SumPaymentAmountUntilLast," & _
'TotalPayments
'"SUM(IIf(p.Date <= #" & Format(lastDay, "mm/dd/yyyy") & "#, IIf(IsNull(p.PaymentsMade), 0, p.PaymentsMade), 0)) AS TotalPayments, " & _
'MAXCDatePaymentAmountUntilLast
'"MAX(IIf(p.Date >= (SELECT MIN(p2.Date) FROM tblPayment p2 WHERE p2.LoanID = p.LoanID) AND p.Date <= #" & Format(lastDay, "mm/dd/yyyy") & "#, p.Date, Null)) AS MAXCDatePaymentAmountUntilLast , " & _

  














Private Sub WriteFieldNamesAndData(CSVFile As Object, rs As Object)
    Dim i As Integer

    Do While Not rs.EOF
        Dim dataRow As String
        dataRow = ""  ' Initialize the row for each record

        For i = 0 To rs.Fields.Count - 1
            If IsNull(rs.Fields(i).Value) Then
                dataRow = dataRow & rs.Fields(i).Name & ": <null>, "
            Else
                dataRow = dataRow & rs.Fields(i).Name & ": " & rs.Fields(i).Value & "| "
            End If
            DoEvents
        Next i

        ' Remove the trailing comma and space and write to CSV
        If Len(dataRow) > 0 Then
            dataRow = Left(dataRow, Len(dataRow) - 2)  ' Remove trailing comma and space
            CSVFile.WriteLine dataRow  ' Write data row to CSV file
        End If
        
        rs.MoveNext  ' Move to the next record
        DoEvents
    Loop
End Sub








  
   'Working but ilogical filter
  '       strSQL = "SELECT 'XXXXXX' AS PAIDDDDDDDDDD, l.DateRelease, c.Code, 'B' AS Role, l.LoanID, '22' AS ContractType, " & _
         "'AC' AS ContractPhase, 'PHP|PHP' AS Currency1, " & _
         "FORMAT(l.DateRelease, 'ddmmyyyy') AS ContractStartDate, " & _
         "'|' AS ContractRequestDate, " & _
         "FORMAT(l.Maturity, 'ddmmyyyy') AS ContractEndPlannedDate, " & _
         "'|' AS ContractEndActualDate, " & _
         "FORMAT(MAX(IIf(p.Date BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "#, p.Date, NULL)), 'ddmmyyyy') AS LastPaymentDate, " & _
         "'||' AS space1, l.Principal, l.LoanPeriod, 'NA|23|D|CAS' AS CAS, " & _
         "Int((l.Total / l.LoanPeriod) * 30) AS MonthlyPaymentAmount, " & _
         "FORMAT(MIN(IIf(p.Date BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "# , p.Date , NULL)), 'ddmmyyyy') AS FirstPaymentDate, " & _
         "SUM(IIf(p.Date BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "# , IIf(IsNull(p.PaymentsMade), 0 , p.PaymentsMade), 0)) AS LastPaymentAmount," & _
         "(SELECT SUM(IIf(p2.PaymentsMade IS NULL OR p2.PaymentsMade = 0 , 0 , p2.PaymentsMade)) FROM tblPayment p2 WHERE p2.LoanID = l.LoanID AND p2.Date <= (SELECT MAX(p3.Date) FROM tblPayment p3 WHERE p3.LoanID = l.LoanID AND p3.Date BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "#)) AS SumPaymentAmountUntilLast," & _
         "(SELECT COUNT(IIf(p2.PaymentsMade IS NULL OR p2.PaymentsMade = 0 , 0 , p2.PaymentsMade)) FROM tblPayment p2 WHERE p2.LoanID = l.LoanID AND p2.Date <= (SELECT MAX(p3.Date) FROM tblPayment p3 WHERE p3.LoanID = l.LoanID AND p3.Date BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "#)) AS CountPaymentAmountUntilLast," & _
         "(l.LoanPeriod - CountPaymentAmountUntilLast) AS OutstandingPayments," & _
         "(l.Total - Int(SumPaymentAmountUntilLast)) AS OutstandingBalance," & _
         "SUM(IIf(p.Date <= #" & Format(lastDay, "mm/dd/yyyy") & "# , IIf(IsNull(p.PaymentsMade), 0 , p.PaymentsMade), 0)) AS TotalPayments," & _
         "(Total - SUM(IIf(p.Date <= #" & Format(lastDay, "mm/dd/yyyy") & "# , IIf(IsNull(p.PaymentsMade), 0 , p.PaymentsMade), 0))) AS RunningBalance," & _
         "IIf(FORMAT(MAX(p.Date), 'ddmmyyyy') < FORMAT(l.Maturity,'ddmmyyyy'), 'PD', 'Not PD') AS LoanStatus" & _
         " FROM (tblCustomer c INNER JOIN tblLoan l ON c.Code = l.Code) INNER JOIN tblPayment p ON l.LoanID = p.LoanID" & _
         " WHERE c.MarkCICReporting = True" & _
         " AND p.Date BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "#" & _
         " GROUP BY l.LoanID , c.Code , l.DateRelease , L.Total , p.Newbalance , l.Maturity , l.Principal , l.LoanPeriod, p.status" & _
         " HAVING (p.status) = 'Full Paid'"

  
  
  
  
  
'  strSQL = "SELECT 'xxxxxxxxxxxxxxxxxxxxxx' as X , p.Status, l.DateRelease, c.Code, 'B' AS Role, l.LoanID, '22' AS ContractType, " & _
'         "'AC' AS ContractPhase, 'PHP|PHP' AS Currency1, " & _
'         "FORMAT(l.DateRelease, 'ddmmyyyy') AS ContractStartDate, " & _
'         "'|' AS ContractRequestDate, " & _
'         "FORMAT(l.Maturity, 'ddmmyyyy') AS ContractEndPlannedDate, " & _
'         "'|' AS ContractEndActualDate, " & _
'         "FORMAT(MAX(IIf(p.Date BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "#, p.Date, NULL)), 'ddmmyyyy') AS LastPaymentDate, " & _
'         "'||' AS space1, l.Principal, l.LoanPeriod, 'NA|23|D|CAS' AS CAS, " & _
'         "Int((l.Total / l.LoanPeriod) * 30) AS MonthlyPaymentAmount, " & _
'         "FORMAT(MIN(IIf(p.Date BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "# , p.Date , NULL)), 'ddmmyyyy') AS FirstPaymentDate, " & _
'         "SUM(IIf(p.Date BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "# , IIf(IsNull(p.PaymentsMade), 0 , p.PaymentsMade), 0)) AS LastPaymentAmount," & _
'         "(SELECT SUM(IIf(p2.PaymentsMade IS NULL OR p2.PaymentsMade = 0 , 0 , p2.PaymentsMade)) FROM tblPayment p2 WHERE p2.LoanID = l.LoanID AND p2.Date <= (SELECT MAX(p3.Date) FROM tblPayment p3 WHERE p3.LoanID = l.LoanID AND p3.Date BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "#)) AS SumPaymentAmountUntilLast," & _
'         "(SELECT COUNT(IIf(p2.PaymentsMade IS NULL OR p2.PaymentsMade = 0 , 0 , p2.PaymentsMade)) FROM tblPayment p2 WHERE p2.LoanID = l.LoanID AND p2.Date <= (SELECT MAX(p3.Date) FROM tblPayment p3 WHERE p3.LoanID = l.LoanID AND p3.Date BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "#)) AS CountPaymentAmountUntilLast," & _
'         "(l.LoanPeriod - CountPaymentAmountUntilLast) AS OutstandingPayments," & _
'         "(l.Total - Int(SumPaymentAmountUntilLast)) AS OutstandingBalance," & _
'         "SUM(IIf(p.Date <= #" & Format(lastDay, "mm/dd/yyyy") & "# , IIf(IsNull(p.PaymentsMade), 0 , p.PaymentsMade), 0)) AS TotalPayments," & _
'         "(Total - SUM(IIf(p.Date <= #" & Format(lastDay, "mm/dd/yyyy") & "# , IIf(IsNull(p.PaymentsMade), 0 , p.PaymentsMade), 0))) AS RunningBalance," & _
'         "IIf(FORMAT(MAX(P.Date), 'ddmmyyyy') < FORMAT(l.Maturity, 'ddmmyyyy'), 'PD', 'Not PD') AS LoanStatus" & _
'         " FROM (tblCustomer c INNER JOIN tblLoan l ON c.Code = l.Code) INNER JOIN tblPayment p ON l.LoanID = p.LoanID" & _
'         " WHERE c.MarkCICReporting = 1 " & _
'                   " GROUP BY l.LoanID , c.Code , l.DateRelease , L.Total , p.Newbalance , l.Maturity , l.Principal , l.LoanPeriod, p.Status, p.date " & _
'        " HAVING p.date >  #" & Format(lastDay, "mm/dd/yyyy") & "#"
'         " HAVING (Total - SUM(IIf(p.Date <= #" + Format(firstday, "mm/dd/yyyy") + "# , IIf(IsNull(p.PaymentsMade), 0 , p.PaymentsMade), 0 )) ) < 0"
  
  '" AND p.Date >= #" + Format(DateAdd("m", 1, lastDay), "mm/dd/yyyy") + "#" & _

'    strSQL = "SELECT 'XXXXXX' as PAIDDDDDDDDDD, l.DateRelease, c.Code, 'B' AS Role, l.LoanID, '22' AS ContractType, " & _
'         " 'AC' AS ContractPhase,  'PHP|PHP' AS Currency1, " & _
'         "FORMAT(l.DateRelease, 'ddmmyyyy') AS ContractStartDate, " & _
'         "'|' AS ContractRequestDate, " & _
'         "FORMAT(l.Maturity, 'ddmmyyyy') AS ContractEndPlannedDate, " & _
'         "'|' AS ContractEndActualDate, " & _
'"FORMAT(MAX(IIf(p.Date BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "#, p.Date, NULL)), 'ddmmyyyy') AS LastPaymentDate, " & _
'"'||' AS space1, l.Principal, l.LoanPeriod, 'NA|23|D|CAS' AS CAS, " & _
'"Int((l.Total / l.LoanPeriod) * 30) AS MonthlyPaymentAmount, " & _
'"FORMAT(MIN(IIf(p.Date BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "#, p.Date, NULL)), 'ddmmyyyy') AS FirstPaymentDate, " & _
'"SUM(IIf(p.Date BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "#, IIf(IsNull(p.PaymentsMade), 0, p.PaymentsMade), 0)) AS LastPaymentAmount," & _
'"(SELECT SUM(IIf(p2.PaymentsMade IS NULL OR p2.PaymentsMade = 0 , 0 , p2.PaymentsMade)) FROM tblPayment p2 WHERE p2.LoanID = l.LoanID AND p2.Date <= (SELECT MAX(p3.Date) FROM tblPayment p3 WHERE p3.LoanID = l.LoanID AND p3.Date BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "#)) AS SumPaymentAmountUntilLast," & _
'"COUNT(IIf(p.Date <= #" & Format(lastDay, "mm/dd/yyyy") & "#, IIf(IsNull(p.PaymentsMade), 0, p.PaymentsMade), 0))  AS cOUNTPaymentAmountUntilLast," & _
'"COUNT(IIf(p.Date >= #" & Format(lastDay, "mm/dd/yyyy") & "#, IIf(IsNull(p.PaymentsMade), 0, p.PaymentsMade), 0)) AS cOUNTaLLpAYMENTS, " & _
'"(l.LoanPeriod - cOUNTPaymentAmountUntilLast) AS OutstandingPayments," & _
'"(Total - SUM(IIf(p.Date <= #" & Format(lastDay, "mm/dd/yyyy") & "# , IIf(IsNull(p.PaymentsMade), 0 , p.PaymentsMade), 0))) AS OutstandingBalance," & _
'    "SUM(IIf(p.Date <= #" & Format(lastDay, "mm/dd/yyyy") & "#, IIf(IsNull(p.PaymentsMade), 0, p.PaymentsMade), 0)) AS TotalPayments, " & _
'    "IIf(FORMAT(MAX(P.Date), 'ddmmyyyy') < FORMAT(l.Maturity, 'ddmmyyyy') , 'PD', 'Not PD') AS LoanStatus" & _
'      " FROM (tblCustomer c INNER JOIN tblLoan l ON c.Code = l.Code) INNER JOIN tblPayment p ON l.LoanID = p.LoanID " & _
'         " WHERE c.MarkCICReporting = True " & _
'         " AND p.Date <= #" & Format(lastDay, "mm/dd/yyyy") & "# " & _
'         " GROUP BY l.LoanID, c.Code, l.DateRelease, Total, l.Maturity , l.Principal, l.LoanPeriod , p.status" & _
'         " HAVING p.status = 'Full Paid'"
         
         
  
'    strSQL = "SELECT l.DateRelease, c.Code, 'B' AS Role, l.LoanID, '22' AS ContractType, " & _
'         " 'AC' AS ContractPhase,  'PHP|PHP' AS Currency1, " & _
'         "FORMAT(l.DateRelease, 'ddmmyyyy') AS ContractStartDate, " & _
'         "'|' AS ContractRequestDate, " & _
'         "FORMAT(l.Maturity, 'ddmmyyyy') AS ContractEndPlannedDate, " & _
'         "'|' AS ContractEndActualDate, " & _
'"FORMAT(MAX(IIf(p.Date BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "#, p.Date, NULL)), 'ddmmyyyy') AS LastPaymentDate, " & _
'"'||' AS space1, l.Principal, l.LoanPeriod, 'NA|23|D|CAS' AS CAS, " & _
'"Int((l.Total / l.LoanPeriod) * 30) AS MonthlyPaymentAmount, " & _
'"FORMAT(MIN(IIf(p.Date BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "#, p.Date, NULL)), 'ddmmyyyy') AS FirstPaymentDate, " & _
'"SUM(IIf(p.Date BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "#, IIf(IsNull(p.PaymentsMade), 0, p.PaymentsMade), 0)) AS LastPaymentAmount," & _
'"(SELECT SUM(IIf(p2.PaymentsMade IS NULL OR p2.PaymentsMade = 0 , 0 , p2.PaymentsMade)) FROM tblPayment p2 WHERE p2.LoanID = l.LoanID AND p2.Date <= (SELECT MAX(p3.Date) FROM tblPayment p3 WHERE p3.LoanID = l.LoanID AND p3.Date BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "#)) AS SumPaymentAmountUntilLast," & _
'"(SELECT COUNT(IIf(p2.PaymentsMade IS NULL OR p2.PaymentsMade = 0 , 0 , p2.PaymentsMade)) FROM tblPayment p2 WHERE p2.LoanID = l.LoanID AND p2.Date <= (SELECT MAX(p3.Date) FROM tblPayment p3 WHERE p3.LoanID = l.LoanID AND p3.Date BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "#)) AS cOUNTPaymentAmountUntilLast," & _
'"(Total - SUM(IIf(p.Date <= #" & Format(lastDay, "mm/dd/yyyy") & "# , IIf(IsNull(p.PaymentsMade), 0 , p.PaymentsMade), 0))) AS RunningBalance," & _
'"IIF(SUM(IIf(p.Date BETWEEN #" & Format(firstday, "mm/dd/yyyy") & "# AND #" & Format(lastDay, "mm/dd/yyyy") & "# AND l.Pastdue = true , 1 , 0)) > 0 , CStr(OutstandingPayments) + '| ' + CStr(OutstandingBalance), '') AS OverduePaymentNumberANDOverduePaymentsAmount , " & _
'    "IIf(FORMAT(MAX(Date), 'ddmmyyyy') > FORMAT(l.Maturity, 'ddmmyyyy') , 'PD', 'Not PD') AS LoanStatus" & _
'      " FROM (tblCustomer c INNER JOIN tblLoan l ON c.Code = l.Code) INNER JOIN tblPayment p ON l.LoanID = p.LoanID " & _
'         " WHERE c.MarkCICReporting = True " & _
'         " AND l.DateRelease <= #" & Format(DateAdd("m", 1, firstday), "mm/dd/yyyy") & "# " & _
'         " GROUP BY l.LoanID, c.Code, l.DateRelease, Total, l.Maturity , l.Principal, l.LoanPeriod " & _
'         " HAVING (Total - SUM(IIf(p.Date <= #" & Format(lastDay, "mm/dd/yyyy") & "#, IIf(IsNull(p.PaymentsMade), 0, p.PaymentsMade), 0))) > 0"

  '       "SUM(IIf(p.Date <= #" & Format(lastDay, "mm/dd/yyyy") & "#, IIf(IsNull(p.PaymentsMade), 0, p.PaymentsMade), 0) AS OutstandingPayments " & _

  'sELECT ALL GOOD FIRST SEPERATE THE FULLY PAID LOANS
' strSQL = "SELECT l.DateRelease, c.Code, 'B' AS Role, l.LoanID, '22' AS ContractType, " & _
'         "'AC' AS ContractPhase, 'PHP|PHP' AS Currency1, " & _
'         "FORMAT(l.DateRelease, 'ddmmyyyy') AS ContractStartDate, " & _
'         "'|' AS ContractRequestDate, " & _
'         "FORMAT(l.Maturity, 'ddmmyyyy') AS ContractEndPlannedDate, " & _
'         "'|' AS ContractEndActualDate, " & _
'         "FORMAT(MAX(IIf(p.Date BETWEEN #" & Format(firstday, "mm/dd/yyyy") & "# AND #" & Format(lastDay, "mm/dd/yyyy") & "#, p.Date, NULL)), 'ddmmyyyy') AS LastPaymentDate, " & _
'         "'||' AS space1, l.Principal, l.LoanPeriod, 'NA|23|D|CAS' AS CAS, " & _
'         "Int((l.Total / l.LoanPeriod) * 30) AS MonthlyPaymentAmount, " & _
'         "FORMAT(MIN(IIf(p.Date BETWEEN #" & Format(firstday, "mm/dd/yyyy") & "# AND #" & Format(lastDay, "mm/dd/yyyy") & "# , p.Date , NULL)), 'ddmmyyyy') AS FirstPaymentDate, " & _
'         "SUM(IIf(p.Date BETWEEN #" & Format(firstday, "mm/dd/yyyy") & "# AND #" & Format(lastDay, "mm/dd/yyyy") & "# , IIf(IsNull(p.PaymentsMade), 0 , p.PaymentsMade), 0)) AS LastPaymentAmount," & _
'         "(SELECT SUM(IIf(p2.PaymentsMade IS NULL OR p2.PaymentsMade = 0 , 0 , p2.PaymentsMade)) FROM tblPayment p2 WHERE p2.LoanID = l.LoanID AND p2.Date <= (SELECT MAX(p3.Date) FROM tblPayment p3 WHERE p3.LoanID = l.LoanID AND p3.Date BETWEEN #" & Format(firstday, "mm/dd/yyyy") & "# AND #" & Format(lastDay, "mm/dd/yyyy") & "#)) AS SumPaymentAmountUntilLast," & _
'         "(SELECT COUNT(IIf(p2.PaymentsMade IS NULL OR p2.PaymentsMade = 0 , 0 , p2.PaymentsMade)) FROM tblPayment p2 WHERE p2.LoanID = l.LoanID AND p2.Date <= (SELECT MAX(p3.Date) FROM tblPayment p3 WHERE p3.LoanID = l.LoanID AND p3.Date BETWEEN #" & Format(firstday, "mm/dd/yyyy") & "# AND #" & Format(lastDay, "mm/dd/yyyy") & "#)) AS CountPaymentAmountUntilLast," & _
'         "(l.LoanPeriod - CountPaymentAmountUntilLast) AS OutstandingPayments," & _
'         "(l.Total - Int(SumPaymentAmountUntilLast)) AS OutstandingBalance," & _
'         "IIF(SUM(IIf(p.Date BETWEEN #" & Format(firstday, "mm/dd/yyyy") & "# AND #" & Format(lastDay, "mm/dd/yyyy") & "# AND l.Pastdue = true , 1 , 0)) > 0 , CStr(OutstandingPayments) + '| ' + CStr(OutstandingBalance), '') AS OverduePaymentNumberANDOverduePaymentsAmount, " & _
'         "SUM(IIf(p.Date <= #" & Format(lastDay, "mm/dd/yyyy") & "# , IIf(IsNull(p.PaymentsMade), 0 , p.PaymentsMade), 0)) AS TotalPayments," & _
'         "(Total - SUM(IIf(p.Date <= #" & Format(lastDay, "mm/dd/yyyy") & "# , IIf(IsNull(p.PaymentsMade), 0 , p.PaymentsMade), 0))) AS RunningBalance," & _
'         IIf("FORMAT(MAX(IIf(p.Date <= l.Maturity AND MAX(IIf(p.Date BETWEEN #" + Format(firstday,"mm/dd/yyyy") + "# AND #" + Format(lastDay,"mm/dd/yyyy") + "# , p.Date , NULL)), 'ddmmyyyy')) < l.Maturity", "'PD', 'Not PD') AS LoanStatus" & _
'         " FROM (tblCustomer c INNER JOIN tblLoan l ON c.Code = l.Code) INNER JOIN tblPayment p ON l.LoanID = p.LoanID" & _
'         " WHERE c.MarkCICReporting = True" & _
'         " AND l.DateRelease <= #" + Format(DateAdd("m", 1, firstday), "mm/dd/yyyy") + "#" & _
'         " GROUP BY l.LoanID , c.Code , l.DateRelease , L.Total , p.Newbalance , l.Maturity , l.Principal , l.LoanPeriod, l.Pastdue" & _
'         " HAVING (Total - SUM(IIf(p.Date <= #" & Format(lastDay,"mm/dd/yyyy") & "#, IIf(IsNull(p.PaymentsMade), 0, p.PaymentsMade), 0))) <> 0"
'        " HAVING (Total - SUM(IIf(p.Date <= #" & Format(lastDay,"mm/dd/yyyy") & "#, IIf(IsNull(p.PaymentsMade), 0, p.PaymentsMade), 0))) > 0"
  
'  strSQL = "SELECT l.DateRelease, c.Code, 'B' AS Role, l.LoanID, '22' AS ContractType, " & _
'         " 'AC' AS ContractPhase,  'PHP|PHP' AS Currency1, " & _
'         "FORMAT(l.DateRelease, 'ddmmyyyy') AS ContractStartDate, " & _
'         "'|' AS ContractRequestDate, " & _
'         "FORMAT(l.Maturity, 'ddmmyyyy') AS ContractEndPlannedDate, " & _
'         "'|' AS ContractEndActualDate, " & _
'"FORMAT(MAX(IIf(p.Date BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "#, p.Date, NULL)), 'ddmmyyyy') AS LastPaymentDate, " & _
'"'||' AS space1, l.Principal, l.LoanPeriod, 'NA|23|D|CAS' AS CAS, " & _
'"Int((l.Total / l.LoanPeriod) * 30) AS MonthlyPaymentAmount, " & _
'"FORMAT(MIN(IIf(p.Date BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "#, p.Date, NULL)), 'ddmmyyyy') AS FirstPaymentDate, " & _
'"SUM(IIf(p.Date BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "#, IIf(IsNull(p.PaymentsMade), 0, p.PaymentsMade), 0)) AS LastPaymentAmount," & _
'"(SELECT SUM(IIf(p2.PaymentsMade IS NULL OR p2.PaymentsMade = 0 , 0 , p2.PaymentsMade)) FROM tblPayment p2 WHERE p2.LoanID = l.LoanID AND p2.Date <= (SELECT MAX(p3.Date) FROM tblPayment p3 WHERE p3.LoanID = l.LoanID AND p3.Date BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "#)) AS SumPaymentAmountUntilLast," & _
'"(SELECT COUNT(IIf(p2.PaymentsMade IS NULL OR p2.PaymentsMade = 0 , 0 , p2.PaymentsMade)) FROM tblPayment p2 WHERE p2.LoanID = l.LoanID AND p2.Date <= (SELECT MAX(p3.Date) FROM tblPayment p3 WHERE p3.LoanID = l.LoanID AND p3.Date BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "#)) AS cOUNTPaymentAmountUntilLast," & _
'"(l.LoanPeriod - cOUNTPaymentAmountUntilLast) AS OutstandingPayments," & _
'"(l.Total - Int(SumPaymentAmountUntilLast)) AS OutstandingBalance," & _
'         "SUM(IIf(p.Date <= #" & Format(lastDay, "mm/dd/yyyy") & "#, IIf(IsNull(p.PaymentsMade), 0, p.PaymentsMade), 0)) AS TotalPayments, " & _
'         "(Total - SUM(IIf(p.Date <= #" & Format(lastDay, "mm/dd/yyyy") & "#, IIf(IsNull(p.PaymentsMade), 0, p.PaymentsMade), 0)) ) AS RunningBalance " & _
'         "FROM (tblCustomer c INNER JOIN tblLoan l ON c.Code = l.Code) " & _
'         "INNER JOIN tblPayment p ON l.LoanID = p.LoanID " & _
'         "WHERE c.MarkCICReporting = True " & _
'         "AND l.DateRelease <= #" & Format(DateAdd("m", 1, firstday), "mm/dd/yyyy") & "# " & _
'         "GROUP BY l.LoanID, c.Code, l.DateRelease, Total, l.Maturity , l.Principal, l.LoanPeriod " & _
'         "HAVING (Total - SUM(IIf(p.Date <= #" & Format(lastDay, "mm/dd/yyyy") & "#, IIf(IsNull(p.PaymentsMade), 0, p.PaymentsMade), 0))) > 0"
'

        '"Switch(p.Newbalance <> 0, 'AC', p.Newbalance = 0, 'CL') AS ContractPhase, " & _
         "Switch(SUM(IIf(p.Date BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "# AND l.Pastdue = true, 1, 0)) > 0, 'PD', " & _
         "SUM(IIf(p.Date BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "# AND l.Pastdue = false, 1, 0)) > 0, '') AS ContractStatus, " & _
         "'PHP|PHP' AS Currency1, " & _
         "FORMAT(l.DateRelease, 'ddmmyyyy') AS ContractStartDate, " & _
         "'|' AS ContractRequestDate, " & _
         "FORMAT(l.Maturity, 'ddmmyyyy') AS ContractEndPlannedDate, " & _
         "'|' AS ContractEndActualDate, " & _
         "FORMAT(MAX(IIf(p.Date BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "#, p.Date, NULL)), 'ddmmyyyy') AS LastPaymentDate, " & _
         "'||' AS space1, l.Principal, l.LoanPeriod, 'NA|23|D|CAS', " & _
         "l.Total, l.LoanPeriod, " & _
         "Int((l.Total / l.LoanPeriod) * 30) AS MonthlyPaymentAmount, " & _
         "FORMAT(MIN(IIf(p.Date BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "#, p.Date, NULL)), 'ddmmyyyy') AS FirstPaymentDate, " & _
         "COUNT(IIf(p.Date BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "#, IIf(IsNull(p.PaymentsMade), 0, p.PaymentsMade), NULL)) AS CountPaymentBasedOnDatePayment," & _
         "SUM(IIf(p.Date BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "#, IIf(IsNull(p.PaymentsMade), 0, p.PaymentsMade), 0)) AS LastPaymentAmount," & _
         "(SELECT SUM(IIf(p2.PaymentsMade IS NULL OR p2.PaymentsMade = 0 , 0 , p2.PaymentsMade)) FROM tblPayment p2 WHERE p2.LoanID = l.LoanID AND p2.Date <= (SELECT MAX(p3.Date) FROM tblPayment p3 WHERE p3.LoanID = l.LoanID AND p3.Date BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "#)) AS SumPaymentAmountUntilLast," & _
        "(SELECT COUNT(IIf(p2.PaymentsMade IS NULL OR p2.PaymentsMade = 0 , 0 , p2.PaymentsMade)) FROM tblPayment p2 WHERE p2.LoanID = l.LoanID AND p2.Date <= (SELECT MAX(p3.Date) FROM tblPayment p3 WHERE p3.LoanID = l.LoanID AND p3.Date BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "#)) AS cOUNTPaymentAmountUntilLast," & _
         "(l.LoanPeriod - cOUNTPaymentAmountUntilLast) AS OutstandingPayments," & _
         "(l.Total - Int(SumPaymentAmountUntilLast)) AS OutstandingBalance," & _
         "IIF(SUM(IIf(p.Date BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "# AND l.Pastdue = true , 1 , 0)) > 0 , CStr(OutstandingPayments) + '| ' + CStr(OutstandingBalance), '') AS OverduePaymentNumberANDOverduePaymentsAmount" & _



        '" WHERE (l.Status = 'Good' OR l.Status = 'Full Paid') AND p.NewBalance <> 0 AND c.MarkCICReporting = " & IIf(SelectAllYesNo, "True", "False") & _
         " AND p.Date BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "#" & _
        ' " AND P.DATE BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "#" & _


'  'Working
'  strSQL = "SELECT l.DateRelease, c.Code, 'B' AS Role, l.LoanID, '22' AS ContractType, " & _
'         "SUM(IIf(p.Date BETWEEN #" & Format(firstday, "mm/dd/yyyy") & "# AND #" & Format(lastDay, "mm/dd/yyyy") & "#, IIf(IsNull(p.PaymentsMade), 0, p.PaymentsMade), 0)) AS LastPaymentAmount, " & _
'         "SUM(IIf(p.Date <= #" & Format(lastDay, "mm/dd/yyyy") & "#, IIf(IsNull(p.PaymentsMade), 0, p.PaymentsMade), 0)) AS TotalPayments, " & _
'         "(Total - SUM(IIf(p.Date <= #" & Format(lastDay, "mm/dd/yyyy") & "#, IIf(IsNull(p.PaymentsMade), 0, p.PaymentsMade), 0)) ) AS RunningBalance " & _
'         "FROM (tblCustomer c INNER JOIN tblLoan l ON c.Code = l.Code) " & _
'         "INNER JOIN tblPayment p ON l.LoanID = p.LoanID " & _
'         "WHERE c.MarkCICReporting = True " & _
'         "AND l.DateRelease <= #" & Format(DateAdd("m", 1, firstday), "mm/dd/yyyy") & "# " & _
'         "AND l.DateRelease <= #" & Format(lastDay, "mm/dd/yyyy") & "# " & _
'         "GROUP BY l.LoanID, c.Code, l.DateRelease, Total " & _
'         "HAVING (Total - SUM(IIf(p.Date <= #" & Format(lastDay, "mm/dd/yyyy") & "#, IIf(IsNull(p.PaymentsMade), 0, p.PaymentsMade), 0))) <> 0"
         
Private Sub WriteFullPaidLoansData1(CSVFile As Object, DBConn As Object, firstday As Date, lastDay As Date)
 'DoEvents
 Dim rs As Object
    Set rs = CreateObject("ADODB.Recordset")
'version 2 with back dating but still having issues
'focus on the current monthly cant do back dating
   
    ' Construct the SQL query
  Dim strSQL2 As String
  
  'NEED DIFFERENT SQL FIELDS FOR THE FULLY PAID LIKE ZERO BALANCE
'  "'0' AS OutstandingPayments," & _
'  "'0' AS OutstandingBalance,"
    
    
'    strSQL1CI = "SELECT 'X:)X' AS PAID, l.DateRelease, c.Code, 'B' AS Role, l.LoanID, '22' AS ContractType, " & _
'         " 'CL' AS ContractPhase,  'PHP|PHP' AS Currency1, " & _
'         "FORMAT(l.DateRelease, 'ddmmyyyy') AS ContractStartDate, " & _
'         "'|' AS ContractRequestDate, " & _
'         "FORMAT(l.Maturity, 'ddmmyyyy') AS ContractEndPlannedDate, " & _
'         "'|' AS ContractEndActualDate, " & _
'         "FORMAT(MAX(IIf(p.Date BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "#, p.Date, NULL)), 'ddmmyyyy') AS LastPaymentDate, " & _
'         "'||' AS space1, l.Principal, l.LoanPeriod, 'NA|23|D|CAS' AS CAS, " & _
'         "Int((l.Total / l.LoanPeriod) * 30) AS MonthlyPaymentAmount, " & _
'         "FORMAT(MIN(IIf(p.Date BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "#, p.Date, NULL)), 'ddmmyyyy') AS FirstPaymentDate, " & _
'         "SUM(IIf(p.Date BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "#, IIf(IsNull(p.PaymentsMade), 0, p.PaymentsMade), 0)) AS LastPaymentAmount," & _
'         "(SELECT SUM(IIf(p2.PaymentsMade IS NULL OR p2.PaymentsMade = 0 , 0 , p2.PaymentsMade)) FROM tblPayment p2 WHERE p2.LoanID = l.LoanID AND p2.Date <= (SELECT MAX(p3.Date) FROM tblPayment p3 WHERE p3.LoanID = l.LoanID AND p3.Date BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "#)) AS SumPaymentAmountUntilLast," & _
'         "COUNT(IIf(p.Date <= #" & Format(lastDay, "mm/dd/yyyy") & "#, IIf(IsNull(p.PaymentsMade), 0, p.PaymentsMade), 0))  AS cOUNTPaymentAmountUntilLast," & _
'         "COUNT(IIf(p.Date >= #" & Format(lastDay, "mm/dd/yyyy") & "#, IIf(IsNull(p.PaymentsMade), 0, p.PaymentsMade), 0)) AS cOUNTaLLpAYMENTS, " & _
'         "'0' AS OutstandingPayments," & _
'         "'0' AS OutstandingBalance," & _
'         "SUM(IIf(p.Date <= #" & Format(lastDay, "mm/dd/yyyy") & "#, IIf(IsNull(p.PaymentsMade), 0, p.PaymentsMade), 0)) AS TotalPayments, " & _
'         "IIf(FORMAT(MAX(P.Date), 'mm/dd/yyyy') > FORMAT(l.Maturity, 'mm/dd/yyyy') , 'PD', 'Not PD') AS LoanStatus" & _
'         " FROM (tblCustomer c INNER JOIN tblLoan l ON c.Code = l.Code) INNER JOIN tblPayment p ON l.LoanID = p.LoanID "


'strSQL1CI = "SELECT c.Code, 'B' AS Role, l.LoanID, '22' AS ContractType, " & _
'            "'CL' AS ContractPhase, " & _
'            "IIf(#" & Format(lastDay, "mm/dd/yyyy") & "# > l.Maturity, 'PD', '') AS ContractStatus," & _
'            "'PHP|PHP' AS Currency1, " & _
'            "FORMAT(l.DateRelease, 'ddmmyyyy') AS ContractStartDate, " & _
'            "' ' AS ContractRequestDate, " & _
'            "FORMAT(l.Maturity, 'ddmmyyyy') AS ContractEndPlannedDate, " & _
'            "' ' AS ContractEndActualDate, " & _
'            "FORMAT(MAX(IIf(p.Date BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "#, p.Date, NULL)), 'ddmmyyyy') AS LastPaymentDate, " & _
'            "' ' AS space1, l.Principal, l.LoanPeriod, 'NA|23|D|CAS' AS CAS, " & _
'            "Int(int(l.Total / l.LoanPeriod + 0.999999999) * 30) AS MonthlyPaymentAmount, " & _
'            "FORMAT(MIN(IIf(p.Date BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "#, p.Date, NULL)), 'ddmmyyyy') AS FirstPaymentDate, " & _
'            "SUM(IIf(p.Date BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "#, IIf(IsNull(p.PaymentsMade), 0, p.PaymentsMade), 0)) AS LastPaymentAmount," & _
'            "'|' AS SPACE3, (l.LoanPeriod - (SELECT COUNT(*) FROM tblPayment p2 WHERE p2.status <> 'Reversed' AND p2.status <> 'Reversing'  AND p2.LoanID = l.LoanID AND p2.Date >= (SELECT MIN(p3.Date) FROM tblPayment p3 WHERE p3.LoanID = p2.LoanID) AND p2.Date <= #" & Format(lastDay, "mm/dd/yyyy") & "#)) AS OutstandingPayments," & _
'            "(Total - SUM(IIf(p.Date <= #" & Format(lastDay, "mm/dd/yyyy") & "# , IIf(IsNull(p.PaymentsMade), 0 , p.PaymentsMade), 0))) AS OutstandingBalance " & _
'            "IIF(ContractStatus = 'PD', IIF(DATEDIFF('d', l.Maturity, #" & Format(lastDay, "mm/dd/yyyy") & "#) <= 30, '1', IIF(DATEDIFF('d', l.Maturity, #" & Format(lastDay, "mm/dd/yyyy") & "#) <= 60, '2', IIF(DATEDIFF('d', l.Maturity, #" & Format(lastDay, "mm/dd/yyyy") & "#) <= 90, '3', IIF(DATEDIFF('d', l.Maturity, #" & Format(lastDay, "mm/dd/yyyy") & "#) <= 180, '4', IIF(DATEDIFF('d', l.Maturity, #" & Format(lastDay, "mm/dd/yyyy") & "#) <= 365, '5', '6'))))), '0') AS OVERDAYS " & _
'            "FROM (tblCustomer c INNER JOIN tblLoan l ON c.Code = l.Code) LEFT JOIN tblPayment p ON l.LoanID = p.LoanID "
'"IIF(ContractStatus = 'PD', CStr(OutstandingPayments) + '|' + CStr(OutstandingBalance) + '|' , '0|0') AS Outstanding1 , DATEDIFF('d',l.Maturity, #" & Format(lastDay, "mm/dd/yyyy") & "# ) as Difference ," & _


strSQL1CI = "SELECT c.Code, " & _
            "'B' AS Role, " & _
            "l.LoanID, " & _
            "'22' AS ContractType, " & _
"IIF(ContractEndActualDate < FORMAT(l.Maturity , 'ddmmyyyy'),'CA','CL') AS ContractPhase, " & _
            "IIF(ContractPhase = 'CA','', IIf(#" & Format(lastDay, "mm/dd/yyyy") & "# > l.Maturity + 15 , 'PD', '')  )AS ContractStatus, " & _
            "'PHP|PHP' AS Currency1, " & _
            "FORMAT(l.DateRelease, 'ddmmyyyy') AS ContractStartDate, " & _
            "' ' AS ContractRequestDate, " & _
            "FORMAT(l.Maturity, 'ddmmyyyy') AS ContractEndPlannedDate, " & _
            "IIF(p.status = 'Full Paid', FORMAT(p.date, 'ddmmyyyy'),' ') AS ContractEndActualDate, " & _
            "FORMAT(MAX(IIf(p.Date BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "#, p.Date, NULL)), 'ddmmyyyy') AS LastPaymentDate, " & _
            "'|' AS space1, l.Principal, l.LoanPeriod, " & _
            "'NA|23|D|CAS' AS CAS, " & _
            "Int(int(l.Total / l.LoanPeriod + 0.999999999) * 30) AS MonthlyPaymentAmount, " & _
            "FORMAT(MIN(IIf(p.Date BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "#, p.Date, NULL)), 'ddmmyyyy') AS FirstPaymentDate, " & _
            "SUM(IIf(p.Date BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "#, IIf(IsNull(p.PaymentsMade), 0, p.PaymentsMade), 0)) AS LastPaymentAmount," & _
            "'|' AS SPACE3, " & _
            "'0' AS OutstandingPayments," & _
            "'0' AS OutstandingBalance," & _
            "'0|0|0' AS OutstandingBalance2, " & _
            "'||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||'" & _
            "FROM (tblCustomer c INNER JOIN tblLoan l ON c.Code = l.Code) INNER JOIN tblPayment p ON l.LoanID = p.LoanID "

'"IIF(ContractEndActualDate < FORMAT(l.Maturity , 'ddmmyyyy'),'CA','CL', AS ContractPhase, " & _

'strSQL1CI = "SELECT c.Code, " & _
'            "'B' AS Role, " & _
'            "l.LoanID, " & _
'            "'22' AS ContractType, " & _
'            "IIF(#" & Format(lastDay, "mm/dd/yyyy") & "# > l.Maturity, 'PD', '') AS ContractStatus, " & _
'            "'PHP|PHP' AS Currency1, " & _
'            "FORMAT(l.DateRelease, 'ddmmyyyy') AS ContractStartDate, " & _
'            "' ' AS ContractRequestDate, " & _
'            "FORMAT(l.Maturity, 'ddmmyyyy') AS ContractEndPlannedDate, " & _
'            "IIF(p.status = 'Full Paid', FORMAT(p.date, 'ddmmyyyy'), ' ') AS ContractEndActualDate, " & _
'            "FORMAT(MAX(IIF(p.Date BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "#, p.Date, NULL)), 'ddmmyyyy') AS LastPaymentDate, " & _
'            "'|' AS space1, l.Principal, l.LoanPeriod, " & _
'            "'NA|23|D|CAS' AS CAS, " & _
'            "Int(Int(l.Total / l.LoanPeriod + 0.999999999) * 30) AS MonthlyPaymentAmount, " & _
'            "FORMAT(MIN(IIF(p.Date BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "#, p.Date, NULL)), 'ddmmyyyy') AS FirstPaymentDate, " & _
'            "SUM(IIF(p.Date BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "#, IIF(IsNull(p.PaymentsMade), 0, p.PaymentsMade), 0)) AS LastPaymentAmount," & _
'            "'|' AS SPACE3, " & _
'            "'0' AS OutstandingPayments," & _
'            "'0' AS OutstandingBalance," & _
'            "'0|0|0' AS OutstandingBalance2 "
' "IIF(ContractEndActualDate < FORMAT(l.Maturity, 'ddmmyyyy'), 'CA', 'CL') AS ContractPhase, " & _

strSQL2 = " WHERE c.MarkCICReporting = True AND p.status = 'Full Paid'" & _
         " AND p.Date BETWEEN #" & Format(firstday, "yyyy-mm-dd") & "# AND #" & Format(lastDay, "yyyy-mm-dd") & "#" & _
         " GROUP BY l.LoanID, c.Code, l.DateRelease, Total, l.Maturity , l.Principal, l.LoanPeriod , p.LoanID, p.status,p.date"
        ' " HAVING (Total - SUM(IIf(p.Date <= #" & Format(lastDay, "mm/dd/yyyy") & "#, IIf(IsNull(p.PaymentsMade), 0, p.PaymentsMade), 0))) <= 0"
  
           ' Open the recordset
    'RS.Open strSQL, DBConn, adOpenForwardOnly, adLockReadOnly
  '  DoEvents
    rs.Open strSQL1CI & strSQL2, DBConn, adOpenStatic, adLockReadOnly
    countFullPaidLoans = rs.RecordCount
   ' DoEvents
    'CountCIGoodActive = rs.recordCount
    
    ' Write data rows to CSV with field names alongside their data
    'WriteFieldNamesAndData CSVFile, rs
    'WriteDataRows CSVFile, RS, "CI|PF022730||" & Format(lastDay, "ddmmyyyy") & "|"
    
  ' Write data rows to CSV with field names alongside their data
        If chkWithField.Value = 1 Then
            WriteFieldNamesAndData CSVFile, rs
        Else
            WriteDataRows CSVFile, rs, "CI|PF022730||" & Format(lastDay, "ddmmyyyy") & "|"
        End If

    ' Clean up
    rs.Close
    Set rs = Nothing

End Sub

Private Sub WriteDataRows(CSVFile As Object, rs As Object, prefix As String)
    Dim i As Integer
    Dim headers As String
    Dim rowData As String
    Dim buffer As String

    ' Initialize the headers string (optional)
    ' If you want to write headers, uncomment the following section
    ' headers = ""
    ' For i = 0 To rs.Fields.Count - 1
    '     If i > 0 Then headers = headers & "|" ' Add pipe separator for subsequent fields
    '     headers = headers & rs.Fields(i).Name ' Use the field name as the header
    ' Next
    ' CSVFile.WriteLine headers ' Write the header line to the CSV file

    ' Now write the data
    Do Until rs.EOF
        rowData = prefix ' Start with the prefix

        For i = 0 To rs.Fields.Count - 1
            If i > 0 Then rowData = rowData & "|" ' Add pipe separator for subsequent fields
            
            If IsNull(rs.Fields(i).Value) Then
                rowData = rowData & "" ' Handle null values
            Else
                rowData = rowData & rs.Fields(i).Value
            End If
        Next
        
        buffer = buffer & rowData & vbCrLf ' Append the row data to buffer with newline
        
        rs.MoveNext ' Move to the next record in the recordset
    Loop

    CSVFile.Write buffer ' Write all rows to CSV at once for better performance

End Sub

'Private Sub WriteDataRows(CSVFile As Object, rs _
'    As Object, prefix As String)
'
'    Dim i       As Integer
'
'    Dim headers As String
''
''    ' Initialize the headers string
''    headers = ""
''
''    ' Write headers to the CSV file
''    For i = 0 To rs.Fields.Count - 1
''
''        If i > 0 Then headers = headers & "|" ' Add pipe separator for subsequent fields
''        headers = headers & rs.Fields(i).Name ' Use the field name as the header
''    Next
''
''    CSVFile.WriteLine headers ' Write the header line to the CSV file
'
'    ' Now write the data
'    DoEvents
'    Do Until rs.EOF
'        CSVFile.Write prefix ' Write any prefix you want before each row
'
'        For i = 0 To rs.Fields.Count - 1
'            DoEvents
'            If i > 0 Then CSVFile.Write "|" ' Add pipe separator for subsequent fields
'            CSVFile.Write IIf(IsNull(rs.Fields( _
'                i).Value), "", rs.Fields( _
'                i).Value) ' Handle null values
'        Next
'
'        CSVFile.WriteLine ' Move to the next line after writing all fields for this record
'        rs.MoveNext ' Move to the next record in the recordset
'        DoEvents
'    Loop
'
'End Sub

Private Sub WriteDataRows1(CSVFile As Object, rs As Object, prefix As String)
    Dim i As Integer
    Do Until rs.EOF
        CSVFile.Write prefix

        For i = 0 To rs.Fields.Count - 1
            If i > 0 Then CSVFile.Write "|"
            CSVFile.Write IIf(IsNull(rs.Fields(i).Value), "", rs.Fields(i).Value)
        Next

        CSVFile.WriteLine
        rs.MoveNext
    Loop
End Sub

Private Sub WriteFooter(CSVFile As Object, lastDay As Date)
    CSVFile.Write "FT|PF022730|" & Format(lastDay, "ddmmyyyy") & "|" & countFullPaidLoans + CountCIGoodActive + countID
    CSVFile.WriteLine
End Sub

Private Sub cmdGenerateCIC_Click()
    useLoop2
End Sub

Private Sub cmdGenerateCIC_GotFocus()
'useLoop2
End Sub

Private Sub cmdGenerateCIC_KeyDown(KeyCode As Integer, Shift As Integer)
useLoop2
End Sub

Private Sub cmdLoadCustomer_Click()
'   Load Form1 ' Load Form1 into memory.
'   Form1.Show vbModal ' Show Form1 as a modal dialog.
End Sub

Private Sub Form_Click()

'    useLoop2
End Sub


