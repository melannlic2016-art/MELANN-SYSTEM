VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frm_CICMainGenerateReport 
   BackColor       =   &H80000010&
   Caption         =   "frm_CICMainGenerateReport"
   ClientHeight    =   6975
   ClientLeft      =   11715
   ClientTop       =   5595
   ClientWidth     =   9630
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
   ScaleHeight     =   6975
   ScaleWidth      =   9630
   ShowInTaskbar   =   0   'False
   Begin MSComCtl2.MonthView MonthView1 
      Height          =   2370
      Left            =   3465
      TabIndex        =   2
      Top             =   1215
      Width           =   2595
      _ExtentX        =   4577
      _ExtentY        =   4180
      _Version        =   393216
      ForeColor       =   -2147483630
      BackColor       =   -2147483632
      Appearance      =   1
      StartOfWeek     =   270467073
      CurrentDate     =   45547
   End
   Begin VB.CommandButton cmdGenrateReport 
      Caption         =   "Genrate Report for CIC to be submitted every month"
      Height          =   1470
      Left            =   2565
      TabIndex        =   0
      Top             =   3885
      Width           =   4845
   End
   Begin VB.Label lblSelectMonth 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Select Month and Year"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   3120
      TabIndex        =   1
      Top             =   285
      Width           =   3525
   End
End
Attribute VB_Name = "frm_CICMainGenerateReport"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdGenrateReport_Click()
        'Algo :
        '1. From the tables needed filter and compute data
        '2. Transfer per data to the text file. Per record type needed, per Borrower per loan
        'Filter by:
        '1. Marked Borrowers or selected Borrowers ifnoactive loan it will not be included
        '2. with good loans and active loans not fully paid
        '3. with fully paid loans for the reporting month
        '4. based the month and year selected on the interface in the system.?
100     Call connect
        'Calls recordset for Customer table
102     Call Customer
        'Calls recordset for Collector table
108     Call Loan
110     Call CollCode
112     Call CollData

        'checking old my old codes in credit score
        'Create the text file
        'Add the HD record type - header
        'Add the ID record type
        'Add and filter  Customer table for needed data
        'Add the CI record type
        'Add NE record type if there is pastdue
        'Add the FT record type
        Dim DateVal As Date

        DateVal = MonthView1.Value
        'get month and year used for filtering
        useLoop
End Sub

Private Sub useLoop()

    'add data from tables to text file by looping
    Dim DBConn     As Object

    Dim rs         As Object

    Dim FileSystem As Object

    Dim SchemaFile As Object

    Dim SchemaPath As String

    Dim CSVFile    As Object

    Dim CSVPath    As String

    Dim i          As Integer

    ' Create a FileSystemObject
    Set FileSystem = CreateObject( _
        "Scripting.FileSystemObject")
    ' Define the path for the Schema.ini file
    SchemaPath = App.Path & "\Schema.ini"
    ' Create the Schema.ini file
    Set SchemaFile = FileSystem.CreateTextFile( _
        SchemaPath, True)
    SchemaFile.WriteLine "[Export1.csv]"
    SchemaFile.WriteLine "Format=Delimited(|)"
    SchemaFile.WriteLine "ColNameHeader=True"
    SchemaFile.Close
    ' Define the path for the CSV file
    CSVPath = App.Path & "\Export1.csv"

    ' Check if the file exists and delete it
    If FileSystem.FileExists(CSVPath) Then
        FileSystem.DeleteFile CSVPath
    End If

    ' Open the database connection
    Set DBConn = CreateObject("ADODB.Connection")
    DBConn.Open _
        "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" _
        & App.Path & _
        "\test  jcashdb.mdb;Jet OLEDB:Database Password=kim123"
    ' Open a recordset
    Set rs = CreateObject("ADODB.Recordset")
    'RS.Open "SELECT Code, Lastname, FirstName, Gender, Birthday, MarkCICReporting FROM tblCustomer WHERE MarkCICReporting = true ", DBConn, 1, 3
    'check if there is a active loan for this customer if no active loan then remove
    rs.Open _
        "SELECT c.Code, c.Lastname, c.FirstName, c.Gender, c.Birthday " _
        & _
        "FROM tblCustomer c INNER JOIN tblLoan l ON c.Code = l.Code " _
        & _
        "WHERE (l.Status = 'Good') AND c.MarkCICReporting = true", _
        DBConn, 1, 3
    ' Create the CSV file
    Set CSVFile = FileSystem.CreateTextFile( _
        CSVPath, True)

    '    ' Write the header row
    '    For i = 0 To RS.Fields.Count - 1
    '
    '        If i > 0 Then CSVFile.Write "|"
    '        CSVFile.Write RS.Fields(i).Name
    '    Next
    '
    '    CSVFile.WriteLine
    
    Dim lastDay As Date
    
    'last day of the month
    lastDay = Format(DateSerial(Year( _
        MonthView1.Value), Month( _
        MonthView1.Value) + 1, 0), "MM/DD/YYYY")

    Dim firstday As Date

    firstday = Format(DateSerial(Year( _
        MonthView1.Value), Month( _
        MonthView1.Value), 1), "MM/DD/YYYY")
    ' Header record type =================================================================================================
    CSVFile.Write "HD|PF022730|" & Format( _
        lastDay, "ddmmyyyy") & "|1.0|1|" & _
        Format(lastDay, "MMMM YYYY") & " Report"
    CSVFile.WriteLine

    'ID =============================================================================================
    ' Write the data rows
    Do Until rs.EOF
        CSVFile.Write "ID|PF022730||" & Format( _
            lastDay, "ddmmyyyy") & "|"

        For i = 0 To rs.Fields.Count - 1

            If i > 0 Then CSVFile.Write "|"

            ' Check for null values and replace with an empty string
            If IsNull(rs.Fields(i).Value) Then
                CSVFile.Write ""
            Else
                CSVFile.Write rs.Fields(i).Value
            End If

        Next

        CSVFile.WriteLine
        rs.MoveNext
    Loop

    'CI ===================================================================================================================================
    rs.Close
    'check if there is a active loan for this customer if no active loan then remove
    '    RS.Open "SELECT c.Code, l.status, l.LoanID, format(l.LoanDate, 'ddmmyyyy') as loanDate , l.Principal, format(l.Maturity, 'ddmmyyyy') as Maturity    FROM tblCustomer c INNER JOIN tblLoan l ON c.Code = l.Code WHERE (l.Status = 'Good' OR l.Status = 'Full Paid') AND c.MarkCICReporting = true AND l.LoanDate BETWEEN #" & firstDay & "# AND  #" & lastDay & "#' ", DBConn, 1, 3
    '   RS.Open "SELECT c.Code, l.status, l.LoanID, format(l.LoanDate, 'ddmmyyyy') as loanDate, l.Principal, format(l.Maturity, 'ddmmyyyy') as Maturity " & _
        "FROM tblCustomer c INNER JOIN tblLoan l ON c.Code = l.Code " & _
        "WHERE (l.Status = 'Good' OR l.Status = 'Full Paid') " & _
        "AND c.MarkCICReporting = 1 ", DBConn, 1, 3
    'GOOD loans active ========================================================================================================================
    rs.Open _
        "SELECT c.Code, l.status, l.LoanID, format(l.LoanDate, 'ddmmyyyy') as loanDate, l.Principal, format(l.Maturity, 'ddmmyyyy') as Maturity " _
        & _
        "FROM tblCustomer c INNER JOIN tblLoan l ON c.Code = l.Code " _
        & "WHERE (l.Status = 'Good' ) " & _
        "AND c.MarkCICReporting = true ", _
        DBConn, 1, 3

    '"AND l.LoanDate BETWEEN #" & firstDay & "# AND #" & lastDay & "#"
    ' Write the data rows
    Do Until rs.EOF
        CSVFile.Write "CI|PF022730||" & Format( _
            lastDay, "ddmmyyyy") & "|"

        For i = 0 To rs.Fields.Count - 1

            If i > 0 Then CSVFile.Write "|"

            ' Check for null values and replace with an empty string
            If IsNull(rs.Fields(i).Value) Then
                CSVFile.Write ""
            Else
                CSVFile.Write rs.Fields(i).Value
            End If

        Next

        CSVFile.WriteLine
        rs.MoveNext
    Loop

    'FULL PAID loans active ==============================================================================================================
    rs.Close
 
    rs.Open _
        "SELECT c.Code, l.status, l.LoanID, format(l.LoanDate, 'ddmmyyyy') as loanDate, l.Principal, format(l.Maturity, 'ddmmyyyy') as Maturity, p.PaymentsMade, p.Date " _
        & "FROM (tblCustomer c " & _
        "INNER JOIN tblLoan l ON c.Code = l.Code )" _
        & _
        "INNER JOIN tblPayment p ON l.LoanID = p.LoanID " _
        & "WHERE l.Status = 'Full Paid' " & _
        "AND c.MarkCICReporting = true " & _
        "AND p.Date BETWEEN #" & firstday & _
        "# AND #" & lastDay & "#", DBConn, 1, 3

  
    ' Write the data rows
    Do Until rs.EOF
        CSVFile.Write "CI|PF022730||" & Format( _
            lastDay, "ddmmyyyy") & "|"

        For i = 0 To rs.Fields.Count - 1

            If i > 0 Then CSVFile.Write "|"

            ' Check for null values and replace with an empty string
            If IsNull(rs.Fields(i).Value) Then
                CSVFile.Write ""
            Else
                CSVFile.Write rs.Fields(i).Value
            End If

        Next

        CSVFile.WriteLine
        rs.MoveNext
    Loop

    ' Footer record type =================================================================================================
    CSVFile.Write "FT|PF022730|" & Format( _
        lastDay, "ddmmyyyy") & "|1.0|1|" & _
        Format(lastDay, "MMMM YYYY") & " Report"
    CSVFile.WriteLine

    ' Add this at the end of your script to open the CSV file
    Dim WshShell As Object

    Set WshShell = CreateObject("WScript.Shell")
    WshShell.Run "notepad.exe " & CSVPath
    ' Close the recordset and the CSV file
    rs.Close
    CSVFile.Close
    ' Close the database connection
    DBConn.Close
    ' Clean up
    Set rs = Nothing
    Set DBConn = Nothing
    Set FileSystem = Nothing
    Set SchemaFile = Nothing
    Set CSVFile = Nothing
End Sub

Private Sub InitializeRSLoan(pASScODE As Integer)

        '<EhHeader>
        On Error GoTo InitializeRSLoan_Err

        '</EhHeader>
100     If rsLoan1.State = 1 Then rsLoan1.Close
102     rsLoan1.Open _
            " Select * from tblLoan where Code = " _
            & pASScODE & _
            " and Status = 'Good' Order By LoanID Desc"

        '<EhFooter>
        Exit Sub

InitializeRSLoan_Err:
        ErrReport Err.Description, _
            "Please call brayan immediately 0915-891-8530 LendingClientV2.rep_cpr.InitializeRSLoan", _
            Erl

        Resume Next

        '</EhFooter>

End Sub


  'Good from access sql designer
    'RS.Open "SELECT tblCustomer.Code AS tblCustomer_Code, tblCustomer.LastName, tblLoan.LoanID AS tblLoan_LoanID, tblLoan.Code AS tblLoan_Code, tblLoan.Principal, tblPayment.ID, tblPayment.LoanID AS tblPayment_LoanID, tblPayment.Code AS tblPayment_Code, tblPayment.Customer, tblCustomer.MarkCICReporting FROM (tblCustomer INNER JOIN tblLoan ON tblCustomer.[Code] = tblLoan.[Code]) INNER JOIN tblPayment ON tblLoan.[LoanID] = tblPayment.[LoanID] WHERE (((tblCustomer.MarkCICReporting)=True)) and tblpayment.Date BETWEEN #" & firstDay & "# AND #" & lastDay & "#", DBConn, 1, 3
    'Working good ( ) seperate the inner joins
    'RS.Open "SELECT tblCustomer.Code , date, tblpayment.status, tblCustomer.LastName, tblLoan.LoanID AS tblLoan_LoanID, tblLoan.Code AS tblLoan_Code, tblLoan.Principal, tblPayment.ID, tblPayment.LoanID AS tblPayment_LoanID, tblPayment.Code AS tblPayment_Code, tblPayment.Customer, tblCustomer.MarkCICReporting FROM (tblCustomer INNER JOIN tblLoan ON tblCustomer.[Code] = tblLoan.[Code]) INNER JOIN tblPayment ON tblLoan.[LoanID] = tblPayment.[LoanID] WHERE (((tblCustomer.MarkCICReporting)=True)) and tblpayment.Date BETWEEN #" & firstDay & "# AND #" & lastDay & "#", DBConn, 1, 3
    'RS.Open "SELECT l.status, l.LoanID, format(l.LoanDate, 'ddmmyyyy') as loanDate, l.Principal, format(l.Maturity, 'ddmmyyyy') as Maturity FROM tblCustomer c INNER JOIN tblPayment p ON l.LoanID = p.LoanID WHERE l.Status = 'Full Paid' ", DBConn, 1, 3
    'RS.Open "SELECT l.status, l.LoanID, format(l.LoanDate, 'ddmmyyyy') as loanDate, l.Principal, format(l.Maturity, 'ddmmyyyy') as Maturity FROM tblloan l INNER JOIN tblPayment p ON l.LoanID = p.LoanID WHERE l.Status = 'Full Paid'", DBConn, 1, 3
    '"AND l.LoanDate BETWEEN #" & firstDay & "# AND #" & lastDay & "#"
    
    
   'RS.Open "SELECT c.Code, l.status, l.LoanID, format(l.LoanDate, 'ddmmyyyy') as loanDate, l.Principal, format(l.Maturity, 'ddmmyyyy') as Maturity " & _
    '        "FROM tblCustomer c INNER JOIN tblLoan l ON c.Code = l.Code " & _
    '        "WHERE (l.Status = 'Full Paid' ) " & _
    '        "AND c.MarkCICReporting = true ", DBConn, 1, 3
    'RS.Open "SELECT c.Code, l.status, l.LoanID, format(l.LoanDate, 'ddmmyyyy') as loanDate, l.Principal, format(l.Maturity, 'ddmmyyyy') as Maturity, p.PaymentsMade, p.Date " & _
    '        "FROM tblCustomer c " & _
    '        "INNER JOIN tblLoan l ON c.Code = l.Code " & _
    '        "INNER JOIN tblPayment p ON l.LoanID = p.LoanID " & _
    '        "WHERE l.Status = 'Full Paid' " & _
    '        "AND c.MarkCICReporting = true " & _
    '        "AND p.Date BETWEEN #" & firstDay & "# AND #" & lastDay & "#", DBConn, 1, 3
    
    
    
'RS.Open "SELECT c.Code, l.status, l.LoanID, format(l.LoanDate, 'ddmmyyyy') as loanDate, l.Principal, format(l.Maturity, 'ddmmyyyy') as Maturity, p.PaymentsMade, p.Date " & _
'        "FROM tblCustomer c " & _
'        "INNER JOIN tblLoan l ON c.Code = l.Code " & _
'        "INNER JOIN tblPayment p ON l.LoanID = p.LoanID " & _
'        "WHERE l.Status = 'Full Paid' " & _
'        "AND c.MarkCICReporting = true ", DBConn, 1, 3
'RS.Open "SELECT PaymentsMade, Date " & _
'        "FROM tblCustomer " & _
'        "INNER JOIN tblLoan  ON Code = Code " & _
'        "INNER JOIN tblPayment  ON LoanID = LoanID " & _
'        "WHERE l.Status = 'Full Paid' ", DBConn, 1, 3
'
'RS.Open "SELECT p.PaymentsMade, p.Date " & _
'        "FROM tblCustomer c " & _
'        "INNER JOIN tblLoan l ON c.Code = l.Code " & _
'        "INNER JOIN tblPayment p ON l.LoanID = p.LoanID " & _
'        "WHERE l.Status = 'Full Paid'", DBConn, 1, 3
'RS.Open "SELECT c.Code, l.Status, l.LoanID, format(l.LoanDate, 'ddmmyyyy') as loanDate, l.Principal, format(l.Maturity, 'ddmmyyyy') as Maturity, p.PaymentsMade, p.Date " & _
'        "FROM tblCustomer c, tblLoan l, tblPayment p " & _
'        "WHERE c.Code = l.Code " & _
'        "AND l.LoanID = p.LoanID " & _
'        "AND l.Status = 'Full Paid' " & _
'        "AND c.MarkCICReporting = true " & _
'        "AND p.Date BETWEEN #" & firstDay & "# AND #" & lastDay & "#", DBConn, 1, 3

Private Sub Form_Load()

End Sub
