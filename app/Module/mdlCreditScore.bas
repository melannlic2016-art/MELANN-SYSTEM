Attribute VB_Name = "mdlCreditScore"
Option Explicit

Public Sub MarkPastdueLoans()

        '<EhHeader>
        On Error GoTo MarkPastdueLoans_Err

        '</EhHeader>

        '100     Call connect
100     Call Customer
102     Call Loan
104     Call payment

        'Soloution Marking Pastdue loans
        Dim ctr As Currency

        ' Access Loan Table
        ' for loan and payments table basis for auditing
106     If rsLoan.State = 1 Then rsLoan.Close
        'all records in loan table
108     rsLoan.Open _
            " Select * from tblLoan where (status = 'Good' or status = 'Full Paid') order by loanid ASC  "
110     rsLoan.MoveFirst

112     If rsLoan!Status = "Good" Or _
            rsLoan!Status = "Full Paid" Then

114         For ctr = 1 To rsLoan.RecordCount

                Dim LoanID As Long

                'get loan id for basis for all payments that a good in status
116             LoanID = rsLoan!LoanID

                'Access old loan, payment and customer balance
118             If rsPayment.State = 1 Then _
                    rsPayment.Close
120             rsPayment.Open _
                    "Select max(Date) from tblPayment " _
                    & "Where LoanID =  " & _
                    LoanID & " " & _
                    "and (status = 'Good' or status = 'Full Paid')"

                Dim LoanPaymentCount As Integer

122             LoanPaymentCount = _
                    rsPayment.RecordCount
124             frm_Customer.Print ctr, _
                    rsLoan.RecordCount

                Dim forLoop As Integer

126             DoEvents

128             For forLoop = 1 To _
                    LoanPaymentCount

130                 If rsLoan!Maturity < ( _
                        rsPayment.Fields(0)) _
                        Then
132                     rsLoan!Pastdue = True
134                     rsLoan.Update
                        'Exit For
                    Else
136                     rsLoan!Pastdue = False
138                     rsLoan.Update
                    End If

                Next

140             frm_Customer.Cls
142             rsLoan.MoveNext
            Next

            'frm_Customer.Cls
        End If

144     MsgBox ( _
            "Thank you we have Finished Processing the Marking Pastdue Loans")

        '<EhFooter>
        Exit Sub

MarkPastdueLoans_Err:
        ErrReport Err.Description, _
            "Please call brayan immediately 0915-891-8530 LendingClientV2.mdlCreditScore.MarkPastdueLoans", _
            Erl

        Resume Next

        '</EhFooter>

End Sub

Private Sub DisclosureAll()

        ' Generate Amortization Schedule
        '<EhHeader>
        On Error GoTo DisclosureAll_Err

        '</EhHeader>
        Dim TermsDay As Double

        Dim ctr2     As Integer

        Dim DueDate  As Date

        'clean up table delete all data
100     conn.Execute _
            "delete * from tblAmortizationSchedule"

102     If rsLoan.EOF = True Then Exit Sub
104     DueDate = rsLoan!DateRelease
106     TermsDay = Round(Val(rsLoan!LoanPeriod) _
            - (Val(rsLoan!LoanPeriod) / 35 * _
            4), 0) ' get the variable with less sundays
108     ctr2 = 1

110     For ctr2 = 1 To Round(TermsDay, 0) ' number of days

112         With rsAmortizationSchedule
114             .AddNew
116             !LoanID = rsLoan!LoanID
118             !Date = Format$(DueDate, _
                    "MM/dd/yyyy")
120             .Update
            End With

122         DueDate = DateAdd("d", 1, DueDate)

            'add if sunday skip 1 day find code
124         If Weekday(DueDate) = vbSunday Then
126             DueDate = DateAdd("d", 1, DueDate)
            End If

        Next

        '<EhFooter>
        Exit Sub

DisclosureAll_Err:
        ErrReport Err.Description, _
            "Please call brayan immediately 0915-891-8530 LendingClientV2.mdlCreditScore.DisclosureAll", _
            Erl

        Resume Next

        '</EhFooter>

End Sub

Public Sub GetAmortizationDate(LoanID As Double)

        '<EhHeader>
        On Error GoTo GetAmortizationDate_Err

        '</EhHeader>
        Dim TermsDay As Double

        Dim ctr2     As Integer

        Dim DueDate  As Date

        'Given values
        '100     If rsLoan.EOF = True Then Exit Sub
100     DueDate = DateAdd("d", 1, _
            rsLoan!DateRelease)
102     TermsDay = Round(Val(rsLoan!LoanPeriod) _
            - (Val(rsLoan!LoanPeriod) / 35 * _
            4)) ' get the variable with less sundays
        ' Initialize
104     ctr2 = 1

        'Create function to check is there are payments or no payments at all was made.
        'Also a procedure to check if there are payments made on the same day.
        'Payment senario that based on the schedule dates but no payment was made which will make a late payment.
        'Payment made but not in the payment schedule which is also late
        'Make a clear data set for testing. Print different senarios on loans to have a reliable test.
        'find max payment date since loan is not fully paid not all amotization dates are valid.
106     If rsPayment.State = 1 Then _
            rsPayment.Close
108     rsPayment.Open _
            "Select max(date)   from tblPayment where LoanID =  " _
            & LoanID & _
            " and (status = 'Good' or status = 'Full Paid') "

        Dim MaxDatePayments As Date

        'MaxDatePayments = rsPayment(0)
110     If IsNull(rsPayment(0)) Then

            ' no payments yet
            Exit Sub

        Else
112         MaxDatePayments = rsPayment(0)
        End If

114     DoEvents

116     For ctr2 = 1 To TermsDay ' number of days
118         DueDate = Format$(DueDate, _
                "MM/dd/yyyy")

120         If DueDate > MaxDatePayments Then

                Exit For ' so that is loan not fully paid only payments made will be check and maked as late if late payment.

            End If

            'search in rsPayment based on the amortization date
122         If rsPayment.State = 1 Then _
                rsPayment.Close
124         rsPayment.Open _
                "Select * from tblPayment where LoanID =  " _
                & LoanID & " and date =  #" & _
                DueDate & _
                "# and (status = 'Good' or status = 'Full Paid')"

            'If DueDate = #11/25/2023# Then
            '    MsgBox "s"
            '
            'End If
126         If IsNull(rsLoan!Maturity) Then

                Exit For

            End If

            Dim MaturityDate As Date

128         MaturityDate = rsLoan!Maturity

130         If DueDate > MaturityDate Then

                Exit For

            End If

            'if matched is more than 0 then its not late if not match then late if recordcount is zero
            'If pastdue then all other payments is late or just finish matching all payemnts
            'if payment encoded is more than one
132         If rsPayment.RecordCount <= 0 Then

                'its late payment
134             If rsCustomer.State = 1 Then _
                    rsCustomer.Close
136             rsCustomer.Open _
                    "Select * from tblcustomer where code=  " _
                    & rsLoan!code & " "

                'sET LIMIT DEDUCTION TO ZERO
138             If rsCustomer!LatePaymentPoints _
                    <> 0 Then
                    'Payment date in schedule not found in encoded payment
140                 rsCustomer!LatePaymentPoints _
                        = Val( _
                        rsCustomer!LatePaymentPoints) _
                        - 1
142                 rsCustomer!LatePaymentsCount _
                        = Val( _
                        rsCustomer!LatePaymentsCount) _
                        + 1
144                 rsCustomer.Update
                End If

            Else
                'not late
146             rsPayment!late = False
148             'rsPayment!CheckIfLateFinish = True
150             rsPayment.Update
            End If

152         If rsPayment.RecordCount <> 0 Then
154             If rsPayment!NewBalance <= 0 Then

                    Exit For

                End If
            End If

            'INCREMENT DUEDATE BY 1 DAY
156         DueDate = DateAdd("d", 1, DueDate)

            'add if sunday skip 1 day find code
158         If Weekday(DueDate) = vbSunday Then
160             DueDate = DateAdd("d", 1, DueDate)
            End If

        Next

        '<EhFooter>
        Exit Sub

GetAmortizationDate_Err:
        ErrReport Err.Description, _
            "Please call brayan immediately 0915-891-8530 LendingClientV2.mdlCreditScore.GetAmortizationDate", _
            Erl

        Resume Next

        '</EhFooter>

End Sub

Public Sub MainBackup()
        Call connect
        Call Customer
        Call Loan
        Call payment

        ' Call AuditResult
        'Update for balance or total amortization on customer, loan and payment tables
        Dim ctr As Currency

        ' Access Loan Table
        ' for loan and payments table basis for auditing
        '
100     If rsLoan.State = 1 Then rsLoan.Close
        'all records in loan table
102     rsLoan.Open _
            " Select * from tblLoan where (status = 'Good' or status = 'Full Paid') order by loanid ASC  "
104     rsLoan.MoveFirst

106     If rsLoan!Status = "Good" Or _
            rsLoan!Status = "Full Paid" Then

108         For ctr = 1 To rsLoan.RecordCount

110
                '112             Print ctr
114             'DoEvents
                'payments total
                Dim LoanID As Long

                'get loan id for basis for all payments that a good in status
116             LoanID = rsLoan!LoanID

                'Access old loan, payment and customer balance
                'loan
                'payment
                '118             If rsPayment.State = 1 Then rsPayment.Close
                '120             rsPayment.Open " Select * from tblPayment where LoanID like '" & LoanID & "' and (status = 'Good' or status = 'Full Paid')"
                '122             TestRecordCount = rsPayment.RecordCount
                'customer
                '124             If rsCustomer.State = 1 Then rsCustomer.Close
                '126             rsCustomer.Open " Select * from tblCustomer where code = " & rsLoan!code & ""
                '128             TestRecordCount = rsCustomer.RecordCount
130             If rsPayment.State = 1 Then _
                    rsPayment.Close
132             rsPayment.Open _
                    " Select max(Date) from tblPayment where LoanID =  " _
                    & LoanID & _
                    " and (status = 'Good' or status = 'Full Paid')"

                Dim LoanPaymentCount As Integer

134             LoanPaymentCount = _
                    rsPayment.RecordCount

                Dim forLoop As Integer

136             'TotalPayment = 0
138             For forLoop = 1 To _
                    LoanPaymentCount

                    If rsLoan!Maturity < ( _
                        rsPayment.Fields(0)) _
                        Then
                        rsLoan!Pastdue = True
                        rsLoan.Update
                        'Exit For
                    Else
                        rsLoan!Pastdue = False
                        rsLoan.Update
                    End If

                    '140                 TotalPayment = TotalPayment + rsPayment!paymentsMade
                    '                If rsPayment!Status = "Good" Or "Full Paid" Then
                    '                    'messagebox ("stop")
                    '                End If
142                 'rsPayment.MoveNext
144             Next

                '146             If rsPayment.RecordCount > 0 Then
                '148                 rsPayment.MoveLast
                '                End If
                '150             NetBalance = 0
                '152             NetBalance = ((rsLoan!Principal * 0.2) + rsLoan!Principal) - rsLoan!collection - TotalPayment
                'save to new tabe AuditResult
                '154             If rsAuditResult.State = 1 Then rsAuditResult.Close
                '156             rsAuditResult.Open "Select * from tblAuditresult"
                '
                '158             With rsAuditResult
                '160                 .AddNew
                '162                 !newbalance = NetBalance
                '164                 !OldBalanceCustomer = rsCustomer!Balance
                '166                 !OldBalanceLoan = rsLoan!totalamortization
                '168                 !CustomerCode = rsLoan!code
                '170                 !DateTime = Date
                '172                 !LoanID = rsLoan!LoanID
                '
                '                    '!BranchID = 1 'Replace$
                '                    '!Principal = 0
                '                    '!TotalPayments = 0
                '174                 If rsPayment.RecordCount > 0 Then
                '176                     rsPayment.MoveLast
                '178                     !OldBalancePayment = rsPayment!newbalance
                '                    End If
                '
                '180                 .Update
                '                End With
182             rsLoan.MoveNext
184         Next

        End If

186     MsgBox ( _
            "Thank you we have Finished Processing the Markings of Pastdue Loans")
End Sub

Public Sub MarkLatePayments()

        '<EhHeader>
        On Error GoTo MarkLatePayments_Err

        '</EhHeader>

100     Call connect
102     Call Customer
104     Call Loan
106     Call payment
108     Call AmortizationSchedule

        'Soloution Marking late payments
        '-------------------------------
        Dim ctr As Currency

        ' Access Loan Table
        ' for loan and payments table basis for auditing
110     If rsLoan.State = 1 Then rsLoan.Close
        'all records in loan table the are active
112     rsLoan.Open _
            " Select * from tblLoan where (status = 'Good')  order by loanid ASC  "

        'rsLoan.Open "Select * from tblLoan where loanid = 3662"
        ' data 1796 total loans good status
114     If rsLoan.RecordCount = 0 Then
116         MsgBox " no loans found pls. check."

            Exit Sub

        End If

118     rsLoan.MoveFirst

        ' move this inside loop
        'If rsLoan!Status = "Good" Or rsLoan!Status = "Full Paid" Then
120     For ctr = 1 To rsLoan.RecordCount

            Dim LoanID As Long

            'get loan id for basis for all payments that a good in status
122         LoanID = rsLoan!LoanID
            'generate amortization schedule based on current loan
124         Call mdlCreditScore.DisclosureAll

            'Access rsAmortizationSchedule as basis for search in payments table122
126         If rsAmortizationSchedule.State = 1 _
                Then _
                rsAmortizationSchedule.Close
128         rsAmortizationSchedule.Open _
                " Select * from tblAmortizationSchedule where LoanID =  " _
                & LoanID & " order by date asc "

            Dim LoanPaymentCount As Integer

130         LoanPaymentCount = _
                rsAmortizationSchedule.RecordCount

            Dim forLoop As Integer

            DoEvents

132         For forLoop = 1 To LoanPaymentCount

                '                If forLoop = 51 Then
                '                    MsgBox "end"
                '                End If
134
                'find max payment date since loan is not fully paid not all amotization dates are valid
136             If rsPayment.State = 1 Then _
                    rsPayment.Close
138             rsPayment.Open _
                    "Select max(date)   from tblPayment where LoanID =  " _
                    & LoanID & _
                    " and (status = 'Good' or status = 'Full Paid') "

140             If rsAmortizationSchedule!Date _
                    > (rsPayment(0)) Then

                    Exit For

                End If

                'search in rsPayment based on the amortization date
142             If rsPayment.State = 1 Then _
                    rsPayment.Close
144             rsPayment.Open _
                    "Select * from tblPayment where LoanID =  " _
                    & LoanID & " and date =  #" _
                    & _
                    rsAmortizationSchedule!Date _
                    & _
                    "# and (status = 'Good' or status = 'Full Paid') "

                'if matched is more than 0 then its not late if not match then late if recordcount is zero
                'If pastdue then all other payments is late or just finish matching all payemnts
146             If rsPayment.RecordCount <= 0 Then

                    'its late payment
148                 If rsCustomer.State = 1 _
                        Then rsCustomer.Close
150                 rsCustomer.Open _
                        "Select * from tblcustomer where code=  " _
                        & rsLoan!code & " "

152                 If _
                        rsCustomer!LatePaymentPoints _
                        <> 0 Then
154                     If rsLoan!Pastdue = _
                            True Then
                            'rsCustomer!LatePaymentPoints = Val(rsCustomer!LatePaymentPoints) - 10
                            'rsCustomer.Update
156                         rsCustomer!LatePaymentPoints _
                                = Val( _
                                rsCustomer!LatePaymentPoints) _
                                - 1
158                         rsCustomer!LatePaymentsCount _
                                = Val( _
                                rsCustomer!LatePaymentsCount _
                                + 0) + 1
160                         rsCustomer.Update
                            '                          If rsCustomer!LatePaymentsCount = 40 Then
                            '                            MsgBox "stop"
                            '                        End If
                        Else
162                         rsCustomer!LatePaymentPoints _
                                = Val( _
                                rsCustomer!LatePaymentPoints) _
                                - 1
164                         rsCustomer!LatePaymentsCount _
                                = Val( _
                                rsCustomer!LatePaymentsCount) _
                                + 1
                            '                        If rsCustomer!LatePaymentsCount = 40 Then
                            '                            MsgBox "stop"
                            '                        End If
166                         rsCustomer.Update
                        End If
                    End If

                Else
                    'not late
168                 rsPayment!late = False
170                 rsPayment!CheckIfLateFinish _
                        = True
172                 rsPayment.Update
                End If

174             If rsPayment.RecordCount <> 0 Then
176                 If rsPayment!NewBalance <= _
                        0 Then

                        Exit For

                    End If
                End If

178             If rsPayment.RecordCount <= 0 Then
                    'late
                    ' Debug.Print ctr, rsPayment.RecordCount, rsAmortizationSchedule!Date, rsLoan!maturity, rsLoan!LoanID, rsLoan!code, ctr, rsCustomer!LatePaymentsCount, rsCustomer!LatePaymentPoints, rsLoan.RecordCount
                End If

180             rsAmortizationSchedule.MoveNext
            Next

182         rsLoan.MoveNext
        Next

        'End If
184     MsgBox ( _
            "Thank you we have Finished Processing the Marking of Late payemnts")

        '<EhFooter>
        Exit Sub

MarkLatePayments_Err:
        ErrReport Err.Description, _
            "Please call brayan immediately 0915-891-8530 LendingClientV2.mdlCreditScore.MarkLatePayments", _
            Erl

        Resume Next

        '</EhFooter>

End Sub

Public Sub MarkLatePayments2()
    Call Customer
    Call Loan
    Call payment

    'Call AmortizationSchedule
    'Soloution Marking late payments version 2 to make it faster
    '-------------------------------
    Dim ctr As Currency

    ' Access Loan Table Status Good
    If rsLoan.State = 1 Then rsLoan.Close
    'all records in loan table that are active
    rsLoan.Open _
        " Select * from tblLoan where (status = 'Good' ) and loantype <>2 order by loanid ASC  "

    'rsLoan.Open " Select * from tblLoan where code = 333 and (status = 'Good' or status = 'Full Paid') and loantype = 1 order by loanid ASC  "
    'or status = 'Full Paid'
    'rsLoan.Open "Select * from tblLoan where code = 3344"
    ' data 1796 total loans good status
    If rsLoan.RecordCount = 0 Then
        MsgBox " no loans found pls. check."

        Exit Sub

    End If

    rsLoan.MoveFirst

    Dim PauseTime, Start, Finish, TotalTime

    Start = Timer

    For ctr = 1 To rsLoan.RecordCount

        'frm_Customer.Print ctr & "=" & rsLoan.RecordCount
        Dim LoanID As Long

        frm_Customer.Print ctr, _
            rsLoan.RecordCount, Start, Round(( _
            ctr / rsLoan.RecordCount) * 100) & _
            " %", TotalTime / 60 & "mins"
        'get loan id for basis for all payments that a good in status
        LoanID = rsLoan!LoanID
        Call GetAmortizationDate(rsLoan!LoanID)
        rsLoan.MoveNext
        frm_Customer.Cls
        ''''''''''''''''''''''''''''''''''''
        Finish = Timer    ' Set end time.
        TotalTime = Finish - Start
    Next

    '-----------------------------------------------------------------
    Finish = Timer    ' Set end time.
    TotalTime = Finish - Start    ' Calculate total time.
    'MsgBox "Paused for " & TotalTime & " seconds"
    'MsgBox ("Thank you we have Finished Processing the Marking of Late payemnts")
    MsgBox ( _
        "Thank you we have Finished Processing the Marking of Late payemnts" _
        & TotalTime & " seconds")
End Sub

Public Sub MarkLatePaymentsBasedOnPaymentTable()

        '<EhHeader>
        On Error GoTo _
            MarkLatePaymentsBasedOnPaymentTable_Err

        '</EhHeader>

        'Call connect
100     Call Customer
102     Call Loan
104     Call payment
106     Call AmortizationSchedule

        'Soloution Marking Pastdue loans
        Dim ctr As Currency

        ' Access Loan Table
        ' for loan and payments table basis for auditing
108     If rsLoan.State = 1 Then rsLoan.Close
        'all records in loan table
110     rsLoan.Open _
            " Select * from tblLoan where (status = 'Full Paid') order by loanid ASC  "
112     rsLoan.MoveFirst

114     For ctr = 1 To rsLoan.RecordCount

            Dim LoanID As Long

            'get loan id for basis for all payments that are fully paid in status
116         LoanID = rsLoan!LoanID

            'Access old loan, payment and customer balance
118         If rsPayment.State = 1 Then _
                rsPayment.Close
120         rsPayment.Open _
                " Select * from tblPayment where LoanID =  " _
                & LoanID & " order by date asc "

            Dim LoanPaymentCount As Integer

122         LoanPaymentCount = _
                rsPayment.RecordCount

            Dim forLoop As Integer

            'generate amortization schedule based on current loan
124         Call mdlCreditScore.DisclosureAll

            DoEvents

126         For forLoop = 1 To LoanPaymentCount

128
                'Debug.Print ctr, rsLoan.RecordCount, rsPayment!Date, rsPayment!maturity, rsPayment!late, rsLoan!LoanID, rsLoan!code
                'search in amortization schedule
130             If rsAmortizationSchedule.State _
                    = 1 Then _
                    rsAmortizationSchedule.Close
132             rsAmortizationSchedule.Open _
                    "Select * from tblAmortizationSchedule where date =  #" _
                    & rsPayment!Date & "# "

                'if matched the not late if not match then late
                'If pastdue then all other payments is late or just finish matching all payemnts
134             If _
                    rsAmortizationSchedule.RecordCount _
                    >= 1 Then
136                 rsPayment!late = False
138                 rsPayment!CheckIfLateFinish _
                        = True
140                 rsPayment.Update
                    'Exit For
                Else

                    'test if more that the maturity date if not found in amortization
142                 If rsPayment!Date < _
                        rsPayment!Maturity Then
144                     rsPayment!late = False
146                     rsPayment!CheckIfLateFinish _
                            = True
148                     rsPayment.Update
                    Else
150                     rsPayment!late = True
152                     rsPayment!CheckIfLateFinish _
                            = True
154                     rsPayment.Update
                    End If
                End If

156             rsPayment.MoveNext
            Next

158         rsLoan.MoveNext
        Next

160     MsgBox ( _
            "Thank you we have Finished Processing the Marking of Late payemnts fully paid loans")

        '<EhFooter>
        Exit Sub

MarkLatePaymentsBasedOnPaymentTable_Err:
        ErrReport Err.Description, _
            "Please call brayan immediately 0915-891-8530 LendingClientV2.mdlCreditScore.MarkLatePaymentsBasedOnPaymentTable", _
            Erl

        Resume Next

        '</EhFooter>

End Sub

Private Sub MarkingFullyPaid2()

    'improve speed and finding the one truth.
    'We will base late payments encoded if date payment is greater > than maturity date then late = true
    'No need to generate amortization table and select from it and match give diffenrence
    'Access old loan, payment and customer balance
    If rsPayment.State = 1 Then rsPayment.Close
    rsPayment.Open _
        " Select * from tblPayment where  (status = 'Full Paid' OR status = 'Good') AND LoanID =  " _
        & rsLoan!LoanID & " order by date asc "

    Dim LoanPaymentCount As Integer

    LoanPaymentCount = rsPayment.RecordCount

    Dim forLoop As Integer

    DoEvents

    For forLoop = 1 To LoanPaymentCount

        'Debug.Print forLoop, rsPayment!Date, rsPayment!maturity, rsPayment!late, rsLoan!LoanID, rsLoan!code, rsLoan.RecordCount
        'test if more that the maturity date if not found in amortization
        If rsPayment!Date < rsPayment!Maturity _
            Then
            rsPayment!late = False
            rsPayment!CheckIfLateFinish = True
            rsPayment.Update
        Else
            rsPayment!late = True
            rsPayment!CheckIfLateFinish = True
            rsPayment.Update
        End If

        rsPayment.MoveNext
    Next

End Sub

Private Sub MarkingFullyPaid()

        '<EhHeader>
        On Error GoTo MarkingFullyPaid_Err

        '</EhHeader>
        'Access old loan, payment and customer balance
100     If rsPayment.State = 1 Then _
            rsPayment.Close
102     rsPayment.Open _
            " Select * from tblPayment where  (status = 'Full Paid' OR status = 'Good') AND LoanID =  " _
            & rsLoan!LoanID & _
            " order by date asc "

        Dim LoanPaymentCount As Integer

104     LoanPaymentCount = rsPayment.RecordCount

        Dim forLoop As Integer

        'generate amortization schedule based on current loan
106     Call DisclosureAll

        DoEvents

108     For forLoop = 1 To LoanPaymentCount

110
            'Debug.Print forLoop, rsPayment!Date, rsPayment!maturity, rsPayment!late, rsLoan!LoanID, rsLoan!code, rsLoan.RecordCount
            'search in amortization schedule
112         If rsAmortizationSchedule.State = 1 _
                Then _
                rsAmortizationSchedule.Close
114         rsAmortizationSchedule.Open _
                "Select * from tblAmortizationSchedule where date =  #" _
                & rsPayment!Date & "# "

            'if matched the not late if not match then late
            'If pastdue then all other payments is late or just finish matching all payemnts
116         If _
                rsAmortizationSchedule.RecordCount _
                >= 1 Then
                'FOUND PAYMENT DATE IN AMORT TABLE
118             rsPayment!late = False
                rsPayment!CheckIfLateFinish = True
120             rsPayment.Update
                'Exit For
            Else

                'test if more that the maturity date if not found in amortization
122             If rsPayment!Date < _
                    rsPayment!Maturity Then
124                 rsPayment!late = False
                    rsPayment!CheckIfLateFinish _
                        = True
126                 rsPayment.Update
                Else
128                 rsPayment!late = True
                    rsPayment!CheckIfLateFinish _
                        = True
130                 rsPayment.Update
                End If
            End If

132         rsPayment.MoveNext
        Next

        '<EhFooter>
        Exit Sub

MarkingFullyPaid_Err:
        ErrReport Err.Description, _
            "Please call brayan immediately 0915-891-8530 LendingClientV2.mdlCreditScore.MarkingFullyPaid", _
            Erl

        Resume Next

        '</EhFooter>

End Sub

Public Sub MarkLatePaymentsBasedOnPaymentTable2()
    Call Customer
    Call Loan
    Call payment
    Call AmortizationSchedule

    'Soloution Marking LOANS FULLY PAID loans VERSION 2
    Dim ctr As Double

    ' Access Loan Table
    ' for loan and payments table basis for auditing
    If rsLoan.State = 1 Then rsLoan.Close
    'all records in loan table
    rsLoan.Open _
        " Select * from tblLoan where ( status = 'Full Paid' or status = 'Good') order by loanid ASC  "
    rsLoan.MoveFirst

    '----------------------------------------------------------------------------------------------------------
    Dim PauseTime, Start, Finish, TotalTime

    Start = Timer

    'loan________________________________________________________________________________________________
    For ctr = 1 To rsLoan.RecordCount

        'Debug.Print ctr, rsLoan.RecordCount
        Dim LoanID As Long

        'get loan id for basis for all payments that are fully paid in status
        LoanID = rsLoan!LoanID
        frm_Customer.Print ctr, _
            rsLoan.RecordCount, Start, Round(( _
            ctr / rsLoan.RecordCount) * 100) & _
            " %", TotalTime / 60 & "mins"
        Call MarkingFullyPaid2
        rsLoan.MoveNext
        frm_Customer.Cls
        Finish = Timer    ' Set end time.
        TotalTime = Finish - Start
    Next

    'loan________________________________________________________________________________________________
    MsgBox ( _
        "Thank you we have Finished Processing the Marking of Late payemnts fully paid loans")
    '-----------------------------------------------------------------
    Finish = Timer    ' Set end time.
    TotalTime = Finish - Start    ' Calculate total time.
    MsgBox "Paused for " & TotalTime & " seconds"
End Sub

Public Sub MakeLatePerPayment()

    'used in payemnt for to make encoded payment if late
    If rsPayment!Date <= rsPayment!Maturity Then
        rsPayment!late = False
        'rsPayment!CheckIfLateFinish = True
        'rsPayment.Update
    Else
        rsPayment!late = True
        'rsPayment.Update
        'rsPayment!CheckIfLateFinish = True
    End If

End Sub
