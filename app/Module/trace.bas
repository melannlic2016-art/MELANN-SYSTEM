Attribute VB_Name = "Module1"
' MCsVlgTracing - PLEASE DO NOT DELETE THIS LINE
'                 AND DO NOT ALTER THE METHOD NAMES IN ANY WAY
'CSEH: Skip
Option Explicit
Declare Function apiCopyFile _
        Lib "kernel32" _
        Alias "CopyFileA" (ByVal lpExistingFileName As String, _
                           ByVal lpNewFileName As String, _
                           ByVal bFailIfExists As Long) As Long

' Specify the position where the tracing instructions are inserted
Public Enum ProcPosition

    ProcEnter
    ProcExit
    ProcInside

End Enum

' Variable which contains a reference to AxTools Visual Logger
'Private m_oVLogger As VisualLogger
'
'' Parameters for Visual Logger main call
'Private m_Color    As ItemColor
'
'Private m_Bold     As Boolean
'
'Private m_Indent   As Long
'
'Public Const E_ERR_CS_TRACING_INIT = vbObjectError + 1263
'
'Private Const S_ERR_CS_TRACING_INIT = "Could not initiate tracing"

'
'
'Sub length()
'
'        '<EhHeader>
'        On Error GoTo length_Err
'
'        'TxtLog "Entered length"
'        '</EhHeader>
'100     If Len(txtCode.Text) = 1 Then
'102         lblCount.Caption = "0000" + txtCode.Text
'104         txtCode.Text = lblCount.Caption
'106     ElseIf Len(txtCode.Text) = 2 Then
'108         lblCount.Caption = "000" + txtCode.Text
'110         txtCode.Text = lblCount.Caption
'112     ElseIf Len(txtCode.Text) = 3 Then
'114         lblCount.Caption = "00" + txtCode.Text
'116         txtCode.Text = lblCount.Caption
'118     ElseIf Len(txtCode.Text) = 4 Then
'120         lblCount.Caption = "0" + txtCode.Text
'122         txtCode.Text = lblCount.Caption
'        End If
'
'        '<EhFooter>
'        'TxtLog "Exited length"
'        Exit Sub
'
'length_Err:
'        ErrReport Err.Description, "LendingClientV2.frm_payment.length" & "--->" & txtOR.Text & "/" & txtLoanID.Text & "/" & lblCuCode.Caption, Erl
'
'        Resume Next
'
'        '</EhFooter>
'
'End Sub
Public Sub backupAll()
        'make a backup before login
100     Load frmBackupDB
102     frmBackupDB.BACKUP
104     Unload frmBackupDB
End Sub

' Member      : AxCsInitiateTrace
' Description : Instantiate the Visual Logger reference
'Public Sub AxCsInitiateTrace()
'
'    Static bErrReported As Boolean
'
'    On Error GoTo hErr
'
'    On Error Resume Next
'
'    ' Instantiate a new Visual Logger client
'    Set m_oVLogger = New VisualLogger
'
'    On Error GoTo hErr
'
'    If m_oVLogger Is Nothing Then
'        If Not bErrReported Then
'            bErrReported = True
'            Err.Raise E_ERR_CS_TRACING_INIT + 1, "AxCsInitiateTrace", "Could not create Visual Logger object. " & "Please check the AxTools Visual Logger COM server validity."
'        End If
'
'        Exit Sub
'
'    End If
'
'    ' Instantiate a new Visual Logger client
'    Set m_oVLogger = New VisualLogger
'    ' Register the new client to the server
'    m_oVLogger.Register "LendingClientV2"
'    m_oVLogger.IndentSize = 1
'    ' Initialize fields
'    m_Indent = 0
'    m_Color = -1
'    m_Bold = False
'
'    Exit Sub
'
'hErr:
'    Err.Raise E_ERR_CS_TRACING_INIT, "AxCsInitiateTrace", S_ERR_CS_TRACING_INIT
'End Sub

' Member      : AxCsTerminateTrace
' Description : Used for cleaning purposes
'Public Sub AxCsTerminateTrace()
'    Set m_oVLogger = Nothing
'End Sub

' Member      : AxCsTrace
' Description : Send information to the Visual Logger window regarding the current method being processed
' Parameters  : ProjectName   - Name of the project which contains the method
'               ComponentName - Name of the component which contains the method
'               MemberName    - Name of the method being processed
'               TracePosition - Indicates the position within method body, either at start, at exit
'                               or inside it, where the AxCsTraceWatch method is called
' Notes       : For inside-member calls of AxCsTrace method, you can use the ProjectName
'               parameter to send tracing information.
'Public Sub AxCsTrace(ByVal ProjectName As String, _
'                     Optional ByVal ComponentName As String = "", _
'                     Optional ByVal MemberName As String = "", _
'                     Optional ByVal TracePosition As ProcPosition = ProcInside)
'
'    Dim sTemp As String
'
'    ' Make sure that tracing is initiated
'    If m_oVLogger Is Nothing Then AxCsInitiateTrace
'
'    ' The color, bold state and suffix can be customized below
'    If TracePosition = ProcEnter Then
'        m_Color = Default
'        m_Bold = False
'        sTemp = " - enter"
'    ElseIf TracePosition = ProcExit Then
'        m_Color = Default
'        m_Bold = False
'        sTemp = " - exit"
'    Else
'        m_Color = Default
'        m_Bold = False
'        sTemp = ""
'    End If
'
'    ' Decrease the indent for the current level of tracing information
'    If TracePosition = ProcExit Then
'        m_Indent = m_Indent - 4
'    End If
'
'    If Not (TracePosition = ProcInside) Then
'        sTemp = ProjectName & "." & ComponentName & "." & MemberName & sTemp
'    Else
'        sTemp = ProjectName
'    End If
'
'    ' Add tracing information to the Visual Logger window
'    ' We have to use On Error Resume Next in order to prevent error -2147418107
'    ' from COM/DCOM ("It is illegal to call out while inside message filter.")
'    ' when tracing timers or message hooks.
'    On Error Resume Next
'
'    m_oVLogger.AddEntry sTemp, m_Color, m_Bold, m_Indent
'
'    ' Increase the indent for the next level of tracing information
'    If TracePosition = ProcEnter Then
'        m_Indent = m_Indent + 4
'    End If
'
'End Sub

' Member      : VLogger
' Description : Get the m_oVLogger object
'Public Property Get VLogger() As VisualLogger
'
'    If m_oVLogger Is Nothing Then AxCsInitiateTrace
'    Set VLogger = m_oVLogger
'End Property

' Member      : AxCsDumpParamValue
' Description : Returns a formatted information about each method parameter
' Parameters  : sParamName    - Parameter name
'               vParamValue   - Parameter value
Public Function AxCsDumpParamValue(sParamName As String, vParamValue As Variant) As String

    Dim sRet$

    If IsObject(vParamValue) Then
        sRet = "Object"
    ElseIf IsArray(vParamValue) Then
        sRet = "Array"
    Else

        On Error Resume Next

        sRet = CStr(vParamValue)

        If Err.Number <> 0 Then
            sRet = "Not determined"
        Else

            If Len(sRet) > 13 Then sRet = Left$(sRet, 10) & "..."
        End If
    End If

    AxCsDumpParamValue = sParamName & ": [" & sRet & "]"
End Function
