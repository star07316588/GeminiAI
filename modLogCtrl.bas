
'================================================================================
' Sub: LogTrace()
'--------------------------------------------------------------------------------
' Description:  This routine is to be called to do logging to the log file
'               specified by the oLogCtrl object.
'--------------------------------------------------------------------------------
' Author:       Sheu Hau Chow (SHChow), eBworx Limited 2000/12/13
'--------------------------------------------------------------------------------
' Parameters:
'................................................................................
' ARGUMENTS
'   sTraceMsg           (I) Message to be logged
'   oLogCtrl            (I) ref. to log control object
'   enmLogLevel         (I) [OPTIONAL] verbosity level of message (default = 1)
'   sModuleID           (I) [OPTIONAL] module id for each module
'   sProcID             (I) [OPTIONAL] procedure id for each procedure
'
' NON-LOCAL ARGS
'
'--------------------------------------------------------------------------------
' Revision History:
'................................................................................
' [REV 01] <AuthorName>, <CompanyName> <YYYY/MM/DD>
' 1) <Description goes here...>
'    <Line 2...>
'
'================================================================================
Public Sub LogTrace(ByRef sTraceMsg As String, oLogCtrl As Object, Optional enmLogLevel As eLogStyle = LS_LOGLEVEL_1, Optional sModuleID As String, Optional sProcName As String)
On Error GoTo ExitHandler:
Const MAX_LOG_LEN As Long = 1500
Dim sProcID     As String
Dim typErrInfo  As tErrInfo
Dim sMsgToLog   As String
Dim sSource     As String
Dim lOrigLen    As Long
'----
' Init
'----
    sProcID = "LogTrace"

'----
' Condition Checking
'----
    ' check if the log ctrl object is valid
    If oLogCtrl Is Nothing Then
        GoTo ExitHandler
    End If
    
'----
' Action
'----
    ' <Put your Action codes here>...
    ' Modified by Samson on 20261221: 強制限制寫入長度，封鎖底層 LogIt 斷行膨脹風險
    lOrigLen = Len(sTraceMsg)
    If lOrigLen > MAX_LOG_LEN Then
        sMsgToLog = Left$(sTraceMsg, MAX_LOG_LEN) & " ...[Truncated, OrigLen=" & lOrigLen & "]"
    Else
        sMsgToLog = sTraceMsg
    End If

    If Len(sModuleID) > 0 And Len(sProcName) > 0 Then
        sSource = sModuleID & "." & sProcName
    ElseIf Len(sModuleID) > 0 Then
        sSource = sModuleID
    ElseIf Len(sProcName) > 0 Then
        sSource = sProcName
    Else
        sSource = ""
    End If

    Call oLogCtrl.LogIt(enmLogLevel, sSource, sMsgToLog)
    Exit Sub
    
'----
' Done
'----

ExitHandler:
    ' NOTE 1:
    ' MUST CALL GetErrInfo() here first before another action
    Call GetErrInfo(msMODULE_ID, sProcID, typErrInfo, Erl)
    ' <Your cleaning up codes goes here...>
ErrorHandler:
    If typErrInfo.lErrNumber Then
        ' NOTE 2:
        ' If you have custom handling of some errors, please
        ' UN-REMARED the following Select Case block!
        ' Also, modify if neccessarily!!!
        '---- Start of Select Case Block ----
        Select Case typErrInfo.lErrNumber
        '   Case ERR_MBX_CONNECTION_ERROR
               ' Retry code goes here...
           Case Else
                typErrInfo.sUserText = "Fail to execute application, please call IT support!!" & vbCrLf & _
                                        "程式執行失敗, 請洽IT人員處理"
        End Select
        '---- Start of Select Case Block ----
        On Error GoTo ExitHandler:
        Call HandleError(True, typErrInfo)
    End If
End Sub
