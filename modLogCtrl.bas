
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
Dim sProcID As String
Dim typErrInfo As tErrInfo
Dim sMsgToLog As String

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
    sMsgToLog = sTraceMsg
    
    If Len(sModuleID) > 0 And Len(sProcName) > 0 Then
        ' both info are available then
        Call oLogCtrl.LogIt(enmLogLevel, sModuleID & "." & sProcName, sMsgToLog)
    ElseIf Len(sModuleID) > 0 And Len(sProcName) = 0 Then
        Call oLogCtrl.LogIt(enmLogLevel, sModuleID, sMsgToLog)
    ElseIf Len(sModuleID) = 0 And Len(sProcName) > 0 Then
        Call oLogCtrl.LogIt(enmLogLevel, sProcName, sMsgToLog)
    Else
        Call oLogCtrl.LogIt(enmLogLevel, "", sMsgToLog)
    End If
    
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
