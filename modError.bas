Public Sub GetErrInfo(ByRef sModuleID As String, ByRef sProcID As String, ByRef typErrInfo As tErrInfo, Optional lglERRLineNo As Long = 0)
    Const MAX_ERR_LEN As Long = 500
    Dim lOrigLen As Long

    With typErrInfo
        .sErrModuleID = sModuleID
        .sErrProcID = sProcID
        .lErrLineNo = lglERRLineNo
        .lErrNumber = Err.Number
        ' Modified by Samson on 20261221: 源頭截斷超長錯誤訊息，避免下游寫 Log 觸發底層 LogIt 膨脹
        lOrigLen = Len(Err.Description)
        If lOrigLen > MAX_ERR_LEN Then
            .sErrDescription = Left$(Err.Description, MAX_ERR_LEN) & " ...[Truncated, OrigLen=" & lOrigLen & "]"
        Else
            .sErrDescription = Err.Description
        End If
        .sErrSource = Err.Source
    End With
    Err.Clear
End Sub

Public Sub LogProcOut(ByRef sModuleID As String, ByRef sProcName As String, ByRef typErrInfo As tErrInfo, ByRef oLogCtrl As Object)
On Error GoTo ExitHandler:
Dim sProcID As String
Dim lTimelapsed As Long
Dim asProcIDTokens() As String

'----
' Init
'----
    sProcID = "LogProcOut"

'----
' Condition Checking
'----
    ' <Put your condition checking codes here>...
    If oLogCtrl Is Nothing Then
        GoTo ExitHandler
    End If

'----
' Action
'----
    asProcIDTokens = Split(sProcName, ".")
    If UBound(asProcIDTokens) = -1 Then
        ' Trace normal without any time lapsed computed
        If typErrInfo.lErrNumber <> 0 Then
            Call oLogCtrl.LogIt(glLOG_PROC, sModuleID & "." & sProcName, "Completed with Error!")
        Else
            Call oLogCtrl.LogIt(glLOG_PROC, sModuleID & "." & sProcName, "Completed OK!")
        End If
    Else
        ' <Put your Action codes here>...
        If IsNumeric("&H" & UBound(asProcIDTokens)) Then
            ' Procedure ID is formatted: Trace normal without any time lapsed computed
            Dim sBegin As String
            Dim sNow As String
            
            sBegin = "&H" & asProcIDTokens(UBound(asProcIDTokens()))
            sNow = "&H" & ApGetTimeLapsed
            lTimelapsed = sNow - sBegin
            If typErrInfo.lErrNumber <> 0 Then
                Call oLogCtrl.LogIt(glLOG_PROC, sModuleID & "." & sProcName, "Completed with Error in '" & lTimelapsed & "' ms!")
            Else
                Call oLogCtrl.LogIt(glLOG_PROC, sModuleID & "." & sProcName, "Completed OK in '" & lTimelapsed & "' ms!")
            End If
        Else
            ' Procedure ID is not formatted: Trace normal without any time lapsed computed
            If typErrInfo.lErrNumber <> 0 Then
                Call oLogCtrl.LogIt(glLOG_PROC, sModuleID & "." & sProcName, "Completed with Error!")
            Else
                Call oLogCtrl.LogIt(glLOG_PROC, sModuleID & "." & sProcName, "Completed OK!")
            End If
        End If
    End If
'----
' Done
'----

ExitHandler:
    ' NOTE 1:
    ' MUST CALL GetErrInfo() here first before another action
    If Err Then
        Debug.Print "LogProcOut Error LineNo: " & Erl
        Debug.Print "Err: " & Err.Description
        Err.Clear
        Resume Next
    End If
    Erase asProcIDTokens()
    
    ' <Your cleaning up codes goes here...>
ErrorHandler:

End Sub
