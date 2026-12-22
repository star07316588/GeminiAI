Option Explicit

Private Const msMODULE_ID As String = "frmCPLotStartServer"

'**********
' Variable Declaration
'**********
Private moCwMbx     As Object
Private moFwCAT     As Object
Private moFwMDL     As Object
Private moFwOPR     As Object
Private moFwPRP     As Object
Private moFwWF      As Object
Private moFwWIP     As Object
Private moProRawSql As Object
Private moAppLog    As Object

Private msRuleName  As String
Private msLotId     As String
Private msEqpId     As String
Private msEngCostNo As String
Private msAutoConnection  As String
Private mbRestarting As Boolean 'Add by Samson for fix error 91 20261216
  

Private miResult    As Integer

Private msType      As String

Private miSockets As Integer

Private mlTimer
'Add by Rubio on 20250627 For #210818 修改 CP Auto Lotstart 自動重啟異常Alarm mail 機制
Private msReceiveTime                    As String
Private msReceiveConnectionClosedTime    As String

'**********
' Constant Declaration
'**********
'-----
' Spread spdLotList
'-----
Private Const msSpdList_Status                  As String = "Status"
Private Const msSpdList_ClientIP                As String = "Client IP"
Private Const msSpdList_ClientIndex             As String = "Index"

Private Const miSpdList_Status                  As Integer = 1
Private Const miSpdList_ClientIndex             As Integer = 2
Private Const miSpdList_ClientIP                As Integer = 3

'------
' Spread spdTrackInInfo
' 此資料為方便使用frmLotStartInfo的spdTrackInInfo, 在此frmCPLotStartServer不存在Spread
' 請確保與frmLotStartInfo的資料一致
'------
Private Const miSPDTRACKININFO_LOT_ID                 As Integer = 1
Private Const miSPDTRACKININFO_IPN                    As Integer = 2
Private Const miSPDTRACKININFO_STEP                   As Integer = 3
Private Const miSPDTRACKININFO_ERUN_TIC_NO            As Integer = 4
Private Const miSPDTRACKININFO_PGNAME                 As Integer = 5
Private Const miSPDTRACKININFO_PROC_TIME              As Integer = 6
Private Const miSPDTRACKININFO_PROC_TIME_UNIT         As Integer = 7
Private Const miSPDTRACKININFO_TEMP                   As Integer = 8
Private Const miSPDTRACKININFO_DOCTYPE                As Integer = 9
Private Const miSPDTRACKININFO_ASSIGNPROBECARD        As Integer = 10
Private Const miSPDTRACKININFO_ASSIGNSUBSYSTEM        As Integer = 11
Private Const miSPDTRACKININFO_TIMESTAMP              As Integer = 12                   'Add by Weilun on 20220314 for Req.為AutoCPLotServer設計資料存取物件, 以取代使用Spread造成的異常

Private Const gsEVENT_TYPE_AGV_LS_ERROR As String = "AGVLotStartError" 'Add by Weilun on 20211216 for Project.BE 工業 3.5 Phase 39 - CP AGV導入專案 - 建立 AGV 派工 & Status 監控系統

Public Property Let LotID(sLotID As String)
    On Error Resume Next
    msLotId = sLotID
End Property
Public Property Let EqpID(sEqpID As String)
    On Error Resume Next
    msEqpId = sEqpID
End Property
Public Property Let QueryType(sType As String)
    On Error Resume Next
    msType = sType
End Property


Public Property Set FwCATControl(oFwCAT As Object)
    On Error Resume Next
    Set moFwCAT = oFwCAT
End Property
Public Property Set FwWFControl(oFwWF As Object)
    On Error Resume Next
    Set moFwWF = oFwWF
End Property
Public Property Set FwOPRControl(oFwOPR As Object)
    On Error Resume Next
    Set moFwOPR = oFwOPR
End Property
Public Property Set FwMDLControl(oFwMDL As Object)
    On Error Resume Next
    Set moFwMDL = oFwMDL
End Property
Public Property Set FwPRPControl(oFwPRP As Object)
    On Error Resume Next
    Set moFwPRP = oFwPRP
End Property
Public Property Set FwWIPControl(oFwWIP As Object)
    On Error Resume Next
    Set moFwWIP = oFwWIP
End Property
Public Property Set CwMbxControl(oCwMbx As Object)
    On Error Resume Next
    Set moCwMbx = oCwMbx
End Property
Public Property Set ProRawSqlControl(oProRawSqlControl As Object)
    On Error Resume Next
    Set moProRawSql = oProRawSqlControl
End Property
Public Property Set MainTraceLog(oLogCtrl As Object)
    On Error Resume Next
    Set moAppLog = oLogCtrl
End Property

Public Property Let RuleName(sRuleName As String)
    On Error Resume Next
    msRuleName = sRuleName
End Property

Public Property Let AutoConnection(sAutoConnection As String)
    On Error Resume Next
    msAutoConnection = sAutoConnection
End Property


Private Sub ResetFwControls()
'**************************************************
'**************************************************
    On Error Resume Next
    Set moCwMbx = Nothing
    Set moFwCAT = Nothing
    Set moFwMDL = Nothing
    Set moFwOPR = Nothing
    Set moFwPRP = Nothing
    Set moFwWF = Nothing
    Set moFwWIP = Nothing
    Set moProRawSql = Nothing
    Set moAppLog = Nothing

End Sub
Public Property Get Result() As Integer
'**************************************************
'**************************************************
    On Error Resume Next
    Result = miResult

End Property

Private Sub cmdClose_Click()
    On Error Resume Next
    miResult = vbCancel
    Me.Hide
End Sub
Private Sub cmdStart_Click()
Dim sMsg As String

    'Modified by Samson on 20261214 for LogTrace
    miSockets = 0
    tcpServer.Item(miSockets).LocalPort = txtPort
    sMsg = "[ServerStart] Listen to Port:" & tcpServer(miSockets).LocalPort
    txtComment.Text = sMsg
    Call LogTrace(sMsg, moAppLog)
    tcpServer.Item(miSockets).Listen
    DoEvents
    
    cmdStart.Enabled = False
    
    Timer1.Interval = 60000 '60 sec
    Timer1.Enabled = True
End Sub

Private Sub Form_Load()
'**************************************************
'**************************************************
    On Error Resume Next
    miResult = vbCancel
    Call ResetFwControls
    
End Sub

Private Sub Form_Unload(Cancel As Integer)
    On Error Resume Next
    Call ResetFwControls
End Sub
'================================================================================
' Function: Init()
'--------------------------------------------------------------------------------
' Description:  <Type your function description here...>
'--------------------------------------------------------------------------------
' Author:       Ivan, CIT 2001/01/14
'--------------------------------------------------------------------------------
' Parameters:
'................................................................................
' ARGUMENTS
'   oLogCtrl            (I) [Optional] Valid reference to a object object
'   Argument2           (I) <Description goes here...>
'   Argument3           (O) <Description goes here...>
'
' NON-LOCAL ARGS
'   NonLoc1         (I) <Description goes here...>
'   NonLoc2         (I) <Description goes here...>
'
' RETURN TYPE
'   Boolean         (R) True/False
'
'--------------------------------------------------------------------------------
' Revision History:
'................................................................................
' [REV 01] <AuthorName>, <CompanyName> <YYYY/MM/DD>
' 1) <Description goes here...>
'    <Line 2...>
'
' [REV 02] <AuthorName>, <CompanyName> <YYYY/MM/DD>
' 1) <Description goes here...>
'    <Line 2...>
'
'================================================================================
Public Function Init() As Boolean
On Error GoTo ExitHandler:
Dim sProcID As String
Dim typErrInfo As tErrInfo
Dim oLots      As FwLots
Dim oLot       As FwLot
'----
' Init
'----
    sProcID = "Init"
    Init = True
    mbRestarting = False 'Add by Samson for fix error 91 20261216
    Call LogProcIn(msMODULE_ID, sProcID, moAppLog) '"Entering Function...", oLogCtrl, glLOG_PROC, msMODULE_ID, sProcID)

'----
' Condition Checking
'----
    ' <Put your condition checking codes here>...

'----
' Action
'----
    
    Me.txtHostIP.Text = tcpServer.Item(0).LocalIP
    Me.txtPort = "5002"
    
    With spdClientList
        .MaxCols = 3
        .MaxRows = 0
        .SetText miSpdList_Status, 0, msSpdList_Status
        .SetText miSpdList_ClientIndex, 0, msSpdList_ClientIndex
        .SetText miSpdList_ClientIP, 0, msSpdList_ClientIP
        
        .Col = miSpdList_ClientIndex
        .Row = -1
        .BackColor = &HC0C0C0
        .CellType = CellTypeInteger
        .Lock = True
        
        .Col = miSpdList_ClientIP
        .Row = -1
        .BackColor = &HC0C0C0
        .CellType = CellTypeStaticText
         
        .Col = miSpdList_Status
        .Row = -1
        .BackColor = &HC0C0C0
        .CellType = CellTypeStaticText

    End With
    
    'ADD BY RUBIO ON 20240927 #193625 自動轉帳-建立自動重啟及自動重啟的Re-try機制- AutoCPLotStartServer
    If msAutoConnection = "1" Then
        'start button auto
        Timer2.Enabled = True
        Timer2.Interval = 5000
        Timer3.Enabled = True
        Timer3.Interval = 5000
    End If
'----
' Done
'----

ExitHandler:
    ' NOTE 1:
    ' MUST CALL GetErrInfo() here first before another action
    Call GetErrInfo(msMODULE_ID, sProcID, typErrInfo, Erl)
    Call LogProcOut(msMODULE_ID, sProcID, typErrInfo, moAppLog)
    ' <Your cleaning up codes goes here...>

ErrorHandler:
    If typErrInfo.lErrNumber Then
        ' NOTE 2:
        ' If you have custom handling of some Errors, please
        ' UN-REMARED the following Select Case block!
        ' Also, modify if neccessarily!!!
        '---- Start of Select Case Block ----
        Select Case typErrInfo.lErrNumber
            Case glERR_INVALIDOBJECT
                ' Retry code goes here...
            Case Else
                typErrInfo.sUserText = "Fail to execute application, please call IT support!!" & vbCrLf & _
                                        "程式執行失敗, 請洽IT人員處理"
        End Select
        '---- Start of Select Case Block ----
        Init = False
        On Error GoTo ExitHandler:
        Call HandleError(False, typErrInfo, , moAppLog)
        Call RestartMain
    End If
End Function

Private Sub tcpServer_Close(Index As Integer)
If mbRestarting Then Exit Sub
On Error GoTo ErrorHandling
Dim sMsg As String
    tcpServer(Index).Close
    ' 在 tcpServer_Close 中：
    sMsg = "Connection Closed: " & tcpServer(Index).RemoteHostIP & _
       " ,SocketIdx:" & Index & _
       " ,UBound:" & tcpServer.UBound
    Call LogTrace(sMsg, moAppLog)
    txtComment = sMsg & vbNewLine & txtComment
    DoEvents

    Call refreshClientList
    
    'Add by Rubio on 20250627 For #210818 修改 CP Auto Lotstart 自動重啟異常Alarm mail 機制
    If msReceiveTime <> "" Then
        msReceiveConnectionClosedTime = GetCurrentTime(moAppLog, moProRawSql)
        Call UpdateMesRunRuleHist(moAppLog, moProRawSql, msRuleName, "Auto", msReceiveTime, "SYS", msReceiveConnectionClosedTime)
    End If
    
'Add by Weilun on 20201222 for ReqNo.BE#202000478 <start>
ErrorHandling:
    If Err.Number <> 0 Then
        sMsg = "Error:" & Err.Description
        On Error GoTo -1
        On Error Resume Next
        txtComment = sMsg & vbNewLine & txtComment
        Call LogTrace(sMsg, moAppLog)
    End If
'Add by Weilun on 20201222 for ReqNo.BE#202000478 <end>
End Sub

Private Sub tcpServer_ConnectionRequest(Index As Integer, ByVal requestID As Long)
If mbRestarting Then Exit Sub
On Error GoTo ErrorHandling
Dim sMsg As String
Dim lIdx As Long
Dim bIsFound As Boolean
Dim iSockets As Integer

    sMsg = "Connection from " & tcpServer(Index).RemoteHostIP & " ,Client ID:" & requestID
    If Index = 0 Then
        If tcpServer.UBound = 0 Then
            iSockets = 1
        Else
            bIsFound = False
            For lIdx = 1 To tcpServer.UBound
                If Not (tcpServer(lIdx) Is Nothing) Then
                    'Copy from AutoPackingServer, Modify by Weilun on 20201222 for ReqNo.BE#202000478,改為只要不是 Connecting或Connected就unload掉
                    'If tcpServer(lIdx).State = sckClosing Or tcpServer(lIdx).State = sckClosed Then
                    If Not (tcpServer(lIdx).State = sckConnecting Or tcpServer(lIdx).State = sckConnected) Then
                        Unload tcpServer.Item(lIdx)
                        iSockets = lIdx
                        bIsFound = True
                        DoEvents
                        Exit For
                    End If
                Else
                    iSockets = lIdx
                    bIsFound = True
                End If
            Next
            If bIsFound = False Then
                iSockets = tcpServer.UBound + 1
            End If
        End If
        
        Load tcpServer(iSockets)
        tcpServer.Item(iSockets).LocalPort = txtPort
        tcpServer.Item(iSockets).Accept requestID
        'Modified by Samson on 20261214 for LogTrace
        sMsg = "Connection from " & tcpServer(iSockets).RemoteHostIP & _
       " ,Client ID:" & requestID & _
       " ,SocketIdx:" & iSockets & _
       " ,UBound:" & tcpServer.UBound
        txtComment = sMsg & vbNewLine & txtComment
        DoEvents
        Call LogTrace(sMsg, moAppLog)
        If tcpServer.Item(iSockets).State = sckConnected Then 'Add by Weilun on 20201230 for ReqNo.BE#202000478 fix
            tcpServer(iSockets).SendData "Connect OK,ID:" & requestID
        Else
            Call LogTrace("Connect already close.", moAppLog) 'Add by Weilun on 20201230 for ReqNo.BE#202000478 fix
        End If
        Call refreshClientList
    End If

'Add by Weilun on 20201222 for ReqNo.BE#202000478 <start>
ErrorHandling:
    If Err.Number <> 0 Then
        sMsg = "Error:" & Err.Description
        On Error GoTo -1
        On Error Resume Next
        txtComment = sMsg & vbNewLine & txtComment
        Call LogTrace(sMsg, moAppLog)
    End If
'Add by Weilun on 20201222 for ReqNo.BE#202000478 <end>
End Sub
'Modified by Samson for fix error 91 20261216
Private Sub tcpServer_DataArrival(Index As Integer, ByVal bytesTotal As Long)
On Error GoTo ErrorHandling
Dim sData As String
Dim sMsg As String
Dim sRtnMsg As String
Dim vMsg As Variant
Dim sType As String
Dim sLotID As String
Dim sUserID As String
Dim sUserPW As String
Dim errMsg As String, errNum As Long
Dim sErrMsg As String
Dim sInitCheck As String
Dim sEqID As String
Dim sWaferID As String
Dim bLoggedIn As Boolean
Dim lErrNum As Long
Dim sErrDesc As String

    ' 若已在重啟流程中，直接跳出
    If mbRestarting Then Exit Sub

    If Len(txtComment.Text) > 60000 Then txtComment.Text = ""
    bLoggedIn = False
    
    With tcpServer(Index)
        .GetData sData, vbString
        sData = Replace(sData, vbNewLine, "")
        vMsg = Split(sData, ",")
        
        If UBound(vMsg) >= 0 Then sType = vMsg(0)
        
        If UBound(vMsg) >= 3 Then
            sUserID = vMsg(1)
            sUserPW = vMsg(2)
            sLotID = vMsg(3)
            sMsg = "Receive [Idx:" & Index & "]:" & sType & "," & sUserID & "," & sLotID & " from " & .RemoteHostIP
            txtComment = sMsg & vbNewLine & txtComment
            Call LogTrace(sMsg, moAppLog)
            
            msReceiveTime = GetCurrentTime(moAppLog, moProRawSql)
            Call InsertMesRunRuleHist(moAppLog, moProRawSql, msRuleName, "Auto", msReceiveTime, "SYS")
        Else
            sErrMsg = "Format Error"
            Call LogTrace("Receive [Idx:" & Index & "] Format Error! RawLen=" & Len(sData) & ", Type=" & sType & " from " & .RemoteHostIP, moAppLog)
            sRtnMsg = SetXMLTag("FLAG", sType) & _
                      SetXMLTag("PF", "F") & _
                      SetXMLTag("LOTID", "") & _
                      SetXMLTag("FAILREASON", sErrMsg)
            GoTo Send
        End If
        
        ' 僅在 Login 區塊局部使用 Resume Next
        On Error Resume Next
        Call moFwOPR.Login(Trim$(sUserID), Trim$(sUserPW))
        errNum = Err.Number
        errMsg = Err.Description
        Err.Clear
        On Error GoTo ErrorHandling
        
        If errNum <> 0 Then
            Call LogTrace("Login Failed [Idx:" & Index & "]: User=" & sUserID & ", ErrNum=" & errNum & ", Desc=" & errMsg, moAppLog)
            If errNum = 4401 Then
                sErrMsg = "您的密碼已過期, 請提需求重新申請權限." & vbNewLine & _
                            "Your password had expired, Pls issue the new request."
            Else
                sErrMsg = errMsg
            End If
            sRtnMsg = SetXMLTag("FLAG", sType) & _
                      SetXMLTag("PF", "F") & _
                      SetXMLTag("LOTID", sLotID) & _
                      SetXMLTag("FAILREASON", sErrMsg)
        Else
            bLoggedIn = True
            sInitCheck = InitCheck(sLotID)
            If mbRestarting Then Exit Sub ' InitCheck 若觸發 RestartMain，立刻結束讓 frmMain 重啟
            
            If Trim(sInitCheck) <> "" Then
                Call LogTrace("InitCheck Failed [Lot:" & sLotID & "]: " & sInitCheck, moAppLog)
                sRtnMsg = SetXMLTag("FLAG", sType) & _
                          SetXMLTag("PF", "F") & _
                          SetXMLTag("LOTID", sLotID) & _
                          SetXMLTag("FAILREASON", sInitCheck)
            Else
                Select Case UCase(sType)
                    Case UCase("LotWafer")
                        sRtnMsg = Process_LotWafer(sLotID)
                    Case UCase("LotStart")
                        If UBound(vMsg) >= 5 Then
                            sEqID = vMsg(4)
                            sWaferID = vMsg(5)
                            Call LogTrace("Start Process_LotStart: Lot=" & sLotID & ", Eq=" & sEqID & ", Wafer=" & sWaferID, moAppLog)
                            sRtnMsg = Process_LotStart(sLotID, sEqID, sWaferID)
                        Else
                            sErrMsg = "Format Error"
                            Call LogTrace("LotStart Format Error [Lot:" & sLotID & "], UBound=" & UBound(vMsg), moAppLog)
                            sRtnMsg = SetXMLTag("FLAG", sType) & _
                                      SetXMLTag("PF", "F") & _
                                      SetXMLTag("LOTID", sLotID) & _
                                      SetXMLTag("FAILREASON", sErrMsg)
                        End If
                    Case Else
                        Call LogTrace("Unknown sType [Idx:" & Index & "]: " & sType & ", Lot=" & sLotID, moAppLog)
                End Select
            End If
        End If
        
        ' 若子函式已觸發 RestartMain（物件已清空且 Form 已 Hide），立刻離開讓 frmMain 接手重啟
        If mbRestarting Then Exit Sub
        
        If bLoggedIn Then
            If Not moFwOPR Is Nothing Then
                Call moFwOPR.Logout
            End If
            bLoggedIn = False
        End If

Send:
        sRtnMsg = SetXMLTag("HEADER", sRtnMsg)
        If .State = sckConnected Then
            .SendData sRtnMsg & vbNewLine
        Else
            Call LogTrace("Send Skipped [Idx:" & Index & "]: Socket not connected (State=" & .State & ")", moAppLog)
        End If
    End With
        
    sMsg = "Send [Idx:" & Index & "]:" & sRtnMsg & " to " & tcpServer(Index).RemoteHostIP
    txtComment = sMsg & vbNewLine & txtComment
    Call LogTrace(sMsg, moAppLog)
    Exit Sub

ErrorHandling:
    lErrNum = Err.Number
    sErrDesc = Err.Description
    ' 關鍵：VB6 必須先 On Error GoTo -1 清除作用中錯誤狀態，後續的 On Error Resume Next 才會生效
    On Error GoTo -1
    On Error Resume Next
    
    sMsg = "[tcpServer_DataArrival Error] Idx=" & Index & ", Lot=" & sLotID & ", Err=" & lErrNum & ", Desc=" & sErrDesc
    txtComment = sMsg & vbNewLine & txtComment
    If Not moAppLog Is Nothing Then
        Call LogTrace(sMsg, moAppLog)
    End If
    If bLoggedIn And Not moFwOPR Is Nothing Then
        Call moFwOPR.Logout
        bLoggedIn = False
    End If
End Sub

Private Sub refreshClientList()
On Error GoTo ErrorHandling
Dim sMsg As String
Dim lIdx As Long
Dim sStatus As String

    With spdClientList
        .MaxRows = 0
        For lIdx = 1 To tcpServer.UBound
            If Not (tcpServer(lIdx) Is Nothing) Then
                .MaxRows = .MaxRows + 1
                Select Case tcpServer(lIdx).State
                    Case sckClosed
                        sStatus = "Closed"
                    Case sckClosing
                        sStatus = "Closing"
                    Case sckConnected
                        sStatus = "Connected"
                    Case sckConnecting
                        sStatus = "Connecting"
                    Case sckConnectionPending
                        sStatus = "Connection Pending"
                    Case Else
                        sStatus = "Unknown"
                End Select
                .SetText miSpdList_Status, .MaxRows, sStatus
                .SetText miSpdList_ClientIndex, .MaxRows, lIdx
                .SetText miSpdList_ClientIP, .MaxRows, tcpServer(lIdx).RemoteHostIP
            End If
        Next
        Call .SetCellBorder(0, 0, .MaxCols, .MaxRows, 15, -1, CellBorderStyleSolid)
    End With
    Call ResizeSpdColumn(spdClientList, moAppLog)
'Add by Weilun on 20201222 for ReqNo.BE#202000478 <start>
ErrorHandling:
    If Err.Number <> 0 Then
        sMsg = "Error:" & Err.Description
        txtComment = sMsg & vbNewLine & txtComment
        Call LogTrace(sMsg, moAppLog)
    End If
'Add by Weilun on 20201222 for ReqNo.BE#202000478 <end>
End Sub

'================================================================================
' Function: TrackIn()
'--------------------------------------------------------------------------------
' Description:  <Type your function description here...>
'--------------------------------------------------------------------------------
' Author:       Ivan, CIT 2002-04-18
'--------------------------------------------------------------------------------
' Parameters:
'................................................................................
' ARGUMENTS
'   oLogCtrl            (I) [Optional] Valid reference to a clsLogTraceMsg object
'   Argument2           (I) <Description goes here...>
'   Argument3           (O) <Description goes here...>
'
' NON-LOCAL ARGS
'   NonLoc1         (I) <Description goes here...>
'   NonLoc2         (I) <Description goes here...>
'
' RETURN TYPE
'   Boolean         (R) True/False
'
'--------------------------------------------------------------------------------
' Revision History:
'................................................................................
' [REV 01] Vencent Wei, Cit 2002/07/24
' 1) CH020606-01
'    update new lot & eqp attribute RunMode
'
' [REV 02] Vencent Wei, CIT 2002/08/08
' 1) change update lot & eqp attr mothed
'   'Modify by Sam on 20111123 for Project CP Scheduling,增加傳入sComments
' bUpdEqp Add by Weilun on 20210122 for Project.CP Merge Test
' sGroupHistory Add by Weilun on 20210503 for Project.CP Merge Test fix
'================================================================================
Private Function TrackIn(ByVal sLotID As String, ByVal oEquipment As FwEquipment, _
                         ByVal sStepNo As String, ByVal sUserName As String, _
                         ByVal sPgName As String, ByVal sProcTime As String, _
                         ByVal sProcTimeUnit As String, ByVal sTemp As String, _
                         ByVal sDocType As String, ByVal sIPN As String, _
                         ByRef sLotStatus As String, ByVal sErunTicNO As String, _
                         ByVal sComments As String, ByVal bUpdEqp As Boolean, _
                         ByVal sGroupHistory As String) As Boolean
On Error GoTo ExitHandler:
Dim sProcID As String
Dim typErrInfo As tErrInfo
Dim oLot       As FwLot
Dim sSystime   As String
Dim sCurLotIds As String
Dim oEqpH1 As FwEquipment, oEqpH2 As FwEquipment
Dim sEqpH1 As String, sEqpH2 As String
Dim sOldLotStartTime As String
Dim sNewLotStartTime As String
'Dim sGroupHistory As String 'Mark by Weilun on 20210503 for Project.CP Merge Test
Dim colAccNo        As Collection
Dim sAccNo          As String
Dim vAccNo          As Variant
Dim sEqState        As String
Dim sPath           As String
Dim oAttrs          As FwAttributes

'Add by Sam start on 20111123 for Project CP Scheduling
Dim oComment   As FwComment
'Add by Sam End on 20111123 for Project CP Scheduling

'----
' Init
'----
    sProcID = "TrackIn"
    Call LogProcIn(msMODULE_ID, sProcID, moAppLog) '"Entering Function...", moAppLog, glLOG_PROC, msMODULE_ID, sProcID)
    Set colAccNo = New Collection
'----
' Condition Checking
'----

'----
' Action
'----
    'Get Group History Key
    'sGroupHistory = msRuleName & "-" & GetTxnSeq(moProRawSql, moAppLog) '改為外部傳入, Mark by Weilun on 20210503 for Project.CP Merge Test fix

    'Get System Time
    sSystime = GetSystemTime(moAppLog, moFwWIP, moFwWF, moCwMbx)
    
    'Get lot
    Set oLot = moFwWIP.LotById(sLotID)
    If oLot Is Nothing Then
        Call RaiseError(glERR_INVALIDOBJECT, _
                        FormatErrorText(gsETX_INVALIDOBJECT, "FwLot"))
    End If
        
    If Not oLot.CustomAttributes(modConstFwAttr.gsLOT_CUSTOMATTR_ROUTE) Is Nothing Then
        sPath = oLot.CustomAttributes(modConstFwAttr.gsLOT_CUSTOMATTR_ROUTE).Value
    End If
                
    'define Lot Status and Eq State
    If sErunTicNO <> "" Then
        sLotStatus = gsLOTSTATUS_ERUN
        sEqState = gsEQPSTATUS_ERUN
    Else
        sLotStatus = gsLOTSTATUS_RUN
        sEqState = gsEQPSTATUS_RUN
    End If
        
    'Add by Sam start on 20111123 for Project CP Schduling,未依順序選擇Lot Start時的原因
    If sComments <> "" Then
        oLot.Refresh
        Set oComment = moFwWIP.CreateFwComment
        oComment.Initialize msRuleName, _
                            msRuleName, _
                            sComments
        oLot.AddComment oComment, sUserName, sGroupHistory, , , , , , sSystime
        oLot.Refresh
    End If
    'Add by Sam End on 20111123 for Project CP Schduling
    
    '----------------------------------
    'Modify Lot Attribute as following:
    '----------------------------------
    'PgName
    'ProcessTime
    'ProcessUnit
    'Temperature
    'CurEqId
    'Lot-Status    =>"ERUN" or "RUN"
    'DocType
    '----------------------------------
    '2009/05/12 vencent, update attributes in one transaction
    Set oAttrs = moFwWIP.CreateFwAttributes
    'Call FwuModifyLotCustomAttribute(oLot, gsLOT_CUSTOMATTR_STATUS, sLotStatus, sUserName, sGroupHistory, moAppLog, sSysTime)
    oAttrs.Add gsLOT_CUSTOMATTR_STATUS, sLotStatus, fwAttrString
    If sPgName = "" Then
        Call FwuModifyLotCustomAttribute(oLot, gsLOT_CUSTOMATTR_PGNAME, sPgName, sUserName, sGroupHistory, moAppLog, sSystime, False)
    Else
        oAttrs.Add gsLOT_CUSTOMATTR_PGNAME, sPgName, fwAttrString
    End If
    If sProcTime = "" Then
        Call FwuModifyLotCustomAttribute(oLot, gsLOT_CUSTOMATTR_PROCESS_HOUR, sProcTime, sUserName, sGroupHistory, moAppLog, sSystime, False)
    Else
        oAttrs.Add gsLOT_CUSTOMATTR_PROCESS_HOUR, sProcTime, fwAttrString
    End If
    'Call FwuModifyLotCustomAttribute(oLot, gsLOT_CUSTOMATTR_PROCESSTIMEUNIT, UCase(sProcTimeUnit), sUserName, sGroupHistory, moAppLog, sSysTime)
    If sProcTimeUnit = "" Then sProcTimeUnit = " "
    oAttrs.Add gsLOT_CUSTOMATTR_PROCESSTIMEUNIT, UCase(sProcTimeUnit), fwAttrString
    If sTemp = "" Then
        Call FwuModifyLotCustomAttribute(oLot, gsLOT_CUSTOMATTR_TEMPERATURE, sTemp, sUserName, sGroupHistory, moAppLog, sSystime, False)
    Else
        oAttrs.Add gsLOT_CUSTOMATTR_TEMPERATURE, sTemp, fwAttrString
    End If
    
    'Call FwuModifyLotCustomAttribute(oLot, gsLOT_CUSTOMATTR_CUR_EQP_ID, oEquipment.Id, sUserName, sGroupHistory, moAppLog, sSysTime)
    oAttrs.Add gsLOT_CUSTOMATTR_CUR_EQP_ID, oEquipment.Id, fwAttrString
    If sDocType = "" Then
        Call FwuModifyLotCustomAttribute(oLot, gsLOT_CUSTOMATTR_DOC_TYPE, sDocType, sUserName, sGroupHistory, moAppLog, sSystime)
    Else
        oAttrs.Add gsLOT_CUSTOMATTR_DOC_TYPE, sDocType, fwAttrString
    End If
    
    'Add by weilun on 20210122 for Project.CP Merge Test <start>
    If bUpdEqp = False Then
        GoTo LotStart
    End If
    'Add by weilun on 20210122 for Project.CP Merge Test <end>
    
    '--------------------------
    'Modify Equipment Attribute
    '--------------------------
    'CurPgName
    'CurIpn
    'CurLotId
    'CurTemperature
    'CurLotStartTime
    'CurStepNo
    '--------------------------
    sOldLotStartTime = oEquipment.CustomAttributes(modConstFwAttr.gsEQP_CUSTOMATTR_CUR_LOT_START_TIME).Value
    
    If Len(sOldLotStartTime) = 0 Then
        sNewLotStartTime = sSystime
    Else
        If InStr(1, sOldLotStartTime, ",") = 0 Then
            sNewLotStartTime = sOldLotStartTime & "," & sSystime
        Else
            sNewLotStartTime = Left(sOldLotStartTime, InStr(1, sOldLotStartTime, ",")) & sSystime
        End If
    End If
    
    'Modify by Sam on 20161202 for ReqNo:JC201600195,取消修改Temp,改成在HWSETUP時變更
'    Call FwuModifyEqpAttribute(moFwWIP, _
'                                oEquipment, _
'                                sUserName, _
'                                sGroupHistory, _
'                                moAppLog, _
'                                gsEQP_CUSTOMATTR_CUR_PG_NAME, sPgName, fwAttrString, _
'                                gsEQP_CUSTOMATTR_CUR_IPN, sIPN, fwAttrString, _
'                                gsEQP_CUSTOMATTR_CUR_LOT_ID, oLot.Id, fwAttrString, _
'                                gsEQP_CUSTOMATTR_CUR_TEMPERATURE, sTemp, fwAttrString, _
'                                gsEQP_CUSTOMATTR_CUR_LOT_START_TIME, sNewLotStartTime, fwAttrString, _
'                                gsEQP_CUSTOMATTR_LAST_IPN, oEquipment.CustomAttributes(gsEQP_CUSTOMATTR_CUR_IPN), fwAttrString, _
'                                gsEQP_CUSTOMATTR_LAST_PGNAME, oEquipment.CustomAttributes(gsEQP_CUSTOMATTR_CUR_PG_NAME), fwAttrString, _
'                                gsEQP_CUSTOMATTR_LAST_LOT_ID, oEquipment.CustomAttributes(gsEQP_CUSTOMATTR_CUR_LOT_ID), fwAttrString)
    Call FwuModifyEqpAttribute(moFwWIP, _
                                oEquipment, _
                                sUserName, _
                                sGroupHistory, _
                                moAppLog, _
                                gsEQP_CUSTOMATTR_CUR_PG_NAME, sPgName, fwAttrString, _
                                gsEQP_CUSTOMATTR_CUR_IPN, sIPN, fwAttrString, _
                                gsEQP_CUSTOMATTR_CUR_LOT_ID, oLot.Id, fwAttrString, _
                                gsEQP_CUSTOMATTR_CUR_LOT_START_TIME, sNewLotStartTime, fwAttrString, _
                                gsEQP_CUSTOMATTR_LAST_IPN, oEquipment.CustomAttributes(gsEQP_CUSTOMATTR_CUR_IPN), fwAttrString, _
                                gsEQP_CUSTOMATTR_LAST_PGNAME, oEquipment.CustomAttributes(gsEQP_CUSTOMATTR_CUR_PG_NAME), fwAttrString, _
                                gsEQP_CUSTOMATTR_LAST_LOT_ID, oEquipment.CustomAttributes(gsEQP_CUSTOMATTR_CUR_LOT_ID), fwAttrString)
    
    'change equipment state to the corresponding state
    oEquipment.ChangeState sEqState, , sUserName, sGroupHistory, , , , , sSystime
    oEquipment.Refresh
    
    'Refresh EqStatus on GUI
'    Me.lblEqStatus.Caption = sEqState
    
    'Consume Equipment Capacity
    If oEquipment.Capacity <> 0 Then
        oEquipment.ChangeCapacity gsCAPACITY_CONSUME, 1, , sUserName, sGroupHistory
        oEquipment.Refresh
    End If

    '--------------------------------
    'update by Vencent Wei 2002/07/24
    sEqpH1 = oEquipment.CustomAttributes(gsEQP_CUSTOMATTR_SUBSYS1)
    sEqpH2 = oEquipment.CustomAttributes(gsEQP_CUSTOMATTR_SUBSYS2)
    If Len(Trim(sEqpH1)) <> 0 Then
        Set oEqpH1 = FwuRetrieveEqp(moFwMDL, sEqpH1)
        If oEqpH1 Is Nothing Then
            Call RaiseError(glERR_INVALIDOBJECT, _
                            FormatErrorText(gsETX_INVALIDOBJECT, "FwEquipment"))
        End If
        oEqpH1.ChangeState sEqState, , sUserName, sGroupHistory, , , , , sSystime
        oEqpH1.Refresh
    End If
    If Len(Trim(sEqpH2)) <> 0 Then
        Set oEqpH2 = FwuRetrieveEqp(moFwMDL, sEqpH2)
        If oEqpH2 Is Nothing Then
            Call RaiseError(glERR_INVALIDOBJECT, _
                            FormatErrorText(gsETX_INVALIDOBJECT, "FwEquipment"))
        End If
        oEqpH2.ChangeState sEqState, , sUserName, sGroupHistory, , , , , sSystime
        oEqpH2.Refresh
    End If
    
    If sEqpH1 <> "" And sEqpH2 <> "" Then
        If Not (oEqpH1 Is Nothing Or oEqpH2 Is Nothing) Then
            If oEqpH1.State = sEqState And oEqpH2.State = sEqState Then
                'Call FwuModifyLotCustomAttribute(oLot, gsLOT_CUSTOMATTR_RunMode, "**", sUserName, sGroupHistory, moAppLog, sSysTime, False)
                oAttrs.Add gsLOT_CUSTOMATTR_RunMode, "**", fwAttrString
                Call FwuModifyEqpAttribute(moFwWIP, oEquipment, sUserName, sGroupHistory, moAppLog, gsEQP_CUSTOMATTR_RunMode, "**", fwAttrString)
            ElseIf (oEqpH1.State = sEqState And oEqpH2.State = gsEQPSTATUS_IDLE) _
                Or (oEqpH2.State = sEqState And oEqpH1.State = gsEQPSTATUS_IDLE) Then
                'Call FwuModifyLotCustomAttribute(oLot, gsLOT_CUSTOMATTR_RunMode, "*I", sUserName, sGroupHistory, moAppLog, sSysTime, False)
                oAttrs.Add gsLOT_CUSTOMATTR_RunMode, "*I", fwAttrString
                Call FwuModifyEqpAttribute(moFwWIP, oEquipment, sUserName, sGroupHistory, moAppLog, gsEQP_CUSTOMATTR_RunMode, "*I", fwAttrString)
            ElseIf (oEqpH1.State = sEqState And (oEqpH2.State = gsEQPSTATUS_REPAIR Or oEqpH2.State = gsEQPSTATUS_REPAIR)) _
                Or (oEqpH2.State = sEqState And (oEqpH1.State = gsEQPSTATUS_REPAIR Or oEqpH1.State = gsEQPSTATUS_REPAIR)) Then
                'Call FwuModifyLotCustomAttribute(oLot, gsLOT_CUSTOMATTR_RunMode, "*I", sUserName, sGroupHistory, moAppLog, sSysTime, False)
                oAttrs.Add gsLOT_CUSTOMATTR_RunMode, "*I", fwAttrString
                Call FwuModifyEqpAttribute(moFwWIP, oEquipment, sUserName, sGroupHistory, moAppLog, gsEQP_CUSTOMATTR_RunMode, "*F", fwAttrString)
            End If
        End If
    End If
    
    '**************
    '* Update Accessory Table
    '**************
    Dim sTable As String, sColumn As String, sWhere As String, sOther As String
    Dim colRaws As Collection, oRaws As Object
    
    sTable = gsCAT_TBL_ACC_BASIC
    sColumn = gsCAT_TAB_ACC_NO & "," & _
              gsCAT_TAB_SUBSYS1 & "," & _
              gsCAT_TAB_SUBSYS2
    sWhere = gsCAT_TAB_TESTER_ID & "='" & oEquipment.Id & "' and " & _
             gsCAT_TAB_DELETE_FLAG & "='N'"
    
    Set colRaws = SelectRawSqlTxn(moAppLog, moFwWIP, moFwWF, moCwMbx, "CAT", sTable, sColumn, sWhere, sOther)
    If colRaws Is Nothing Then
        Call RaiseError(glERR_INVALIDOBJECT, _
                    FormatErrorText(gsETX_INVALIDOBJECT, "Collection"))
    End If
    
    For Each oRaws In colRaws
        sAccNo = oRaws.Item(gsCAT_TAB_ACC_NO)
        sEqpH1 = oRaws.Item(gsCAT_TAB_SUBSYS1)
        sEqpH2 = oRaws.Item(gsCAT_TAB_SUBSYS2)
        
        '改為M5版, 發生錯誤會往上丟, 讓其可以回傳, Modify by Weilun on 20211007 for Project.BE 工業 3.5 Phase 36 - CP AGV導入專案
'        Call modCustom.UpdateAccStatus(moAppLog, moFwWIP, moFwWF, moCwMbx, _
'                                        sAccNo, modConstGlobal.gsACC_EVENT_LOT_START, _
'                                        oEquipment.Id, sEqpH1, sEqpH2, sUserName)
        Call Me.UpdateAccStatus_M5(moAppLog, moFwWIP, moFwWF, moCwMbx, _
                                        sAccNo, modConstGlobal.gsACC_EVENT_LOT_START, _
                                        oEquipment.Id, sEqpH1, sEqpH2, sUserName)
        Call modCustom.InsertAccHistory(moAppLog, moFwWIP, moFwWF, moCwMbx, _
                                        sAccNo, modConstGlobal.gsACC_EVENT_LOT_START, _
                                        vbNullString, sUserName)
    Next oRaws
    
    '**************
    '* Check Prod Eq Spec is match Accessory Relation or not
    '**************
        'Mark by Janus, 20051021, Confirmed by Jason
        'Call ChkProdSpecIsMatchWithAccRelation(oLot.ProductId, sPath, _
        '                                       oLot.CurrentStep.Steps.Item(1).Id, oEquipment.CustomAttributes(modConstFwAttr.gsEQP_CUSTOMATTR_EQ_TYPE2).Value, sUserName)
        'Mark end
    '**************
LotStart: 'Add by Weilun on 20210128 for Project.CP Merge Test
    'Lot Start (TrackIn)
    oLot.TrackIn oEquipment.Id, _
                 sUserName, sGroupHistory, , oAttrs
    oLot.Refresh
'----
' Done
'----

ExitHandler:
    ' NOTE 1:
    ' MUST CALL GetErrInfo() here first before another action
    Call GetErrInfo(msMODULE_ID, sProcID, typErrInfo, Erl)
    Call LogProcOut(msMODULE_ID, sProcID, typErrInfo, moAppLog)
    ' <Your cleaning up codes goes here...>
    Set oAttrs = Nothing
ErrorHandler:
    If typErrInfo.lErrNumber Then
        ' NOTE 2:
        ' If you have custom handling of some Errors, please
        ' UN-REMARED the following Select Case block!
        ' Also, modify if neccessarily!!!
        '---- Start of Select Case Block ----
        Select Case typErrInfo.lErrNumber
            Case glERR_INVALIDOBJECT
                ' Retry code goes here...
            Case Else
                typErrInfo.sUserText = "Fail to execute application, please call IT support!!" & vbCrLf & _
                                        "程式執行失敗, 請洽IT人員處理"
            End Select
        '---- Start of Select Case Block ----
        On Error GoTo ExitHandler:
        'Call HandleError(False, typErrInfo, , moAppLog, True)
        Call HandleError(False, typErrInfo, , moAppLog, False) ' 往上丟, 讓其可以回傳, Modify by Weilun on 20211007 for Project.BE 工業 3.5 Phase 36 - CP AGV導入專案
        Call RestartMain
    End If
End Function

'================================================================================
' Function: TrackIn_EqOnly()
'--------------------------------------------------------------------------------
' Description:  <Type your function description here...>
'--------------------------------------------------------------------------------
' Author:       Weilun, MXIC 2002-04-18
'--------------------------------------------------------------------------------
' Parameters:
'................................................................................
' ARGUMENTS
'   oLogCtrl            (I) [Optional] Valid reference to a clsLogTraceMsg object
'   Argument2           (I) <Description goes here...>
'   Argument3           (O) <Description goes here...>
'
' NON-LOCAL ARGS
'   NonLoc1         (I) <Description goes here...>
'   NonLoc2         (I) <Description goes here...>
'
' RETURN TYPE
'   Boolean         (R) True/False
'
'--------------------------------------------------------------------------------
' Revision History:
'................................................................................
' [REV 01] Vencent Wei, Cit 2002/07/24
' 1) CH020606-01
'    update new lot & eqp attribute RunMode
'
' [REV 02] Vencent Wei, CIT 2002/08/08
' 1) change update lot & eqp attr mothed
' sGroupHistory Add by Weilun on 20210503 for Project.CP Merge Test fix
'================================================================================
Private Function TrackIn_EqOnly(ByVal oEquipment As FwEquipment, _
                                ByVal sEqpLotIDs As String, _
                                ByVal sEqpLotIPNs As String, _
                                ByVal sPgName As String, _
                                ByVal sUserName As String, _
                                ByVal sErunTicNO As String, _
                                ByVal iTrcakInCount As Integer, _
                                ByRef ofrmLotStart As frmLotStartInfo, _
                                ByVal sGroupHistory As String) As Boolean
On Error GoTo ExitHandler:
Dim sProcID As String
Dim typErrInfo As tErrInfo
Dim sSystime   As String
Dim sCurLotIds As String
Dim oEqpH1 As FwEquipment, oEqpH2 As FwEquipment
Dim sEqpH1 As String, sEqpH2 As String
Dim sOldLotStartTime As String
Dim sNewLotStartTime As String
'Dim sGroupHistory As String 'Mark by Weilun on 20210503 for Project.CP Merge Test
Dim colAccNo        As Collection
Dim sAccNo          As String
Dim sEqState        As String
Dim oAttrs          As FwAttributes
Dim oLot            As FwLot
Dim vLotID          As Variant
Dim lRow            As Long

'Add by Sam start on 20111123 for Project CP Scheduling
Dim oComment   As FwComment
'Add by Sam End on 20111123 for Project CP Scheduling

'----
' Init
'----
    sProcID = "TrackIn_EqOnly"
    Call LogProcIn(msMODULE_ID, sProcID, moAppLog) '"Entering Function...", moAppLog, glLOG_PROC, msMODULE_ID, sProcID)
    Set colAccNo = New Collection

'----
' Condition Checking
'----

'----
' Action
'----
    'Get Group History Key
    'sGroupHistory = msRuleName & "-" & GetTxnSeq(moProRawSql, moAppLog) '改為外部傳入, Mark by Weilun on 20210503 for Project.CP Merge Test fix

    'Get System Time
    sSystime = GetCurrentTime(moAppLog, moProRawSql)
                
    Set oAttrs = moFwWIP.CreateFwAttributes
                
    'define Lot Status and Eq State
    If sErunTicNO <> "" Then
        sEqState = gsEQPSTATUS_ERUN
    Else
        sEqState = gsEQPSTATUS_RUN
    End If

    '--------------------------
    'Modify Equipment Attribute
    '--------------------------
    'CurPgName
    'CurIpn
    'CurLotId
    'CurTemperature
    'CurLotStartTime
    'CurStepNo
    '--------------------------
    sOldLotStartTime = oEquipment.CustomAttributes(modConstFwAttr.gsEQP_CUSTOMATTR_CUR_LOT_START_TIME).Value
    
    If Len(sOldLotStartTime) = 0 Then
        sNewLotStartTime = sSystime
    Else
        If InStr(1, sOldLotStartTime, ",") = 0 Then
            sNewLotStartTime = sOldLotStartTime & "," & sSystime
        Else
            sNewLotStartTime = Left(sOldLotStartTime, InStr(1, sOldLotStartTime, ",")) & sSystime
        End If
    End If
    
    Call FwuModifyEqpAttribute(moFwWIP, _
                                oEquipment, _
                                sUserName, _
                                sGroupHistory, _
                                moAppLog, _
                                gsEQP_CUSTOMATTR_CUR_PG_NAME, sPgName, fwAttrString, _
                                gsEQP_CUSTOMATTR_CUR_IPN, sEqpLotIPNs, fwAttrString, _
                                gsEQP_CUSTOMATTR_CUR_LOT_ID, sEqpLotIDs, fwAttrString, _
                                gsEQP_CUSTOMATTR_CUR_LOT_START_TIME, sNewLotStartTime, fwAttrString, _
                                gsEQP_CUSTOMATTR_LAST_IPN, oEquipment.CustomAttributes(gsEQP_CUSTOMATTR_CUR_IPN), fwAttrString, _
                                gsEQP_CUSTOMATTR_LAST_PGNAME, oEquipment.CustomAttributes(gsEQP_CUSTOMATTR_CUR_PG_NAME), fwAttrString, _
                                gsEQP_CUSTOMATTR_LAST_LOT_ID, oEquipment.CustomAttributes(gsEQP_CUSTOMATTR_CUR_LOT_ID), fwAttrString)
    
    If sEqState <> oEquipment.State Then
        oEquipment.ChangeState sEqState, , sUserName, sGroupHistory, , , , , sSystime
        oEquipment.Refresh
    End If
    
'    'Refresh EqStatus on GUI
'    Me.lblEqStatus.Caption = sEqState
    
    'Consume Equipment Capacity
    If oEquipment.Capacity <> 0 Then
        oEquipment.ChangeCapacity gsCAPACITY_CONSUME, iTrcakInCount, , sUserName, sGroupHistory
        oEquipment.Refresh
    End If

    '--------------------------------
    'update by Vencent Wei 2002/07/24
    sEqpH1 = oEquipment.CustomAttributes(gsEQP_CUSTOMATTR_SUBSYS1)
    sEqpH2 = oEquipment.CustomAttributes(gsEQP_CUSTOMATTR_SUBSYS2)
    If Len(Trim(sEqpH1)) <> 0 Then
        Set oEqpH1 = FwuRetrieveEqp(moFwMDL, sEqpH1)
        If oEqpH1 Is Nothing Then
            Call RaiseError(glERR_INVALIDOBJECT, _
                            FormatErrorText(gsETX_INVALIDOBJECT, "FwEquipment"))
        End If
        If sEqState <> oEqpH1.State Then
            oEqpH1.ChangeState sEqState, , sUserName, sGroupHistory, , , , , sSystime
            oEqpH1.Refresh
        End If
    End If
    If Len(Trim(sEqpH2)) <> 0 Then
        Set oEqpH2 = FwuRetrieveEqp(moFwMDL, sEqpH2)
        If oEqpH2 Is Nothing Then
            Call RaiseError(glERR_INVALIDOBJECT, _
                            FormatErrorText(gsETX_INVALIDOBJECT, "FwEquipment"))
        End If
        If sEqState <> oEqpH2.State Then
            oEqpH2.ChangeState sEqState, , sUserName, sGroupHistory, , , , , sSystime
            oEqpH2.Refresh
        End If
    End If
    
   
    
    '這裡僅處理配件, Lot的搬到迴圈去
    If sEqpH1 <> "" And sEqpH2 <> "" Then
        If Not (oEqpH1 Is Nothing Or oEqpH2 Is Nothing) Then
            If oEqpH1.State = sEqState And oEqpH2.State = sEqState Then
                'Call FwuModifyLotCustomAttribute(oLot, gsLOT_CUSTOMATTR_RunMode, "**", sUserName, sGroupHistory, moAppLog, sSysTime, False)
                oAttrs.Add gsLOT_CUSTOMATTR_RunMode, "**", fwAttrString
                Call FwuModifyEqpAttribute(moFwWIP, oEquipment, sUserName, sGroupHistory, moAppLog, gsEQP_CUSTOMATTR_RunMode, "**", fwAttrString)
            ElseIf (oEqpH1.State = sEqState And oEqpH2.State = gsEQPSTATUS_IDLE) _
                Or (oEqpH2.State = sEqState And oEqpH1.State = gsEQPSTATUS_IDLE) Then
                'Call FwuModifyLotCustomAttribute(oLot, gsLOT_CUSTOMATTR_RunMode, "*I", sUserName, sGroupHistory, moAppLog, sSysTime, False)
                oAttrs.Add gsLOT_CUSTOMATTR_RunMode, "*I", fwAttrString
                Call FwuModifyEqpAttribute(moFwWIP, oEquipment, sUserName, sGroupHistory, moAppLog, gsEQP_CUSTOMATTR_RunMode, "*I", fwAttrString)
            ElseIf (oEqpH1.State = sEqState And (oEqpH2.State = gsEQPSTATUS_REPAIR Or oEqpH2.State = gsEQPSTATUS_REPAIR)) _
                Or (oEqpH2.State = sEqState And (oEqpH1.State = gsEQPSTATUS_REPAIR Or oEqpH1.State = gsEQPSTATUS_REPAIR)) Then
                'Call FwuModifyLotCustomAttribute(oLot, gsLOT_CUSTOMATTR_RunMode, "*I", sUserName, sGroupHistory, moAppLog, sSysTime, False)
                oAttrs.Add gsLOT_CUSTOMATTR_RunMode, "*I", fwAttrString
                Call FwuModifyEqpAttribute(moFwWIP, oEquipment, sUserName, sGroupHistory, moAppLog, gsEQP_CUSTOMATTR_RunMode, "*F", fwAttrString)
            End If
            
            '設定RunMode給Lot
            If oAttrs.Count > 0 Then
                With ofrmLotStart.spdTrackInInfo
                    For lRow = 1 To .MaxRows
                        Call .GetText(miSPDTRACKININFO_LOT_ID, lRow, vLotID) 'Get Lot Id
                        
                        Set oLot = moFwWIP.LotById(vLotID)
                        If oLot Is Nothing Then
                            Call RaiseError(glERR_INVALIDOBJECT, _
                                            FormatErrorText(gsETX_INVALIDOBJECT, "FwLot"))
                        End If
            
                        oLot.ModifyAttribute oAttrs, sUserName, sGroupHistory, , oAttrs
                    Next
                End With
            End If
        End If
    End If
    

    
    '**************
    '* Update Accessory Table
    '**************
    Dim sTable As String, sColumn As String, sWhere As String, sOther As String
    Dim colRaws As Collection, oRaws As Object
    
    sTable = gsCAT_TBL_ACC_BASIC
    sColumn = gsCAT_TAB_ACC_NO & "," & _
              gsCAT_TAB_SUBSYS1 & "," & _
              gsCAT_TAB_SUBSYS2
    sWhere = gsCAT_TAB_TESTER_ID & "='" & oEquipment.Id & "' and " & _
             gsCAT_TAB_DELETE_FLAG & "='N'"
    
    Set colRaws = SelectRawSqlTxn(moAppLog, moFwWIP, moFwWF, moCwMbx, "CAT", sTable, sColumn, sWhere, sOther)
    If colRaws Is Nothing Then
        Call RaiseError(glERR_INVALIDOBJECT, _
                    FormatErrorText(gsETX_INVALIDOBJECT, "Collection"))
    End If
    
    For Each oRaws In colRaws
        sAccNo = oRaws.Item(gsCAT_TAB_ACC_NO)
        sEqpH1 = oRaws.Item(gsCAT_TAB_SUBSYS1)
        sEqpH2 = oRaws.Item(gsCAT_TAB_SUBSYS2)
        
        '改為M5版, 發生錯誤會往上丟, 讓其可以回傳, Modify by Weilun on 20211007 for Project.BE 工業 3.5 Phase 36 - CP AGV導入專案
'        Call modCustom.UpdateAccStatus(moAppLog, moFwWIP, moFwWF, moCwMbx, _
'                                        sAccNo, modConstGlobal.gsACC_EVENT_LOT_START, _
'                                        oEquipment.Id, sEqpH1, sEqpH2, sUserName)
        Call Me.UpdateAccStatus_M5(moAppLog, moFwWIP, moFwWF, moCwMbx, _
                                        sAccNo, modConstGlobal.gsACC_EVENT_LOT_START, _
                                        oEquipment.Id, sEqpH1, sEqpH2, sUserName)
        Call modCustom.InsertAccHistory(moAppLog, moFwWIP, moFwWF, moCwMbx, _
                                        sAccNo, modConstGlobal.gsACC_EVENT_LOT_START, _
                                        vbNullString, sUserName)
    Next oRaws
'----
' Done
'----

ExitHandler:
    ' NOTE 1:
    ' MUST CALL GetErrInfo() here first before another action
    Call GetErrInfo(msMODULE_ID, sProcID, typErrInfo, Erl)
    Call LogProcOut(msMODULE_ID, sProcID, typErrInfo, moAppLog)
    ' <Your cleaning up codes goes here...>
ErrorHandler:
    If typErrInfo.lErrNumber Then
        ' NOTE 2:
        ' If you have custom handling of some Errors, please
        ' UN-REMARED the following Select Case block!
        ' Also, modify if neccessarily!!!
        '---- Start of Select Case Block ----
        Select Case typErrInfo.lErrNumber
            Case glERR_INVALIDOBJECT
                ' Retry code goes here...
            Case Else
                typErrInfo.sUserText = "Fail to execute application, please call IT support!!" & vbCrLf & _
                                        "程式執行失敗, 請洽IT人員處理"
            End Select
        '---- Start of Select Case Block ----
        On Error GoTo ExitHandler:
        'Call HandleError(False, typErrInfo, , moAppLog, True)
        Call HandleError(False, typErrInfo, , moAppLog, False) ' 往上丟, 讓其可以回傳, Modify by Weilun on 20211007 for Project.BE 工業 3.5 Phase 36 - CP AGV導入專案
        Call RestartMain
    End If
End Function

'================================================================================
' Function: RebuildEqInfo()
'--------------------------------------------------------------------------------
' Description:  <Type your Sub description here...>
'--------------------------------------------------------------------------------
' Author:       Weilun Huang, MXIC 2021-07-07 for ReqNo.BE#202100174
'--------------------------------------------------------------------------------
' Parameters:
'................................................................................
' ARGUMENTS
'   oLogCtrl            (I) [Optional] Valid reference to a Object object
'   Argument2           (I) <Description goes here...>
'   Argument3           (O) <Description goes here...>
'
' NON-LOCAL ARGS
'   NonLoc1         (I) <Description goes here...>
'   NonLoc2         (I) <Description goes here...>
'
'--------------------------------------------------------------------------------
' Revision History:
'................................................................................
' [REV 01] <AuthorName>, <CompanyName> <YYYY/MM/DD>
' 1) <Description goes here...>
'    <Line 2...>
'
' [REV 02] <AuthorName>, <CompanyName> <YYYY/MM/DD>
' 1) <Description goes here...>
'    <Line 2...>
'
'================================================================================
Private Function RebuildEqInfo(ByVal oEquipment As FwEquipment, _
                               ByVal sActualEqpLotIDs As String, _
                               ByVal sActualEqpLotIPNs As String, _
                               ByVal sUserName As String) As Boolean
On Error GoTo ExitHandler:
Dim sProcID As String
Dim typErrInfo As tErrInfo

Dim sGroupHistory As String

'----
' Init
'----
    sProcID = "RebuildEqInfo"
    Call LogProcIn(msMODULE_ID, sProcID, moAppLog) '"Entering Function...", moAppLog, glLOG_PROC, msMODULE_ID, sProcID)

'----
' Condition Checking
'----

'----
' Action
'----
    'Get Group History Key
    sGroupHistory = msRuleName & "-" & GetTxnSeq(moProRawSql, moAppLog)
    
'    'Consume Equipment Capacity
'    If oEquipment.Capacity <> 0 Then
'        oEquipment.ChangeCapacity gsCAPACITY_CONSUME, iTrcakInCount, , sUserName, sGroupHistory
'        oEquipment.Refresh
'    End If
    
    Call FwuModifyEqpAttribute(moFwWIP, _
                               oEquipment, _
                               sUserName, _
                               sGroupHistory, _
                               moAppLog, _
                               gsEQP_CUSTOMATTR_CUR_LOT_ID, sActualEqpLotIDs, fwAttrString, _
                               gsEQP_CUSTOMATTR_CUR_IPN, sActualEqpLotIPNs, fwAttrString)

'----
' Done
'----

ExitHandler:
    ' NOTE 1:
    ' MUST CALL GetErrInfo() here first before another action
    Call GetErrInfo(msMODULE_ID, sProcID, typErrInfo, Erl)
    Call LogProcOut(msMODULE_ID, sProcID, typErrInfo, moAppLog)
    ' <Your cleaning up codes goes here...>
ErrorHandler:
    If typErrInfo.lErrNumber Then
        ' NOTE 2:
        ' If you have custom handling of some Errors, please
        ' UN-REMARED the following Select Case block!
        ' Also, modify if neccessarily!!!
        '---- Start of Select Case Block ----
        Select Case typErrInfo.lErrNumber
            Case glERR_INVALIDOBJECT
                ' Retry code goes here...
            Case Else
                typErrInfo.sUserText = "Fail to execute application, please call IT support!!" & vbCrLf & _
                                        "程式執行失敗, 請洽IT人員處理"
            End Select
        '---- Start of Select Case Block ----
        On Error GoTo ExitHandler:
        Call HandleError(True, typErrInfo, , moAppLog, False)
        Call RestartMain
    End If
End Function

'Mark by Weilun on 20210831 for Project.BE 工業 3.5 Phase 36 - CP AGV導入專案
''================================================================================
'' Function: TECNCheck_RedOnly()
''--------------------------------------------------------------------------------
'' Description:  取得TECN只有紅燈的部份, 功能參照frmWsLotStart.GetLotInfo
''--------------------------------------------------------------------------------
'' Author:       Weilun Hunag, MXIC 2020/03/06, for ReqNo.BE#202000056
''--------------------------------------------------------------------------------
'' Parameters:
''................................................................................
'' ARGUMENTS
''   oLogCtrl            (I) [Optional] Valid reference to a clsLogTraceMsg object
''   Argument2           (I) <Description goes here...>
''   Argument3           (O) <Description goes here...>
''
'' NON-LOCAL ARGS
''   NonLoc1         (I) <Description goes here...>
''   NonLoc2         (I) <Description goes here...>
''
'' RETURN TYPE
''   Boolean         (R) True/False
''
''--------------------------------------------------------------------------------
'' Revision History:
''................................................................................
'' [REV 01]
'' [REV 02]
''================================================================================
'Private Function TECNCheck_RedOnly(ByVal sLotID As String, ByVal sEqID As String, ByVal sEqType2 As String) As Boolean
'On Error GoTo ExitHandler:
'Dim sProcID As String
'Dim typErrInfo As tErrInfo
'
'Dim bFutActWithNoHold As Boolean
'Dim sEBoardComment    As String
'Dim sEqCom            As String
'Dim sStepCom          As String
'Dim sSQL              As String
'Dim colRaws           As Collection
'Dim oRaws             As Collection
'Dim lIdx As Long
'Dim sStepID As String
'Dim sProdGroup As String
'Dim sPath As String
'Dim sTECNLotID As String
'Dim sAssignSubSystem As String
'
'Dim colSpec As Collection
'
''----
'' Init
''----
'    sProcID = "TECNCheck_RedOnly" 'TECNCheck_RedOnly
'    Call LogProcIn(msMODULE_ID, sProcID, moAppLog) '"Entering Function...", moAppLog, glLOG_PROC, msMODULE_ID, sProcID)
'
'    TECNCheck_RedOnly = False
'
'    bFutActWithNoHold = False
'    sEBoardComment = ""
'    sEqCom = ""
'    sStepCom = ""
''----
'' Condition Checking
''----
'    ' <Put your condition checking codes here>...
'
''----
'' Action
''----
'
'    sSQL = "select a." & gsCAT_TLATT_STEPID & " , a." & gsCAT_TLATT_ROUTE & " " & _
'            " ,a." & gsCAT_TLATT_PRODGROUP & " , b." & gsCAT_TLI_TECN_LOT_ID & " " & _
'            " , b." & gsCAT_TLI_ASSIGNSUBSYSTEM & " " & _
'            " from " & gsCAT_TBL_LOT_ATTRIBUTE & " a ," & gsCAT_TBL_LOT_INFO & " b " & _
'            " where a." & gsCAT_TLATT_LOTID & " = b." & gsCAT_TLI_LOT_ID & "   " & _
'            " and a." & gsCAT_TLATT_LOTID & " = '" & sLotID & "' "
'    Set colRaws = moProRawSql.QueryDatabase(sSQL)
'    If colRaws.Count > 0 Then
'        sStepID = colRaws.Item(1).Item(gsCAT_TLATT_STEPID)
'        sPath = colRaws.Item(1).Item(gsCAT_TLATT_ROUTE)
'        sProdGroup = colRaws.Item(1).Item(gsCAT_TLATT_PRODGROUP)
'        sTECNLotID = colRaws.Item(1).Item(gsCAT_TLI_TECN_LOT_ID)
'        sAssignSubSystem = colRaws.Item(1).Item(gsCAT_TLI_ASSIGNSUBSYSTEM)
'    End If
'
'    If sTECNLotID <> "" Then
'        Set colRaws = GetLotStepSpec(moFwWIP, moFwWF, moCwMbx, moAppLog, sLotID, sProdGroup, sPath, sStepID)
'        If colRaws.Count > 0 Then
'            For lIdx = 1 To colRaws.Count
'                If colRaws.Item(1).Item("STEPCOMMENT") <> "" Then
'                    sStepCom = sStepCom & "," & colRaws.Item(1).Item("STEPCOMMENT")
'                End If
'            Next
'        End If
'        If Trim(sStepCom) = "" Then '無StepComment再去找是否有設定EQ COMMENTS
'            Set colRaws = modCustom.GetLotSpecRecipe(moFwWIP, moFwWF, moCwMbx, moAppLog, sLotID, sProdGroup, sPath, sStepID, sEqType2, sAssignSubSystem)
'            If colRaws.Count > 0 Then
'                For lIdx = 1 To colRaws.Count
'                    If colRaws.Item(1).Item("EQCOMMENT") <> "" Then
'                        sEqCom = sEqCom & "," & colRaws.Item(1).Item("EQCOMMENT")
'                    End If
'                Next
'            End If
'        End If
'    Else
'        sSQL = "select a." & gsCAT_PSS_COMMENTS & " STEPCOMMENT " & _
'               " From " & gsCAT_TBL_PROD_STEP_SPEC & " a " & _
'               " where a." & gsCAT_PSS_PROD_GROUP & " = '" & sProdGroup & "' " & _
'               " and a." & gsCAT_PSS_PATH & " = '" & sPath & "' " & _
'               " and a." & gsCAT_PSS_STEP_NO & " = '" & sStepID & "' " & _
'               " and a." & gsCAT_PSS_DOC_STATUS & " = 'Active' " & _
'               " and a." & gsCAT_PSS_DELETE_FLAG & " = 'N' "
'        Set colRaws = moProRawSql.QueryDatabase(sSQL)
'        If colRaws.Count > 0 Then
'            For lIdx = 1 To colRaws.Count
'                If colRaws.Item(1).Item("STEPCOMMENT") <> "" Then
'                    sStepCom = sStepCom & "," & colRaws.Item(1).Item("STEPCOMMENT")
'                End If
'            Next
'        End If
'
'        If Trim(sStepCom) = "" Then '無StepComment再去找是否有設定EQ COMMENTS
'            sSQL = "select a." & gsCAT_PSES_COMMENTS & " EQCOMMENT " & _
'                   " From " & gsCAT_TBL_PROD_STEP_EQ_SPEC & " a " & _
'                   " where a." & gsCAT_PSES_PROD_GROUP & " = '" & sProdGroup & "' " & _
'                   " and a." & gsCAT_PSES_EQTYPE2 & " = '" & sEqType2 & "' " & _
'                   " and a." & gsCAT_PSES_PATH & " = '" & sPath & "' " & _
'                   " and a." & gsCAT_PSES_STEP_NO & " = '" & sStepID & "' " & _
'                   " and a." & gsCAT_PSES_DOC_STATUS & " = 'Active' " & _
'                   " and a." & gsCAT_PSES_DELETE_FLAG & " = 'N' "
'            If Trim(sAssignSubSystem) <> "" Then
'                sSQL = sSQL & " and a." & gsCAT_PSES_SUB_SYSTEM & " ='" & sAssignSubSystem & "' "
'            End If
'            Set colRaws = moProRawSql.QueryDatabase(sSQL)
'            If colRaws.Count > 0 Then
'                For lIdx = 1 To colRaws.Count
'                    If colRaws.Item(1).Item("EQCOMMENT") <> "" Then
'                        sEqCom = sEqCom & "," & colRaws.Item(1).Item("EQCOMMENT")
'                    End If
'                Next
'            End If
'        End If
'    End If
'
'    '切掉左邊的逗號
'    If Left(sEqCom, 1) = "," Then
'        sEqCom = Mid(sEqCom, 2)
'    End If
'    If Left(sStepCom, 1) = "," Then
'        sStepCom = Mid(sStepCom, 2)
'    End If
'
'    sEBoardComment = modCustom.GetLotEBoardInfo(moAppLog, moFwWIP, moFwWF, moCwMbx, moFwMDL, sLotID, sEqType2, "", sEqID) 'Subsys為空值參照WsLotStart
'    bFutActWithNoHold = modCustomUpdate.CheckFutActWithNoHold(moAppLog, moProRawSql, sLotID)
'
'    '僅需要TECN紅燈
'    If bFutActWithNoHold = True Or _
'       sEBoardComment <> "" Or _
'       sEqCom <> "" Or _
'       sStepCom <> "" Then
'        TECNCheck_RedOnly = True
'    End If
''----
'' Done
''----
'
'ExitHandler:
'    ' NOTE 1:
'    ' MUST CALL GetErrInfo() here first before another action
'    Call GetErrInfo(msMODULE_ID, sProcID, typErrInfo, Erl)
'    Call LogProcOut(msMODULE_ID, sProcID, typErrInfo, moAppLog)
'    ' <Your cleaning up codes goes here...>
'ErrorHandler:
'    If typErrInfo.lErrNumber Then
'        ' NOTE 2:
'        ' If you have custom handling of some Errors, please
'        ' UN-REMARED the following Select Case block!
'        ' Also, modify if neccessarily!!!
'        '---- Start of Select Case Block ----
'        Select Case typErrInfo.lErrNumber
'            Case glERR_INVALIDOBJECT
'                ' Retry code goes here...
'            Case Else
'                typErrInfo.sUserText = "Fail to execute application, please call IT support!!" & vbCrLf & _
'                                        "程式執行失敗, 請洽IT人員處理"
'            End Select
'        '---- Start of Select Case Block ----
'        On Error GoTo ExitHandler:
'        Call HandleError(False, typErrInfo, , moAppLog, False)
'    End If
'End Function


'================================================================================
' Sub: InitCheck()
'--------------------------------------------------------------------------------
' Description:  <Type your Sub description here...>
'--------------------------------------------------------------------------------
' Author:       Sam, CIT 2020-05-11
'--------------------------------------------------------------------------------
' Parameters:
'................................................................................
' ARGUMENTS
'   oLogCtrl            (I) [Optional] Valid reference to a Object object
'   Argument2           (I) <Description goes here...>
'   Argument3           (O) <Description goes here...>
'
' NON-LOCAL ARGS
'   NonLoc1         (I) <Description goes here...>
'   NonLoc2         (I) <Description goes here...>
'
'--------------------------------------------------------------------------------
' Revision History:
'................................................................................
' [REV 01] <AuthorName>, <CompanyName> <YYYY/MM/DD>
' 1) <Description goes here...>
'    <Line 2...>
'
' [REV 02] <AuthorName>, <CompanyName> <YYYY/MM/DD>
' 1) <Description goes here...>
'    <Line 2...>
'
'================================================================================
Private Function InitCheck(ByVal sLotID As String) As String
On Error GoTo ExitHandler:
Dim sProcID As String
Dim typErrInfo As tErrInfo

Dim sSQL As String
Dim colRS As Collection

Dim oLot As FwLot
Dim oEqp As FwEquipment
Dim sEqID As String
Dim sEqType2 As String
Dim sRuleCheck As String
Dim sErrMsg As String

'Add by Weilun on 20230525 for ReqNo.BE#202300074, BE#202300067 <start>
Dim colVirtualList      As Collection
Dim sInputLotID         As String
Dim bIsVirtualMerge     As Boolean
Dim bIsCPSmallLot       As Boolean
Dim colCurLotList       As Collection
Dim sVirtualLotId       As String
'Add by Weilun on 20230525 for ReqNo.BE#202300074, BE#202300067 <end>

'----
' Init
'----
    sProcID = "InitCheck"
    Call LogProcIn(msMODULE_ID, sProcID, moAppLog)
    
'----
' Condition Checking
'----
    ' <Put your condition checking codes here>...

'----
' Action
'----
    
    If Trim(sLotID) = "" Then
        InitCheck = "LotID is empty!"
        GoTo ExitHandler
    End If

    'Add by Weilun on 20230525 for ReqNo.BE#202300074, BE#202300067 <Start>
    
    sInputLotID = sLotID 'Java端會有的問題是, 處理上會以sLotId, 但是他們可能是用VLot掃進來的, 會出問題, 除非最後用VLot再丟回去
    Call CheckMergeType(moProRawSql, _
                        moAppLog, _
                        sLotID, _
                        bIsVirtualMerge, _
                        bIsCPSmallLot, _
                        sVirtualLotId)
    If bIsVirtualMerge = True And sVirtualLotId <> "" And sVirtualLotId = sLotID Then
        sVirtualLotId = sVirtualLotId
        
        Set colVirtualList = modCPMerge.CPScanLotID(moProRawSql, moAppLog, sVirtualLotId)
        sLotID = CStr(colVirtualList.Item(1).Item(gsCAT_TLI_LOT_ID)) '取得代表批(後續會再取得更詳細資料)
    Else
        sLotID = sLotID '輸入虛擬併批子批或一般批
    End If
    'Add by Weilun on 20230525 for ReqNo.BE#202300074, BE#202300067 <end>

    Set oLot = FwuRetrieveLot(moFwWIP, sLotID, moAppLog)
    If oLot Is Nothing Then
        InitCheck = "Lot:" & sLotID & " is not exists"
        GoTo ExitHandler
    End If
    
    If Not (oLot.CustomAttributes(gsLOT_CUSTOMATTR_STATUS) = gsLOTSTATUS_WAITR Or _
            oLot.CustomAttributes(gsLOT_CUSTOMATTR_STATUS) = gsLOTSTATUS_BREAK) Then
        InitCheck = "Lot status must be WAITR/BREAK !"
        GoTo ExitHandler
    End If
                
    If Not oLot.UnitTrace Then
        InitCheck = "Wafer has not identified!"
        GoTo ExitHandler
    End If
                    
    '*****
    '* Check Loc Id is null or not
    '*****
    If Len(Trim(oLot.CustomAttributes(modConstFwAttr.gsLOT_CUSTOMATTR_LOC_ID).Value)) <> 0 Then
        InitCheck = "此Lot在儲位內,請先執行下架作業."
        GoTo ExitHandler
    End If
    '*****
    
    If oLot.CustomAttributes(gsLOT_CUSTOMATTR_CUR_EQP_ID) <> "" Then
        sEqID = oLot.CustomAttributes(gsLOT_CUSTOMATTR_CUR_EQP_ID)
    ElseIf oLot.CustomAttributes(gsLOT_CUSTOMATTR_SPLITASSIGNEQID) <> "" Then
        sEqID = oLot.CustomAttributes(gsLOT_CUSTOMATTR_SPLITASSIGNEQID)
    Else
        sEqID = ""
    End If
    
    If Trim(sEqID) = "" Then
        InitCheck = "EqID is Empty!"
        GoTo ExitHandler
    End If
    
    Set oEqp = FwuRetrieveEqp(moFwMDL, sEqID, moAppLog)
    If oEqp Is Nothing Then
        InitCheck = "Invalid EQ:" & sEqID & " "
        GoTo ExitHandler
    End If
    
    If oEqp.Capacity = 0 Then
        InitCheck = "Equipment Capacity must greater then zero"
        GoTo ExitHandler
    End If
    
    If Not (oEqp.State = gsEQPSTATUS_IDLE) Then
        InitCheck = "Eq:" & sEqID & " status must be " & gsEQPSTATUS_IDLE & "!"
        GoTo ExitHandler
    End If
        
    sEqType2 = oEqp.CustomAttributes(gsEQP_CUSTOMATTR_EQ_TYPE2)
   
    sRuleCheck = OutRule(oLot, oEqp)
    If sRuleCheck <> "" Then
        InitCheck = sRuleCheck
        GoTo ExitHandler
    End If
    
    
'----
' Done
'----

ExitHandler:
    ' NOTE 1:
    ' MUST CALL GetErrInfo() here first before another action
    Call GetErrInfo(msMODULE_ID, sProcID, typErrInfo, Erl)
    Call LogProcOut(msMODULE_ID, sProcID, typErrInfo, moAppLog)
    ' <Your cleaning up codes goes here...>
ErrorHandler:
    If typErrInfo.lErrNumber Then
        InitCheck = typErrInfo.sErrDescription
        ' NOTE 2:
        ' If you have custom handling of some Errors, please
        ' UN-REMARED the following Select Case block!
        ' Also, modify if neccessarily!!!
        '---- Start of Select Case Block ----
        Select Case typErrInfo.lErrNumber
            Case glERR_INVALIDOBJECT
                ' Retry code goes here...
            Case Else
                typErrInfo.sUserText = "Fail to execute application, please call IT support!!" & vbCrLf & _
                                        "程式執行失敗, 請洽IT人員處理"
            End Select
        '---- Start of Select Case Block ----
        On Error GoTo ExitHandler:
        Call HandleError(False, typErrInfo, , moAppLog, False)
        Call RestartMain
    End If
End Function


'================================================================================
' Function: OutRule()
'--------------------------------------------------------------------------------
' Description:  Custom Rule: OutRule...
'--------------------------------------------------------------------------------
' Author:       Sam Chen , CIT 2020/05/12
'--------------------------------------------------------------------------------
' Parameters:
'................................................................................
' ARGUMENTS
'   oLot                (I) FwLot object reference
'   oEquipment          (I) FwEquipment object reference
'   oAttributes         (I) FwAttributes object reference
'   sReasonCode         (I) Reason code
'   oReturnAttributes   (I) Return FwAttributes object reference
'
' NON-LOCAL ARGS
'   moAppLog            (I) Reference to Object
'
' RETURN TYPE
'   String              (R) PASS/CANCEL/ABORT
'
'--------------------------------------------------------------------------------
' Revision History:
'................................................................................
' [REV 01] <AuthorName>, <CompanyName> <YYYY/MM/DD>
' 1) <Description goes here...>
'    <Line 2...>
'
' [REV 02] <AuthorName>, <CompanyName> <YYYY/MM/DD>
' 1) <Description goes here...>
'    <Line 2...>
'
'================================================================================
Public Function OutRule(ByVal oLot As FwLot, _
                        ByVal oEquipment As FwEquipment) As String
On Error GoTo ExitHandler:
Dim sProcID           As String
Dim typErrInfo        As tErrInfo

Dim sSQLGroup As String
Dim colRS As Collection
Dim bSkipLicence As Boolean

Dim sRtnMsg As String
'----
' Init
'----
    sProcID = "OutRule"
    Call LogProcIn(msMODULE_ID, sProcID, moAppLog) '"Entering Function...", oLogCtrl, glLOG_PROC, msMODULE_ID, sProcID)
    ' Log procedure arguments down to file...
    
    sRtnMsg = ""
    
'----
' Condition Checking
'----
    ' <Put your condition checking codes here>...

'----
' Action
'----
    '********************************
    '* Prepare and execute the rule action for 'OutRule'
    '*
    Dim sSQL As String, colSQLResult As Collection
    Dim iIdx As Integer
    Dim vResult As Variant
        
    If oEquipment Is Nothing Then GoTo ExitHandler
    
    bSkipLicence = False
    sSQLGroup = "select COUNT(*) from fwuserprofile a, fwuserprofile_pn2m b where a.sysid = b.fromid " & _
                " and b.keydata in ('" & gsUSERGROUP_WS_LEADER & "','" & gsUSERGROUP_FT_LEADER & "','" & gsUSERGROUP_SI & "','" & gsUSERGROUP_SUPER & "','" & gsUSERGROUP_MES_IT & "') " & _
                " and a.username='" & moFwOPR.ActiveUser.UserName & "' "
    Set colRS = moProRawSql.QueryDatabase(sSQLGroup)
    If colRS.Count > 0 Then
        If colRS.Item(1).Item(1) > 0 Then bSkipLicence = True
    End If
    If bSkipLicence = False Then
        If Not oEquipment.CustomAttributes(gsEQP_CUSTOMATTR_CERTITEM) Is Nothing Then
            If oEquipment.CustomAttributes(gsEQP_CUSTOMATTR_CERTITEM) <> "" Then
                sSQL = " select count(" & gsCAT_TEA_VALID_DATE & ") VALID_DATE " & _
                       " from " & gsCAT_TBL_EQ_AUTHORITY & _
                       " where " & gsCAT_TEA_CERTITEM & " ='" & _
                        oEquipment.CustomAttributes(gsEQP_CUSTOMATTR_CERTITEM) & "' and " & _
                                   gsCAT_TEA_VALID_DATE & " >= to_char(sysdate, 'YYYYMMDD HH24MISS') and " & _
                                   gsCAT_TEA_DELETE_FLAG & " <> 'Y' and " & _
                                   gsCAT_TEA_LICENCE_TYPE & " <> 'L1' "
                sSQL = sSQL & " and " & gsCAT_TEA_USERID & " = '" & moFwOPR.ActiveUser.UserName & "'"
                Set colSQLResult = moProRawSql.QueryDatabase(sSQL)
                If colSQLResult.Item(1).Item(1) = "0" Then
                    sRtnMsg = "UserID:" & moFwOPR.ActiveUser.UserName & vbNewLine & _
                                 "SORRY! No Authority to execute this EQPID!" & vbNewLine & _
                                 "對不起！您無權限執行此機台Run貨！"
                    GoTo ExitHandler
                End If
            End If
        End If
    End If
    sSQL = " select distinct " & gsCAT_TEQR_OUTRULE _
         & " from " & gsCAT_TBL_EQ_RULE _
         & " where upper(" & gsCAT_TEQR_EQID & ") = '" & UCase(oEquipment.Id) & "'" _
         & " and " & gsCAT_TEQR_OUTRULE & " is not null " _
         & " order by " & gsCAT_TEQR_OUTRULE
         
    Set colSQLResult = moProRawSql.QueryDatabase(sSQL)
    If colSQLResult.Count = 0 Then
        sRtnMsg = "No " & oEquipment.Id & " OutRule Config"
    End If
    
    OutRule = sRtnMsg
    
'----
' Done
'----
ExitHandler:
    ' NOTE 1:
    ' MUST CALL GetErrInfo() here first before another action
    Call GetErrInfo(msMODULE_ID, sProcID, typErrInfo, Erl)
    Call LogProcOut(msMODULE_ID, sProcID, typErrInfo, moAppLog)
    ' <Your cleaning up codes goes here...>
    On Error Resume Next
ErrorHandler:
    If typErrInfo.lErrNumber Then
        ' NOTE 2:
        ' If you have custom handling of some Errors, please
        ' UN-REMARED the following Select Case block!
        ' Also, modify if neccessarily!!!
        '---- Start of Select Case Block ----
        typErrInfo.sUserText = typErrInfo.sErrDescription
        Select Case typErrInfo.lErrNumber
            Case glERR_INVALIDACTION
                OutRule = gsRULE_CANCEL
            Case Else
                OutRule = gsRULE_ABORT
                ' ... etc ...
        End Select
        '---- Start of Select Case Block ----
        On Error GoTo ExitHandler:
        Call HandleError(False, typErrInfo, , moAppLog, True)
    End If
End Function


'================================================================================
' Sub: Process_LotWafer()
'--------------------------------------------------------------------------------
' Description:  <Type your Sub description here...>
'--------------------------------------------------------------------------------
' Author:       Sam, CIT 2020-05-11
'--------------------------------------------------------------------------------
' Parameters:
'................................................................................
' ARGUMENTS
'   oLogCtrl            (I) [Optional] Valid reference to a Object object
'   Argument2           (I) <Description goes here...>
'   Argument3           (O) <Description goes here...>
'
' NON-LOCAL ARGS
'   NonLoc1         (I) <Description goes here...>
'   NonLoc2         (I) <Description goes here...>
'
'--------------------------------------------------------------------------------
' Revision History:
'................................................................................
' [REV 01] <AuthorName>, <CompanyName> <YYYY/MM/DD>
' 1) <Description goes here...>
'    <Line 2...>
'
' [REV 02] <AuthorName>, <CompanyName> <YYYY/MM/DD>
' 1) <Description goes here...>
'    <Line 2...>
'
'================================================================================
Private Function Process_LotWafer(ByVal sLotID As String) As String
On Error GoTo ExitHandler:
Dim sProcID As String
Dim typErrInfo As tErrInfo

Dim sErrMsg As String
Dim oLot As FwLot
Dim oEqp As FwEquipment
Dim sEqID As String
Dim sEqType2 As String

Dim mfrmMain As frmCpSampling
Dim sWaferID As String
Dim sTECN As String
Dim sTecnInfo As String

Dim sSQL As String
Dim colRS As Collection

Dim sErunTicNO As String
Dim sStage As String

Dim sEQUserID As String
Dim sEQUserPW As String

'Add by Weilun on 20201216 for ReqNo.BE#202000478 <start>
Dim sAllWaferID         As String
Dim lIdx                As Long
Dim oComp               As FwComponent
'Add by Weilun on 20201216 for ReqNo.BE#202000478 <end>

'Add by Weilun on 20210223 for Project.CP Merge Test <start>
Dim colCurLotList       As Collection
Dim bIsVirtualMerge     As Boolean
Dim bIsCPSmallLot       As Boolean
Dim sErrInfo            As String
Dim sVirtualLotId       As String
Dim sVirAllWaferID      As String
Dim lIndex              As Long
Dim sUntestedWaferId    As String
Dim ofrmLotStart              As frmLotStartInfo

Dim sLotStatus          As String
Dim sScanLotID          As String
'Add by Weilun on 20210223 for Project.CP Merge Test <end>
Dim colVirtualList      As Collection 'Add by Weilun on 20230425 for ReqNo.BE#202300074, BE#202300067
Dim sInputLotID         As String     'Add by Weilun on 20230425 for ReqNo.BE#202300074, BE#202300067

'----
' Init
'----
    sProcID = "Process_LotWafer"
    Call LogProcIn(msMODULE_ID, sProcID, moAppLog) '"Entering Function...", moAppLog, glLOG_PROC, msMODULE_ID, sProcID)
    
    'Add by Weilun on 20230425 for ReqNo.BE#202300074, BE#202300067 <Start>
    
    sInputLotID = sLotID 'Java端會有的問題是, 處理上會以sLotId, 但是他們可能是用VLot掃進來的, 會出問題, 除非最後用VLot再丟回去
    Call CheckMergeType(moProRawSql, _
                        moAppLog, _
                        sLotID, _
                        bIsVirtualMerge, _
                        bIsCPSmallLot, _
                        sVirtualLotId)
    If bIsVirtualMerge = True And sVirtualLotId <> "" And sVirtualLotId = sLotID Then
        sVirtualLotId = sVirtualLotId
        
        Set colVirtualList = modCPMerge.CPScanLotID(moProRawSql, moAppLog, sVirtualLotId)
        sLotID = CStr(colVirtualList.Item(1).Item(gsCAT_TLI_LOT_ID)) '取得代表批(後續會再取得更詳細資料)
    Else
        sLotID = sLotID '輸入虛擬併批子批或一般批
    End If
    'Add by Weilun on 20230425 for ReqNo.BE#202300074, BE#202300067 <end>
    
    Set oLot = FwuRetrieveLot(moFwWIP, sLotID, moAppLog)
   
    If oLot.CustomAttributes(gsLOT_CUSTOMATTR_CUR_EQP_ID) <> "" Then
        sEqID = oLot.CustomAttributes(gsLOT_CUSTOMATTR_CUR_EQP_ID)
    ElseIf oLot.CustomAttributes(gsLOT_CUSTOMATTR_SPLITASSIGNEQID) <> "" Then
        sEqID = oLot.CustomAttributes(gsLOT_CUSTOMATTR_SPLITASSIGNEQID)
    Else
        sEqID = ""
    End If
        
    Set oEqp = FwuRetrieveEqp(moFwMDL, sEqID, moAppLog)
    
    sEqType2 = oEqp.CustomAttributes(gsEQP_CUSTOMATTR_EQ_TYPE2)
    
'----
' Condition Checking
'----
    ' <Put your condition checking codes here>...
    
'----
' Action
'----
    Call GetEQUserInfo(sLotID, sEqID, sEQUserID, sEQUserPW)
    
    
    'Add by Weilun on 20210223 for Project.CP Merge Test <start>
    
    Call CheckMergeType(moProRawSql, _
                        moAppLog, _
                        sLotID, _
                        bIsVirtualMerge, _
                        bIsCPSmallLot, _
                        sVirtualLotId)
                        
    '測後併批檢查
    If bIsCPSmallLot = True Then
        '派工/Dispatch改LotStart, Modify by Weilun on 20210316 for Project.CP Merge Test
        sErrMsg = "此為測後併批Lot，不允許LotStart，若要LotStart請先併批還原" & vbNewLine & _
                  "This lot is actual merge lot and can't be lotstart in this rule. Please call leader check."
        GoTo ExitHandler
    End If
    
    Set colCurLotList = New Collection

    '虛擬併批作業
    If bIsVirtualMerge = True And sVirtualLotId <> "" Then
        If CheckVirtualLotForSortAndBake(moProRawSql, _
                                        moAppLog, _
                                        moFwWIP, _
                                        sLotID, _
                                        sVirtualLotId, _
                                        sEqType2, _
                                        sErrInfo) = False Then
            'Modify by Weilun on 20210401 for Project.CP Merge Test
'            sErrMsg = "此為虛擬併批Lot，已不符合虛擬併批測試條件，請先執行(虛擬併批)完整還原。" & vbNewLine & _
'                      "This Prod / ProdLevel / PGM is not allowed to merge test, please split to original lot." & vbNewLine & _
'                      "虛擬併批檢核: " & sErrInfo
            sErrMsg = "此為虛擬併批Lot，已不符合虛擬併批測試條件，請先確認虛擬併批測試條件。" & vbNewLine & _
                      "Please confirm the testing conditions of this Virtual Merge lot." & vbNewLine & _
                      "虛擬併批檢核: " & sErrInfo
            GoTo ExitHandler
        End If
    
        If modCPMerge.CheckVirtualLotAfterStepRule(moProRawSql, _
                                                   moAppLog, _
                                                   moFwWIP, _
                                                   oLot.CurrentStep.Steps.Item(1).Id, _
                                                   oLot.CurrentStep.Steps.Item(1).CurrentRuleIndex, _
                                                   sVirtualLotId, _
                                                   colCurLotList, _
                                                   sErrInfo) = False Then
            sErrMsg = "此為虛擬併批，Lot: " & sErrInfo & "尚未到站" & vbNewLine & _
                      "This lot is virtual merge lot and " & sErrInfo & " is not in this step."
            GoTo ExitHandler
        End If
        'colCurLotList在txtLotID此階段會用到
        'colCurLotList雖然應該存起來, 不過因為M5 Server沒有全域變數, 因此這票檢查在LotStart都要再檢查一次
        
        'Add by Weilun on 20210401 for Project.CP Merge Test <start>
        '針對Hold進行提示
        For lIndex = 1 To colCurLotList.Count
            sScanLotID = colCurLotList(lIndex)
            
            sLotStatus = ""
            sErrInfo = ""
            sSQL = "select " & gsCAT_TLATT_LOTSTATUS1 & " " & _
                    " from " & gsCAT_TBL_LOT_ATTRIBUTE & " a " & _
                   " where " & gsCAT_TLATT_LOTID & " = '" & sScanLotID & "' "
        
            Set colRS = moProRawSql.QueryDatabase(sSQL)
            If colRS.Count = 1 Then
                sLotStatus = colRS.Item(1).Item(gsCAT_TLATT_LOTSTATUS1)
            End If
            
            If sLotStatus = gsLOTSTATUS_HOLD Then
                sErrInfo = "Lot: " & sScanLotID & "被Hold住"
            End If
            
            If sErrInfo <> "" Then
                sErrMsg = "此為虛擬併批Lot，已不符合虛擬併批測試條件，請先確認虛擬併批測試條件。" & vbNewLine & _
                          "Please confirm the testing conditions of this Virtual Merge lot." & vbNewLine & _
                          "虛擬併批檢核: " & sErrInfo
                GoTo ExitHandler
            End If

        Next
        'Add by Weilun on 20210401 for Project.CP Merge Test <end>
        
        '準備AssignWaferID相關資料
        Set ofrmLotStart = New frmLotStartInfo
        Load ofrmLotStart
        With ofrmLotStart
            Set .MainTraceLog = moAppLog
            Set .ProRawSqlControl = moProRawSql
            
            .Init
            '準備AssignWaferID相關資料
            If ofrmLotStart.PrepareVirtualMapping(sVirtualLotId, colCurLotList, sVirAllWaferID) = False Then
                sErrMsg = "虛擬併批取得SlotNo異常, 請檢查Virtual Merge的資料是否完整." & vbNewLine & _
                          "Please check the SlotNo info. of Virtual Merge data."
                GoTo ExitHandler
            End If
        End With
    Else
        colCurLotList.Add oLot.Id
    End If
    
    If sVirtualLotId <> "" Then 'Add by Weilun on 20210223 for Project.CP Merge Test
        sAllWaferID = sVirAllWaferID
    Else
        'Add by Weilun on 20201216 for ReqNo.BE#202000478 <start>
        'PS. 前面已經有用oLot物件了, 物件不存在由ErrorHandler處理
        '確認lot有哪些Wafer, 有的才可以供使用者勾選
        For lIdx = 1 To 25
            Set oComp = oLot.Components.Item(Format(lIdx, "00"))
            If Not oComp Is Nothing Then
                sAllWaferID = sAllWaferID & "," & Format(lIdx, "00")
            End If
        Next lIdx
    End If
        
    '去掉開頭的","
    If Left(sAllWaferID, 1) = "," Then
        sAllWaferID = Mid(sAllWaferID, 2)
    End If
    
    If sAllWaferID <> "" Then
        sAllWaferID = Replace(sAllWaferID, ",", ";")
    End If
    'Add by Weilun on 20201216 for ReqNo.BE#202000478 <end>
    
    For lIndex = 1 To colCurLotList.Count 'Add by Weilun on 20210223 for Project.CP Merge Test
        sLotID = colCurLotList(lIndex)
        'Modified by Samson on 20261214 for release memory
        Set mfrmMain = New frmCpSampling
        Load mfrmMain
        With mfrmMain
           Set .CwMbxControl = moCwMbx
           Set .FwMDLControl = moFwMDL
           Set .FwWIPControl = moFwWIP
           Set .FwOPRControl = moFwOPR
           Set .FwPRPControl = moFwPRP
           Set .FwWFControl = moFwWF
           Set .FwCATControl = moFwCAT
           Set .MainTraceLog = moAppLog
           Set .ProRawSqlControl = moProRawSql
               .RuleName = msRuleName
               .LotID = sLotID
               .Init
               sWaferID = .UntestedWaferId
        End With
        Unload mfrmMain
        Set mfrmMain = Nothing
        
        DoEvents '為了記憶體釋放的嘗試追加項, Add by Weilun on 20210531 for M5 Server 改善
        
        If sVirtualLotId <> "" Then
            Call ofrmLotStart.SetVirtualMappingCheck(ofrmLotStart.MAPPING_SYSTEM_COL, sWaferID, sLotID)
        End If
    Next

    'Add by Weilun on 20210223 for Project.CP Merge Test <start>
    If sVirtualLotId <> "" Then
        sWaferID = ofrmLotStart.GetVirtualMappingCheck(ofrmLotStart.MAPPING_SYSTEM_COL)
    Else '原本的
        sWaferID = sWaferID
    End If
    'Add by Weilun on 20210223 for Project.CP Merge Test <end>

    If sWaferID <> "" Then
        sWaferID = Replace(sWaferID, ",", ";")
    End If
        
    'Mark by Weilun on 20210317 for Project.CP Merge Test <start>
'    If TECNCheck_RedOnly(sLotID, sEqID, sEqType2) = True Then
'        sTecn = "Y"
'        sTecnInfo = GetTECNInfo(sLotID, sEqID)
'    Else
'        sTecn = "N"
'    End If
    'Mark by Weilun on 20210317 for Project.CP Merge Test <end>

    
    'Add by Weilun on 20210317 for Project.CP Merge Test <start>
    sTECN = "N" 'Default
    'Mark by Weilun on 20210831 for Project.BE 工業 3.5 Phase 36 - CP AGV導入專案 <start>
'    For lIndex = 1 To colCurLotList.Count
'        sLotID = colCurLotList(lIndex)
'        If TECNCheck_RedOnly(sLotID, sEqID, sEqType2) = True Then
'            sTecn = "Y"
'            Exit For
'        End If
'    Next
'
'    If sTecn = "Y" Then
'        sTecnInfo = GetTECNInfo(colCurLotList, sEqID)
'    End If
'    'Add by Weilun on 20210317 for Project.CP Merge Test <end>
    'Mark by Weilun on 20210831 for Project.BE 工業 3.5 Phase 36 - CP AGV導入專案 <end>
            
    'sLotID 改 oLotId, Modify by Weilun on 20210406 for Project.CP Merge Test
'    Process_LotWafer = SetXMLTag("FLAG", "LotWafer") & _
'                       SetXMLTag("PF", "P") & _
'                       SetXMLTag("LOTID", oLot.Id) & _
'                       SetXMLTag("ALLWAFER", sAllWaferID) & _
'                       SetXMLTag("WAFER", sWaferID) & _
'                       SetXMLTag("EQID", sEqID) & _
'                       SetXMLTag("EQUSER", sEQUserID) & _
'                       SetXMLTag("EQPW", sEQUserPW) & _
'                       SetXMLTag("RED", sTECN)
'
    'Modify by Weilun on 20230425 for ReqNo.BE#202300074, BE#202300067
    'Java端好像在LotWafer階段, 會比對送出和回傳的LotID, 所以不能變動
    '但是LotStart完, 目前已有取代成V開頭的架構, 那邊暫時維持
    'sLotID改sInputLotID
    Process_LotWafer = SetXMLTag("FLAG", "LotWafer") & _
                       SetXMLTag("PF", "P") & _
                       SetXMLTag("LOTID", sInputLotID) & _
                       SetXMLTag("ALLWAFER", sAllWaferID) & _
                       SetXMLTag("WAFER", sWaferID) & _
                       SetXMLTag("EQID", sEqID) & _
                       SetXMLTag("EQUSER", sEQUserID) & _
                       SetXMLTag("EQPW", sEQUserPW) & _
                       SetXMLTag("RED", sTECN)
                       
    'Mark by Weilun on 20210831 for Project.BE 工業 3.5 Phase 36 - CP AGV導入專案 <start>
'    If sTecn = "Y" Then
'        Process_LotWafer = Process_LotWafer & sTecnInfo
'    End If
    'Mark by Weilun on 20210831 for Project.BE 工業 3.5 Phase 36 - CP AGV導入專案 <end>
    
    'Mark by Weilun on 20210526 for M5 Server 改善
'    If sVirtualLotId <> "" Then 'Add by Weilun on 20210223 for Project.CP Merge Test
'        Unload ofrmLotStart
'    End If
    
'----
' Done
'----

ExitHandler:
    'Add by Weilun on 20210526 for M5 Server 改善<start>
    'Modified by Samson on 20261214 on Release memory
    If sErrMsg <> "" Then
        Process_LotWafer = SetXMLTag("FLAG", "LotWafer") & _
                           SetXMLTag("PF", "F") & _
                           SetXMLTag("LOTID", sLotID) & _
                           SetXMLTag("FAILREASON", sErrMsg)
        Call SendToCPMonitor(gsEVENT_TYPE_AGV_LS_ERROR, sLotID, sEqID, sErrMsg, sSQL)
    End If
    
    Call GetErrInfo(msMODULE_ID, sProcID, typErrInfo, Erl)
    Call LogProcOut(msMODULE_ID, sProcID, typErrInfo, moAppLog)
    On Error GoTo -1

    On Error Resume Next
    If Not ofrmLotStart Is Nothing Then
        Unload ofrmLotStart
        Set ofrmLotStart = Nothing
    End If
    If Not mfrmMain Is Nothing Then
        Unload mfrmMain
        Set mfrmMain = Nothing
    End If
    Set oLot = Nothing
    Set oEqp = Nothing
    Set colRS = Nothing
    Set colCurLotList = Nothing
    Set colVirtualList = Nothing
    On Error GoTo 0
    ' <Your cleaning up codes goes here...>
ErrorHandler:
    If typErrInfo.lErrNumber Then
        Process_LotWafer = SetXMLTag("FLAG", "LotWafer") & _
                           SetXMLTag("PF", "F") & _
                           SetXMLTag("LOTID", sLotID) & _
                           SetXMLTag("FAILREASON", typErrInfo.sErrDescription)
                           'Modified by Samson on 20241127 shorten log
                           Call SendToCPMonitor(gsEVENT_TYPE_AGV_LS_ERROR, sLotID, sEqID, typErrInfo.sErrDescription, sSQL) 'Add by Weilun on 20211216 for Project.BE 工業 3.5 Phase 39 - CP AGV導入專案 - 建立 AGV 派工 & Status 監控系統
                           If mbRestarting Then Exit Function
                                   
        ' NOTE 2:
        ' If you have custom handling of some Errors, please
        ' UN-REMARED the following Select Case block!
        ' Also, modify if neccessarily!!!
        '---- Start of Select Case Block ----
        Select Case typErrInfo.lErrNumber
            Case glERR_INVALIDOBJECT
                ' Retry code goes here...
            Case Else
                typErrInfo.sUserText = "Fail to execute application, please call IT support!!" & vbCrLf & _
                                        "程式執行失敗, 請洽IT人員處理"
            End Select
        '---- Start of Select Case Block ----
        On Error GoTo ExitHandler:
        Call HandleError(False, typErrInfo, , moAppLog, False, sSQL)
        Call RestartMain
    End If

End Function

''================================================================================
'' Sub: GetTECNInfo()
''--------------------------------------------------------------------------------
'' Description:  <Type your Sub description here...>
''--------------------------------------------------------------------------------
'' Author:       Sam, CIT 2020-05-11
''--------------------------------------------------------------------------------
'' Parameters:
''................................................................................
'' ARGUMENTS
''   oLogCtrl            (I) [Optional] Valid reference to a Object object
''   Argument2           (I) <Description goes here...>
''   Argument3           (O) <Description goes here...>
''
'' NON-LOCAL ARGS
''   NonLoc1         (I) <Description goes here...>
''   NonLoc2         (I) <Description goes here...>
''
''--------------------------------------------------------------------------------
'' Revision History:
''................................................................................
'' [REV 01] <AuthorName>, <CompanyName> <YYYY/MM/DD>
'' 1) <Description goes here...>
''    <Line 2...>
''
'' [REV 02] <AuthorName>, <CompanyName> <YYYY/MM/DD>
'' 1) <Description goes here...>
''    <Line 2...>
''
''================================================================================
'Private Function GetTECNInfo(ByVal sLotID As String, ByVal sEqID As String) As String
'On Error GoTo ExitHandler:
'Dim sProcID As String
'Dim typErrInfo As tErrInfo
'
'Dim sSQL As String
'Dim colRS As Collection
'
'Dim oLot As FwLot
'Dim oEqp As FwEquipment
'
'Dim lIdx As Long
'
'Dim sPath As String
'Dim sStage As String
'Dim sProdGroup As String
'Dim sStepID As String
'Dim sStepName As String
'Dim sErunTicNO As String
'Dim sAssignSubSystem As String
'Dim sAssignProbecardType As String
'Dim sTECNLotID As String
'Dim sSapRwNo As String
'
'Dim sEqType2 As String
'Dim sIPN As String
'
'Dim sRtnMsg As String
'
'Dim ofrmTECN As Object
'
'Dim sDocNo As String
'Dim sTecnNO As String
'Dim sPgId As String
'Dim sPgName As String
'Dim sTemp As String
'Dim sProcessTime As String
'
'Dim sNote As String
'Dim sFutureAction As String
'Dim sEBoardDocNo As String
'Dim sEBoardComment As String
'Dim sEBoardTECNNo As String
'Dim sEBoardTECNComment As String
'
''----
'' Init
''----
'    sProcID = "GetTECNInfo"
'    Call LogProcIn(msMODULE_ID, sProcID, moAppLog)
'
'    Set oLot = FwuRetrieveLot(moFwWIP, sLotID, moAppLog)
'    Set oEqp = FwuRetrieveEqp(moFwMDL, sEqID, moAppLog)
'    If Not (oEqp Is Nothing) Then
'        sEqType2 = oEqp.CustomAttributes(gsEQP_CUSTOMATTR_EQ_TYPE2)
'    End If
'
''----
'' Condition Checking
''----
'    ' <Put your condition checking codes here>...
'
''----
'' Action
''----
'
'    sSQL = "select a." & gsCAT_TLATT_IPN & " , a." & gsCAT_TLATT_STAGE & " " & _
'           ", a." & gsCAT_TLATT_ROUTE & " ,b." & gsCAT_TLI_ERUNTICNO & " ,b." & gsCAT_TLI_SAPRWNO & " " & _
'           " ,a." & gsCAT_TLATT_PRODGROUP & " , a." & gsCAT_TLATT_STEPID & " " & _
'           " ,a." & gsCAT_TLATT_STEPNAME & " , a." & gsCAT_TLATT_ROUTE & " " & _
'           " ,b." & gsCAT_TLI_ASSIGNPROBECARD & " , b." & gsCAT_TLI_ASSIGNSUBSYSTEM & " " & _
'           " , b." & gsCAT_TLI_TECN_LOT_ID & " " & _
'           " from " & gsCAT_TBL_LOT_ATTRIBUTE & " a , " & gsCAT_TBL_LOT_INFO & " b " & _
'           " where a." & gsCAT_TLATT_LOTID & " = b." & gsCAT_TLI_LOT_ID & " " & _
'           " and a." & gsCAT_TLATT_LOTID & " = '" & sLotID & "' "
'    Set colRS = moProRawSql.QueryDatabase(sSQL)
'    If colRS.Count > 0 Then
'        sIPN = colRS.Item(1).Item(gsCAT_TLATT_IPN)
'        sPath = colRS.Item(1).Item(gsCAT_TLATT_ROUTE)
'        sStage = colRS.Item(1).Item(gsCAT_TLATT_STAGE)
'        sProdGroup = colRS.Item(1).Item(gsCAT_TLATT_PRODGROUP)
'        sStepID = colRS.Item(1).Item(gsCAT_TLATT_STEPID)
'        sStepName = colRS.Item(1).Item(gsCAT_TLATT_STEPNAME)
'        sErunTicNO = colRS.Item(1).Item(gsCAT_TLI_ERUNTICNO)
'        sSapRwNo = colRS.Item(1).Item(gsCAT_TLI_SAPRWNO)
'        sAssignProbecardType = colRS.Item(1).Item(gsCAT_TLI_ASSIGNPROBECARD)
'        sAssignSubSystem = colRS.Item(1).Item(gsCAT_TLI_ASSIGNSUBSYSTEM)
'        sTECNLotID = colRS.Item(1).Item(gsCAT_TLI_TECN_LOT_ID)
'    End If
'
'    Set ofrmTECN = New frmTECN
'    Load ofrmTECN
'    With ofrmTECN
'        Set .FwOPRControl = moFwOPR
'        Set .FwMDLControl = moFwMDL
'        Set .FwCATControl = moFwCAT
'        Set .FwWFControl = moFwWF
'        Set .FwWIPControl = moFwWIP
'        Set .FwPRPControl = moFwPRP
'        Set .CwMbxControl = moCwMbx
'        Set .MainTraceLog = moAppLog
'        Set .ProRawSqlControl = moProRawSql
'        .LotID = sLotID
'        .EqpID = sEqID
'        .SubSysType = sAssignSubSystem
'        .Init
'        sDocNo = .lblDocNo.Caption
'
'
'
'        sTecnNO = .lblTecnNo(0).Caption
'        'Add by Weilun on 20201222 for ReqNo.BE#202000478 <start>
'        If .lblTecnNo(0).Caption <> "" Then
'            sTecnNO = sTecnNO & "," & GetWebDocumentURL(CStr(.lblTecnNo(0).Caption))
'        End If
'        'Add by Weilun on 20201222 for ReqNo.BE#202000478 <end>
'        For lIdx = 1 To 5
'            If .lblTecnNo(lIdx).Caption <> "" Then
'                sTecnNO = sTecnNO & "," & .lblTecnNo(lIdx).Caption
'                sTecnNO = sTecnNO & "," & GetWebDocumentURL(CStr(.lblTecnNo(lIdx).Caption)) 'Add by Weilun on 20201222 for ReqNo.BE#202000478
'            End If
'        Next
'
'
'
'        sPgId = .lblPgId.Caption
'        sPgName = .lblPgName.Caption
'        sTemp = .lblTemp.Caption
'        sProcessTime = .lblProcTime.Caption
'
'
'
'        sErunTicNO = .lblErunTicNO.Caption
'        'Add by Weilun on 20201222 for ReqNo.BE#202000478 <start>
'        If .lblErunTicNO.Caption <> "" Then
'            sErunTicNO = sErunTicNO & "," & GetWebDocumentURL(CStr(.lblErunTicNO.Caption))
'        End If
'        'Add by Weilun on 20201222 for ReqNo.BE#202000478 <end>
'
'
'
'        sSapRwNo = .lblSapRwNo.Caption
'        'Add by Weilun on 20201222 for ReqNo.BE#202000478 <start>
'        If .lblSapRwNo.Caption <> "" Then
'            sSapRwNo = sSapRwNo & "," & GetWebDocumentURL(CStr(.lblSapRwNo.Caption))
'        End If
'        'Add by Weilun on 20201222 for ReqNo.BE#202000478 <end>
'
'
'
'        sNote = ConvertCharforXML(.rtfTECN.Text)
'        sFutureAction = ConvertCharforXML(.rtfFutAct.Text)
'
'
'
'        sEBoardTECNNo = .lblEBoardDocNo(0)
'        'Add by Weilun on 20201222 for ReqNo.BE#202000478 <start>
'        If .lblEBoardDocNo(0).Caption <> "" Then
'            sEBoardTECNNo = sEBoardTECNNo & "," & GetWebDocumentURL(CStr(.lblEBoardDocNo(0).Caption))
'        End If
'        'Add by Weilun on 20201222 for ReqNo.BE#202000478 <end>
'        For lIdx = 1 To 5
'            If .lblEBoardDocNo(lIdx).Caption <> "" Then
'                sEBoardTECNNo = sEBoardTECNNo & "," & .lblEBoardDocNo(lIdx).Caption
'                sEBoardTECNNo = sEBoardTECNNo & "," & GetWebDocumentURL(CStr(.lblEBoardDocNo(lIdx).Caption)) 'Add by Weilun on 20201222 for ReqNo.BE#202000478
'            End If
'        Next
'        sEBoardTECNComment = ConvertCharforXML(.rtfEBoard.Text)
'
'
'
'        sEBoardDocNo = .lblEBoardDocNo(6)
'        'Add by Weilun on 20201222 for ReqNo.BE#202000478 <start>
'        If .lblEBoardDocNo(6).Caption <> "" Then
'            sEBoardDocNo = sEBoardDocNo & "," & GetWebDocumentURL(CStr(.lblEBoardDocNo(6).Caption))
'        End If
'        'Add by Weilun on 20201222 for ReqNo.BE#202000478 <end>
'        For lIdx = 7 To 11
'            If .lblEBoardDocNo(lIdx).Caption <> "" Then
'                sEBoardDocNo = sEBoardDocNo & "," & .lblEBoardDocNo(lIdx).Caption
'                sEBoardDocNo = sEBoardDocNo & "," & GetWebDocumentURL(CStr(.lblEBoardDocNo(lIdx).Caption)) 'Add by Weilun on 20201222 for ReqNo.BE#202000478
'            End If
'        Next
'         sEBoardComment = ConvertCharforXML(.rtfEBoard2.Text)
'    End With
'    Unload ofrmTECN
'
'    GetTECNInfo = SetXMLTag("DOCNO", sDocNo) & SetXMLTag("TECN_NO", sTecnNO) & _
'                  SetXMLTag("PGID", sPgId) & SetXMLTag("PGNAME", sPgName) & _
'                  SetXMLTag("TEMP", sTemp) & SetXMLTag("PROCESSTIME", sProcessTime) & _
'                  SetXMLTag("ERUNTICNO", sErunTicNO) & SetXMLTag("SAPRWNO", sSapRwNo) & _
'                  SetXMLTag("NOTE", sNote) & SetXMLTag("FUTUREACTION", sFutureAction) & _
'                  SetXMLTag("EBOARDTECNNO", sEBoardTECNNo) & SetXMLTag("EBOARDTECN", sEBoardTECNComment) & _
'                  SetXMLTag("EBOARDDOCNO", sEBoardDocNo) & SetXMLTag("EBOARD", sEBoardComment)
'
'    GetTECNInfo = SetXMLTag("TECN_INFO", GetTECNInfo)
'
''----
'' Done
''----
'
'ExitHandler:
'    ' NOTE 1:
'    ' MUST CALL GetErrInfo() here first before another action
'    Call GetErrInfo(msMODULE_ID, sProcID, typErrInfo, Erl)
'    Call LogProcOut(msMODULE_ID, sProcID, typErrInfo, moAppLog)
'    ' <Your cleaning up codes goes here...>
'ErrorHandler:
'    If typErrInfo.lErrNumber Then
'        ' NOTE 2:
'        ' If you have custom handling of some Errors, please
'        ' UN-REMARED the following Select Case block!
'        ' Also, modify if neccessarily!!!
'        '---- Start of Select Case Block ----
'        Select Case typErrInfo.lErrNumber
'            Case glERR_INVALIDOBJECT
'                ' Retry code goes here...
'            Case Else
'                typErrInfo.sUserText = "Fail to execute application, please call IT support!!" & vbCrLf & _
'                                        "程式執行失敗, 請洽IT人員處理"
'            End Select
'        '---- Start of Select Case Block ----
'        On Error GoTo ExitHandler:
'        Call HandleError(False, typErrInfo, , moAppLog, True)
'    End If
'End Function

'================================================================================
' Sub: GetTECNInfo()
'--------------------------------------------------------------------------------
' Description:  <Type your Sub description here...>
'--------------------------------------------------------------------------------
' Author:       Sam, CIT 2020-05-11
'               Weilun, MXIC 2021-03-17
'--------------------------------------------------------------------------------
' Parameters:
'................................................................................
' ARGUMENTS
'   oLogCtrl            (I) [Optional] Valid reference to a Object object
'   Argument2           (I) <Description goes here...>
'   Argument3           (O) <Description goes here...>
'
' NON-LOCAL ARGS
'   NonLoc1         (I) <Description goes here...>
'   NonLoc2         (I) <Description goes here...>
'
'--------------------------------------------------------------------------------
' Revision History:
'................................................................................
' [REV 01] <AuthorName>, <CompanyName> <YYYY/MM/DD>
' 1) <Description goes here...>
'    <Line 2...>
'
' [REV 02] <AuthorName>, <CompanyName> <YYYY/MM/DD>
' 1) <Description goes here...>
'    <Line 2...>
'
'================================================================================
Private Function GetTECNInfo(ByVal colCurLotList As Collection, ByVal sEqID As String) As String
On Error GoTo ExitHandler:
Dim sProcID As String
Dim typErrInfo As tErrInfo

Dim sSQL As String
Dim colRS As Collection

Dim oLot As FwLot
Dim oEqp As FwEquipment

Dim lIdx As Long

Dim sPath As String
Dim sStage As String
Dim sProdGroup As String
Dim sStepID As String
Dim sStepName As String
Dim sErunTicNO As String
Dim sAssignSubSystem As String
Dim sAssignProbecardType As String
Dim sTecnLotID As String
Dim sSapRwNo As String

Dim sEqType2 As String
Dim sIPN As String

Dim sRtnMsg As String

Dim ofrmTECN As Object

Dim sDocNo As String
Dim sTecnNO As String
Dim sPgId As String
Dim sPgName As String
Dim sTemp As String
Dim sProcessTime As String

Dim sNote As String
Dim sFutureAction As String
Dim sEBoardDocNo As String
Dim sEBoardComment As String
Dim sEBoardTECNNo As String
Dim sEBoardTECNComment As String

Dim lIndex                  As Long
Dim sLotID                  As String

Dim sAll_LotID              As String
Dim sAll_DocNo              As String
Dim sAll_TecnNO             As String
Dim sAll_PgId               As String
Dim sAll_PgName             As String
Dim sAll_Temp               As String
Dim sAll_ProcessTime        As String
Dim sAll_ErunTicNO          As String
Dim sAll_SapRwNo            As String
Dim sAll_Note               As String
Dim sAll_FutureAction       As String
Dim sAll_EBoardTECNNo       As String
Dim sAll_EBoardTECNComment  As String
Dim sAll_EBoardDocNo        As String
Dim sAll_EBoardComment      As String

Dim sCat As String

'----
' Init
'----
    sProcID = "GetTECNInfo"
    Call LogProcIn(msMODULE_ID, sProcID, moAppLog)
    
    sCat = "#;#"

    
    Set oEqp = FwuRetrieveEqp(moFwMDL, sEqID, moAppLog)
    If Not (oEqp Is Nothing) Then
        sEqType2 = oEqp.CustomAttributes(gsEQP_CUSTOMATTR_EQ_TYPE2)
    End If
    
    Set ofrmTECN = New frmTECN 'Add by Weilun on 20210531 for M5 Server 改善
    
'----
' Condition Checking
'----
    ' <Put your condition checking codes here>...

'----
' Action
'----
    For lIndex = 1 To colCurLotList.Count 'Add by Weilun on 20210223 for Project.CP Merge Test
        sLotID = colCurLotList(lIndex)
        
        Set oLot = FwuRetrieveLot(moFwWIP, sLotID, moAppLog)
        sSQL = "select a." & gsCAT_TLATT_IPN & " , a." & gsCAT_TLATT_STAGE & " " & _
               ", a." & gsCAT_TLATT_ROUTE & " ,b." & gsCAT_TLI_ERUNTICNO & " ,b." & gsCAT_TLI_SAPRWNO & " " & _
               " ,a." & gsCAT_TLATT_PRODGROUP & " , a." & gsCAT_TLATT_STEPID & " " & _
               " ,a." & gsCAT_TLATT_STEPNAME & " , a." & gsCAT_TLATT_ROUTE & " " & _
               " ,b." & gsCAT_TLI_ASSIGNPROBECARD & " , b." & gsCAT_TLI_ASSIGNSUBSYSTEM & " " & _
               " , b." & gsCAT_TLI_TECN_LOT_ID & " " & _
               " from " & gsCAT_TBL_LOT_ATTRIBUTE & " a , " & gsCAT_TBL_LOT_INFO & " b " & _
               " where a." & gsCAT_TLATT_LOTID & " = b." & gsCAT_TLI_LOT_ID & " " & _
               " and a." & gsCAT_TLATT_LOTID & " = '" & sLotID & "' "
        Set colRS = moProRawSql.QueryDatabase(sSQL)
        If colRS.Count > 0 Then
            sIPN = colRS.Item(1).Item(gsCAT_TLATT_IPN)
            sPath = colRS.Item(1).Item(gsCAT_TLATT_ROUTE)
            sStage = colRS.Item(1).Item(gsCAT_TLATT_STAGE)
            sProdGroup = colRS.Item(1).Item(gsCAT_TLATT_PRODGROUP)
            sStepID = colRS.Item(1).Item(gsCAT_TLATT_STEPID)
            sStepName = colRS.Item(1).Item(gsCAT_TLATT_STEPNAME)
            sErunTicNO = colRS.Item(1).Item(gsCAT_TLI_ERUNTICNO)
            sSapRwNo = colRS.Item(1).Item(gsCAT_TLI_SAPRWNO)
            sAssignProbecardType = colRS.Item(1).Item(gsCAT_TLI_ASSIGNPROBECARD)
            sAssignSubSystem = colRS.Item(1).Item(gsCAT_TLI_ASSIGNSUBSYSTEM)
            sTecnLotID = colRS.Item(1).Item(gsCAT_TLI_TECN_LOT_ID)
        End If
                
'        Set ofrmTECN = New frmTECN '往前移, Mark by Weilun on 20210531 for M5 Server
        Load ofrmTECN
        With ofrmTECN
            Set .FwOPRControl = moFwOPR
            Set .FwMDLControl = moFwMDL
            Set .FwCATControl = moFwCAT
            Set .FwWFControl = moFwWF
            Set .FwWIPControl = moFwWIP
            Set .FwPRPControl = moFwPRP
            Set .CwMbxControl = moCwMbx
            Set .MainTraceLog = moAppLog
            Set .ProRawSqlControl = moProRawSql
            .LotID = sLotID
            .EqpID = sEqID
            .SubSysType = sAssignSubSystem
            .Init
            sDocNo = .lblDocNo.Caption
            
            
            
            sTecnNO = .lblTecnNo(0).Caption
            'Add by Weilun on 20201222 for ReqNo.BE#202000478 <start>
            If .lblTecnNo(0).Caption <> "" Then
                sTecnNO = sTecnNO & "," & GetWebDocumentURL(CStr(.lblTecnNo(0).Caption))
            End If
            'Add by Weilun on 20201222 for ReqNo.BE#202000478 <end>
            For lIdx = 1 To 5
                If .lblTecnNo(lIdx).Caption <> "" Then
                    sTecnNO = sTecnNO & "," & .lblTecnNo(lIdx).Caption
                    sTecnNO = sTecnNO & "," & GetWebDocumentURL(CStr(.lblTecnNo(lIdx).Caption)) 'Add by Weilun on 20201222 for ReqNo.BE#202000478
                End If
            Next
            
            
            
            sPgId = .lblPgId.Caption
            sPgName = .lblPgName.Caption
            sTemp = .lblTemp.Caption
            sProcessTime = .lblProcTime.Caption
            
            
            
            sErunTicNO = .lblErunTicNo.Caption
            'Add by Weilun on 20201222 for ReqNo.BE#202000478 <start>
            If .lblErunTicNo.Caption <> "" Then
                sErunTicNO = sErunTicNO & "," & GetWebDocumentURL(CStr(.lblErunTicNo.Caption))
            End If
            'Add by Weilun on 20201222 for ReqNo.BE#202000478 <end>
    
    
    
            sSapRwNo = .lblSapRwNo.Caption
            'Add by Weilun on 20201222 for ReqNo.BE#202000478 <start>
            If .lblSapRwNo.Caption <> "" Then
                sSapRwNo = sSapRwNo & "," & GetWebDocumentURL(CStr(.lblSapRwNo.Caption))
            End If
            'Add by Weilun on 20201222 for ReqNo.BE#202000478 <end>
            
            
            
            sNote = ConvertCharforXML(.rtfTECN.Text)
            sFutureAction = ConvertCharforXML(.rtfFutAct.Text)
            
            
            
            sEBoardTECNNo = .lblEBoardDocNo(0)
            'Add by Weilun on 20201222 for ReqNo.BE#202000478 <start>
            If .lblEBoardDocNo(0).Caption <> "" Then
                sEBoardTECNNo = sEBoardTECNNo & "," & GetWebDocumentURL(CStr(.lblEBoardDocNo(0).Caption))
            End If
            'Add by Weilun on 20201222 for ReqNo.BE#202000478 <end>
            For lIdx = 1 To 5
                If .lblEBoardDocNo(lIdx).Caption <> "" Then
                    sEBoardTECNNo = sEBoardTECNNo & "," & .lblEBoardDocNo(lIdx).Caption
                    sEBoardTECNNo = sEBoardTECNNo & "," & GetWebDocumentURL(CStr(.lblEBoardDocNo(lIdx).Caption)) 'Add by Weilun on 20201222 for ReqNo.BE#202000478
                End If
            Next
            sEBoardTECNComment = ConvertCharforXML(.rtfEBoard.Text)
            
            
            
            sEBoardDocNo = .lblEBoardDocNo(6)
            'Add by Weilun on 20201222 for ReqNo.BE#202000478 <start>
            If .lblEBoardDocNo(6).Caption <> "" Then
                sEBoardDocNo = sEBoardDocNo & "," & GetWebDocumentURL(CStr(.lblEBoardDocNo(6).Caption))
            End If
            'Add by Weilun on 20201222 for ReqNo.BE#202000478 <end>
            For lIdx = 7 To 11
                If .lblEBoardDocNo(lIdx).Caption <> "" Then
                    sEBoardDocNo = sEBoardDocNo & "," & .lblEBoardDocNo(lIdx).Caption
                    sEBoardDocNo = sEBoardDocNo & "," & GetWebDocumentURL(CStr(.lblEBoardDocNo(lIdx).Caption)) 'Add by Weilun on 20201222 for ReqNo.BE#202000478
                End If
            Next
             sEBoardComment = ConvertCharforXML(.rtfEBoard2.Text)
        End With
        Unload ofrmTECN
        'Set ofrmTECN = Nothing '往後移, Mark by Weilun on 20210531 for M5 Server
        
        DoEvents '為了記憶體釋放的嘗試追加項, Add by Weilun on 20210531 for M5 Server 改善
        
        sAll_LotID = sAll_LotID & sCat & sLotID
        sAll_DocNo = sAll_DocNo & sCat & sDocNo
        sAll_TecnNO = sAll_TecnNO & sCat & sTecnNO
        sAll_PgId = sAll_PgId & sCat & sPgId
        sAll_PgName = sAll_PgName & sCat & sPgName
        sAll_Temp = sAll_Temp & sCat & sTemp
        sAll_ProcessTime = sAll_ProcessTime & sCat & sProcessTime
        sAll_ErunTicNO = sAll_ErunTicNO & sCat & sErunTicNO
        sAll_SapRwNo = sAll_SapRwNo & sCat & sSapRwNo
        sAll_Note = sAll_Note & sCat & sNote
        sAll_FutureAction = sAll_FutureAction & sCat & sFutureAction
        sAll_EBoardTECNNo = sAll_EBoardTECNNo & sCat & sEBoardTECNNo
        sAll_EBoardTECNComment = sAll_EBoardTECNComment & sCat & sEBoardTECNComment
        sAll_EBoardDocNo = sAll_EBoardDocNo & sCat & sEBoardDocNo
        sAll_EBoardComment = sAll_EBoardComment & sCat & sEBoardComment
    Next
    
    '拿掉前面
    If Left(sAll_LotID, 3) = sCat Then
        sAll_LotID = Mid(sAll_LotID, 4)
    End If
    
    If Left(sAll_DocNo, 3) = sCat Then
        sAll_DocNo = Mid(sAll_DocNo, 4)
    End If
    
    If Left(sAll_TecnNO, 3) = sCat Then
        sAll_TecnNO = Mid(sAll_TecnNO, 4)
    End If
    
    If Left(sAll_PgId, 3) = sCat Then
        sAll_PgId = Mid(sAll_PgId, 4)
    End If
    
    If Left(sAll_PgName, 3) = sCat Then
        sAll_PgName = Mid(sAll_PgName, 4)
    End If
    
    If Left(sAll_Temp, 3) = sCat Then
        sAll_Temp = Mid(sAll_Temp, 4)
    End If
    
    If Left(sAll_ProcessTime, 3) = sCat Then
        sAll_ProcessTime = Mid(sAll_ProcessTime, 4)
    End If
    
    If Left(sAll_ErunTicNO, 3) = sCat Then
        sAll_ErunTicNO = Mid(sAll_ErunTicNO, 4)
    End If
    
    If Left(sAll_SapRwNo, 3) = sCat Then
        sAll_SapRwNo = Mid(sAll_SapRwNo, 4)
    End If
    
    If Left(sAll_Note, 3) = sCat Then
        sAll_Note = Mid(sAll_Note, 4)
    End If
    
    If Left(sAll_FutureAction, 3) = sCat Then
        sAll_FutureAction = Mid(sAll_FutureAction, 4)
    End If
    
    If Left(sAll_EBoardTECNNo, 3) = sCat Then
        sAll_EBoardTECNNo = Mid(sAll_EBoardTECNNo, 4)
    End If
    
    If Left(sAll_EBoardTECNComment, 3) = sCat Then
        sAll_EBoardTECNComment = Mid(sAll_EBoardTECNComment, 4)
    End If
    
    If Left(sAll_EBoardDocNo, 3) = sCat Then
        sAll_EBoardDocNo = Mid(sAll_EBoardDocNo, 4)
    End If
    
    If Left(sAll_EBoardComment, 3) = sCat Then
        sAll_EBoardComment = Mid(sAll_EBoardComment, 4)
    End If
    
        
    GetTECNInfo = SetXMLTag("LOT_LIST", sAll_LotID) & _
                  SetXMLTag("DOCNO", sAll_DocNo) & SetXMLTag("TECN_NO", sAll_TecnNO) & _
                  SetXMLTag("PGID", sAll_PgId) & SetXMLTag("PGNAME", sAll_PgName) & _
                  SetXMLTag("TEMP", sAll_Temp) & SetXMLTag("PROCESSTIME", sAll_ProcessTime) & _
                  SetXMLTag("ERUNTICNO", sAll_ErunTicNO) & SetXMLTag("SAPRWNO", sAll_SapRwNo) & _
                  SetXMLTag("NOTE", sAll_Note) & SetXMLTag("FUTUREACTION", sAll_FutureAction) & _
                  SetXMLTag("EBOARDTECNNO", sAll_EBoardTECNNo) & SetXMLTag("EBOARDTECN", sAll_EBoardTECNComment) & _
                  SetXMLTag("EBOARDDOCNO", sAll_EBoardDocNo) & SetXMLTag("EBOARD", sAll_EBoardComment)
    
    GetTECNInfo = SetXMLTag("TECN_INFO", GetTECNInfo)
    
'----
' Done
'----

ExitHandler:
    Set ofrmTECN = Nothing 'Add by Weilun on 20210531 for M5 Server 改善

    ' NOTE 1:
    ' MUST CALL GetErrInfo() here first before another action
    Call GetErrInfo(msMODULE_ID, sProcID, typErrInfo, Erl)
    Call LogProcOut(msMODULE_ID, sProcID, typErrInfo, moAppLog)
    ' <Your cleaning up codes goes here...>
ErrorHandler:
    If typErrInfo.lErrNumber Then
        ' NOTE 2:
        ' If you have custom handling of some Errors, please
        ' UN-REMARED the following Select Case block!
        ' Also, modify if neccessarily!!!
        '---- Start of Select Case Block ----
        Select Case typErrInfo.lErrNumber
            Case glERR_INVALIDOBJECT
                ' Retry code goes here...
            Case Else
                typErrInfo.sUserText = "Fail to execute application, please call IT support!!" & vbCrLf & _
                                        "程式執行失敗, 請洽IT人員處理"
            End Select
        '---- Start of Select Case Block ----
        On Error GoTo ExitHandler:
        Call HandleError(False, typErrInfo, , moAppLog, True)
        Call RestartMain
    End If
End Function

'================================================================================
' Sub: GetEQUserInfo()
'--------------------------------------------------------------------------------
' Description:  <Type your Sub description here...>
'--------------------------------------------------------------------------------
' Author:       Sam, CIT 2020-05-11
'--------------------------------------------------------------------------------
' Parameters:
'................................................................................
' ARGUMENTS
'   oLogCtrl            (I) [Optional] Valid reference to a Object object
'   Argument2           (I) <Description goes here...>
'   Argument3           (O) <Description goes here...>
'
' NON-LOCAL ARGS
'   NonLoc1         (I) <Description goes here...>
'   NonLoc2         (I) <Description goes here...>
'
'--------------------------------------------------------------------------------
' Revision History:
'................................................................................
' [REV 01] <AuthorName>, <CompanyName> <YYYY/MM/DD>
' 1) <Description goes here...>
'    <Line 2...>
'
' [REV 02] <AuthorName>, <CompanyName> <YYYY/MM/DD>
' 1) <Description goes here...>
'    <Line 2...>
'
'================================================================================
Private Function GetEQUserInfo(ByVal sLotID As String, ByVal sEqID As String, _
                               ByRef sEQUserID As String, ByRef sEQUserPW As String) As String
On Error GoTo ExitHandler:
Dim sProcID As String
Dim typErrInfo As tErrInfo

Dim sSQL As String
Dim colRS As Collection

Dim oLot As FwLot
Dim oEqp As FwEquipment

Dim sEqType2 As String

Dim lIdx As Long

Dim sStepID As String
Dim sStage As String
Dim sPath As String
Dim sErunTicNO As String
Dim sFollowProd As String


'----
' Init
'----
    sProcID = "GetEQUserInfo"
    Call LogProcIn(msMODULE_ID, sProcID, moAppLog)

    Set oLot = FwuRetrieveLot(moFwWIP, sLotID, moAppLog)
    Set oEqp = FwuRetrieveEqp(moFwMDL, sEqID, moAppLog)
    If Not (oEqp Is Nothing) Then
        sEqType2 = oEqp.CustomAttributes(gsEQP_CUSTOMATTR_EQ_TYPE2)
    End If
    
    sEQUserID = ""
    sEQUserPW = ""
    
'----
' Condition Checking
'----
    ' <Put your condition checking codes here>...

'----
' Action
'----
    'msLotID->sLotID, Modify by Weilun on 20201222 for ReqNo. BE#202000478
    sSQL = "select a." & gsCAT_TLATT_STAGE & " , b." & gsCAT_TLI_ERUNTICNO & " " & _
           " ,a." & gsCAT_TLATT_ROUTE & " , a." & gsCAT_TLATT_STEPID & " " & _
           " from " & gsCAT_TBL_LOT_ATTRIBUTE & " a , " & gsCAT_TBL_LOT_INFO & " b " & _
           " where a." & gsCAT_TLATT_LOTID & " = b." & gsCAT_TLI_LOT_ID & " " & _
           " and a." & gsCAT_TLATT_LOTID & " = '" & sLotID & "' "
    Set colRS = moProRawSql.QueryDatabase(sSQL)
    If colRS.Count > 0 Then
        sStage = colRS.Item(1).Item(gsCAT_TLATT_STAGE)
        sErunTicNO = colRS.Item(1).Item(gsCAT_TLI_ERUNTICNO)
        sStepID = colRS.Item(1).Item(gsCAT_TLATT_STEPID)
        sPath = colRS.Item(1).Item(gsCAT_TLATT_ROUTE)
    End If

    sSQL = "select a." & gsCAT_TER_FOLLOW_PRODUCT & " " & _
           " from " & gsCAT_TBL_ERUN_REQ & " a " & _
           " where a." & gsCAT_TER_TICKET_NO & " = '" & sErunTicNO & "' " & _
           " and a." & gsCAT_TER_LOT_ID & " = '" & sLotID & "' " & _
           " and a." & gsCAT_TER_DELETE_FLAG & " = 'N' " & _
           " and a." & gsCAT_TER_STAGE & " = '" & sStage & "' "
    Set colRS = moProRawSql.QueryDatabase(sSQL)
    If colRS.Count > 0 Then
        sFollowProd = colRS.Item(1).Item(gsCAT_TER_FOLLOW_PRODUCT)
    End If

    If sFollowProd = "N" Then
        sSQL = "select a." & gsCAT_TERE_PGMACC & ",a." & gsCAT_TERE_PGMPWD & " " & _
               " from " & gsCAT_TBL_ERUN_RECIPE & " a " & _
               " where a." & gsCAT_TERE_DOCNO & " = '" & sErunTicNO & "' " & _
               " and a." & gsCAT_TERE_PATH & " = '" & sPath & "' " & _
               " and a." & gsCAT_TERE_STEPNO & " = '" & sStepID & "' " & _
               " and a." & gsCAT_TERE_EQTYPE2 & " = '" & sEqType2 & "' " & _
               " and a." & gsCAT_TERE_DELETE_FLAG & " = 'N' "
               
        Set colRS = moProRawSql.QueryDatabase(sSQL)
        If colRS.Count > 0 Then
            sEQUserID = colRS.Item(1).Item(gsCAT_TERE_PGMACC)
            sEQUserPW = colRS.Item(1).Item(gsCAT_TERE_PGMPWD)
        End If
    Else
        Select Case sEqType2
            Case "NEXTEST_M1", "NEXTEST_M5"
                sEQUserID = "nxt1"
                sEQUserPW = "nxt1"
'            Case "NEXTEST_M5"
'                sEQUserID = "nxt5"
'                sEQUserPW = "nxt5"
            Case "KALOS"
                sEQUserID = "kalos1"
                sEQUserPW = "kalos1"
            Case Else
                sEQUserID = ""
                sEQUserPW = ""
        End Select

    End If
    
'----
' Done
'----

ExitHandler:
    ' NOTE 1:
    ' MUST CALL GetErrInfo() here first before another action
    Call GetErrInfo(msMODULE_ID, sProcID, typErrInfo, Erl)
    Call LogProcOut(msMODULE_ID, sProcID, typErrInfo, moAppLog)
    ' <Your cleaning up codes goes here...>
ErrorHandler:
    If typErrInfo.lErrNumber Then
        ' NOTE 2:
        ' If you have custom handling of some Errors, please
        ' UN-REMARED the following Select Case block!
        ' Also, modify if neccessarily!!!
        '---- Start of Select Case Block ----
        Select Case typErrInfo.lErrNumber
            Case glERR_INVALIDOBJECT
                ' Retry code goes here...
            Case Else
                typErrInfo.sUserText = "Fail to execute application, please call IT support!!" & vbCrLf & _
                                        "程式執行失敗, 請洽IT人員處理"
            End Select
        '---- Start of Select Case Block ----
        On Error GoTo ExitHandler:
        Call HandleError(False, typErrInfo, , moAppLog, False)
        Call RestartMain
    End If
End Function
'================================================================================
' Sub: Process_LotStart()
'--------------------------------------------------------------------------------
' Description:  <Type your Sub description here...>
'--------------------------------------------------------------------------------
' Author:       Weilun, MXIC 2021-02-23
'--------------------------------------------------------------------------------
' Parameters:
'................................................................................
' ARGUMENTS
'   oLogCtrl            (I) [Optional] Valid reference to a Object object
'   Argument2           (I) <Description goes here...>
'   Argument3           (O) <Description goes here...>
'
' NON-LOCAL ARGS
'   NonLoc1         (I) <Description goes here...>
'   NonLoc2         (I) <Description goes here...>
'
'--------------------------------------------------------------------------------
' Revision History:
'................................................................................
' [REV 01] <AuthorName>, <CompanyName> <YYYY/MM/DD>
' 1) <Description goes here...>
'    <Line 2...>
'
' [REV 02] <AuthorName>, <CompanyName> <YYYY/MM/DD>
' 1) <Description goes here...>
'    <Line 2...>
'
'================================================================================
Private Function Process_LotStart(ByVal sLotID As String, ByVal sEqID As String, ByVal sWaferID As String) As String
On Error GoTo ExitHandler:
Dim sProcID As String
Dim typErrInfo As tErrInfo

Dim mfrmLoadProgram As frmLoadProgram
'Dim mfrmTECN        As frmTECN 'Mark by Weilun on 20210831 for Project.BE 工業 3.5 Phase 36 - CP AGV導入專案
Dim ofrm As Object

Dim sSQL As String
Dim colRaws As Collection
Dim colRS As Collection
Dim oEqp As FwEquipment
Dim oLot As FwLot

Dim sIPN As String
Dim sErunTicNO As String
Dim sFollowProd As String
Dim sStage As String
Dim sPath As String
Dim sSubSysID As String
Dim sTecnLotID As String
Dim sAssignProbecardType As String
Dim sAssignSubSystem As String

Dim sStepID As String
Dim sStepName As String
Dim sProdGroup As String

Dim sSpecifyEQ As String
Dim sSpecifyEqIds As String

Dim sCheckPGID As String
Dim sCheckPGName As String
Dim sCheckPgMode As String
Dim sCheckProbeCardType As String
Dim sCheckTemperature As String
Dim sCheckWsDeviceFile As String

Dim sSpecialLotID As String

Dim dProcTime As Double
Dim sProcUnit As String

Dim sTestWaferNO As String
Dim lTestWaferCount As Long
Dim sTestMode       As String
Dim sCheckSum       As String
Dim sPkgType        As String
Dim sSpeed          As String
Dim sCode           As String
Dim sSiteDie As String

Dim sAccNo As String
Dim sLotStatus As String
Dim sComments As String
Dim sEqType2 As String
Dim sStopTicNo As String

Dim sLocalIP As String
Dim sEqIP As String
Dim sPCIP As String

Dim sChangePGM As String
Dim sPgName As String

Dim sDeptNo As String

Dim sCheckResult            As String
Dim sAllLotFlag             As String 'LoadProgram 加傳之Item-1.
Dim sUntestedWaferId        As String 'LoadProgram 加傳之Item-2.
Dim sCpSamplingCount        As String 'CpSamplingCount設定筆數(判斷0或>1)
Dim sSixthDigitErrorMessage As String '6thDigitErrorMessage
Dim sWaitTestPCs            As String '待抽測片數
Dim sTestedWaferId          As String
Dim sSystemChecked          As String 'Add by Weilun on 20201216 for ReqNo.BE#202000478

Dim mfrmMain                As frmCpSampling
Dim colResult               As Collection
Dim sGroupHistory           As String
Dim sHoldComment_CH         As String
Dim sHoldComment_EN         As String
Dim sProbeVendor            As String
Dim sProbeType              As String
Dim sSubSys1                As String
Dim iResult                 As VbMsgBoxResult

Dim chkID                   As CheckBox
Dim sRuleStartTime          As String

Dim vUntestWQty As Variant
Dim iUnTestWQty As Integer

Dim sErrMsg As String
Dim sMsg  As String

Dim vWafer As Variant
Dim lIdx As Long

Dim sTimeStamp As String

Dim sEQUser As String
Dim sEQPasswd As String

Dim sRtnMsg As String

'Add by Weilun on 20210120 for Project.CP Merge Test <start>
Dim ofrmLotStart        As frmLotStartInfo
Dim bIsCPSmallLot       As Boolean
Dim bIsVirtualMerge     As Boolean
Dim sVirtualLotId       As String
Dim sSorterFlag         As String
Dim lIndex              As Long
Dim lRow                As Long

Dim sMainVirtualLotID   As String
Dim bProcessSingleLot   As Boolean
Dim bProcessVirSample   As Boolean

Dim sVirAllWaferID      As String
Dim sScanLotID          As String

'LoadProgram用
Dim sSampleLotID        As String
Dim sSampleStep         As String
Dim sSampleFollowProd   As String
Dim sSampleIPN          As String
Dim sSampleErunticno    As String
Dim sSamplePgMode       As String
Dim sSamplePgName       As String
Dim sSamplePgID         As String
Dim sSampleSite         As String
Dim sSampleTemp         As String
Dim sSampleWsDeviceFile As String
Dim sSampleSpecialLotID As String
'Sikuli用
Dim sSampleChangePGM    As String
Dim sSampleProbeVendor  As String
Dim sSampleAccNo        As String
'Recipe比較用
Dim sSampleSubSystem        As String
Dim sSampleProbecardType    As String

Dim sTrackInWaferID     As String
Dim iTrcakInCount       As Integer

Dim sEqpLotIDs          As String
Dim sEqpLotIPNs         As String

Dim colCurLotList       As Collection
Dim sErrInfo            As String

Dim vLotID              As Variant
Dim vIPN                As Variant
Dim vStep               As Variant
Dim vErunticno          As Variant
Dim vPgName             As Variant
Dim vProcTime           As Variant
Dim vProcTimeUnit       As Variant
Dim vTemp               As Variant
Dim vDocType            As Variant
Dim vProbecardType      As Variant
Dim vSubSystem          As Variant
Dim oComment            As FwComment

Dim colVirMap           As Collection
'Add by Weilun on 20210113 for Project.CP Merge Test <end>

'Add by Weilun on 20210707 for ReqNo.BE#202100174 <start>
Dim sActualEqpLotIDs    As String
Dim sActualEqpLotIPNs   As String
'Add by Weilun on 20210707 for ReqNo.BE#202100174 <end>

Dim colVirtualList      As Collection 'Add by Weilun on 20230425 for ReqNo.BE#202300074, BE#202300067
Dim sInputLotID         As String

Dim sTrackStep As String
Dim lErrLine   As Long
Dim sDiag      As String 'Add by Samson for fix Error 5 20261216

'-----
' Init
'----
    
    sProcID = "Process_LotStart"
    Call LogProcIn(msMODULE_ID, sProcID, moAppLog) '"Entering Function...", moapplog, glLOG_PROC, msMODULE_ID, sProcID)
    sProbeVendor = ""
                  
    'Add by Weilun on 20230425 for ReqNo.BE#202300074, BE#202300067 <Start>
    
'Add by Samson for fix error 5 LogTrace Line 100-230 20261216
100 sTrackStep = "01_CheckMergeType_Input"
    sInputLotID = sLotID 'Java端會有的問題是, 處理上會以sLotId, 但是他們可能是用VLot掃進來的, 會出問題, 除非最後用VLot再丟回去
    Call CheckMergeType(moProRawSql, _
                        moAppLog, _
                        sLotID, _
                        bIsVirtualMerge, _
                        bIsCPSmallLot, _
                        sVirtualLotId)
    If bIsVirtualMerge = True And sVirtualLotId <> "" And sVirtualLotId = sLotID Then
        sVirtualLotId = sVirtualLotId
        
        Set colVirtualList = modCPMerge.CPScanLotID(moProRawSql, moAppLog, sVirtualLotId)
        sLotID = CStr(colVirtualList.Item(1).Item(gsCAT_TLI_LOT_ID)) '取得代表批(後續會再取得更詳細資料)
    Else
        sLotID = sLotID '輸入虛擬併批子批或一般批
    End If
    'Add by Weilun on 20230425 for ReqNo.BE#202300074, BE#202300067 <end>
110 sTrackStep = "02_RetrieveLotEqp"
    Set oLot = FwuRetrieveLot(moFwWIP, sLotID, moAppLog)
                                    
'''    sTimeStamp = oLot.TimeStamp
    
    Set oEqp = FwuRetrieveEqp(moFwMDL, sEqID)

120 sTrackStep = "03_QueryEqIP"
    sSQL = "select a." & gsCAT_TEIP_EQIP & ",a." & gsCAT_TEIP_PCIP & " from " & gsCAT_TBL_EQ_IP & " a where a." & gsCAT_TEIP_EQID & " = '" & sEqID & "' "
    Set colRS = moProRawSql.QueryDatabase(sSQL)
    If colRS.Count > 0 Then
        sEqIP = colRS.Item(1).Item(gsCAT_TEIP_EQIP)
        sPCIP = colRS.Item(1).Item(gsCAT_TEIP_PCIP)
    End If

130 sTrackStep = "04_GetEQUserInfo"
    Call GetEQUserInfo(sLotID, sEqID, sEQUser, sEQPasswd)
    
140 sTrackStep = "05_LoadFrmLotStartInfo"
    '準備AssignWaferID相關資料
    Set ofrmLotStart = New frmLotStartInfo
    Load ofrmLotStart
    With ofrmLotStart
        Set .MainTraceLog = moAppLog
        Set .ProRawSqlControl = moProRawSql
            
        .Init
    End With
'----
' Condition Checking
'----

150 sTrackStep = "06_FormatSortWaferID"
    If sWaferID = "" Then
        sErrMsg = "請勾選Assigned Wafer Id."
        GoTo ExitHandler
    End If
    
    sWaferID = Replace(sWaferID, ";", ",")
    vWafer = Split(sWaferID, ",")
    sWaferID = ""
    For lIdx = LBound(vWafer) To UBound(vWafer)
        sWaferID = sWaferID & "," & Format(vWafer(lIdx), "00")
    Next
    If Left(sWaferID, 1) = "," Then sWaferID = Mid(sWaferID, 2)
    sWaferID = SortWaferID(sWaferID, ",")
    
'----
' Action
'----
160 sTrackStep = "07_CheckMergeAndVirtual"
    sEqType2 = oEqp.CustomAttributes(gsEQP_CUSTOMATTR_EQ_TYPE2)

    Call CheckMergeType(moProRawSql, _
                        moAppLog, _
                        sLotID, _
                        bIsVirtualMerge, _
                        bIsCPSmallLot, _
                        sVirtualLotId)
                        
    '測後併批檢查
    If bIsCPSmallLot = True Then
        '派工/Dispatch改LotStart, Modify by Weilun on 20210316 for Project.CP Merge Test
        sErrMsg = "此為測後併批Lot，不允許LotStart，若要LotStart請先併批還原" & vbNewLine & _
                  "This lot is actual merge lot and can't be lotstart in this rule. Please call leader check."
        GoTo ExitHandler
    End If

    '虛擬併批作業
    If bIsVirtualMerge = True And sVirtualLotId <> "" Then
    
        '一樣拿到colCurLotList
        If modCPMerge.CheckVirtualLotAfterStepRule(moProRawSql, _
                                                   moAppLog, _
                                                   moFwWIP, _
                                                   oLot.CurrentStep.Steps.Item(1).Id, _
                                                   oLot.CurrentStep.Steps.Item(1).CurrentRuleIndex, _
                                                   sVirtualLotId, _
                                                   colCurLotList, _
                                                   sErrInfo) = False Then
            sErrMsg = "此為虛擬併批，Lot: " & sErrInfo & "尚未到站" & vbNewLine & _
                      "This lot is virtual merge lot and " & sErrInfo & " is not in this step."
            GoTo ExitHandler
        End If
        
        'Add by Weilun on 20210401 for Project.CP Merge Test <start>
        '針對Hold進行提示
        For lIndex = 1 To colCurLotList.Count
            sScanLotID = colCurLotList(lIndex)
            
            sLotStatus = ""
            sErrInfo = ""
            sSQL = "select " & gsCAT_TLATT_LOTSTATUS1 & " " & _
                    " from " & gsCAT_TBL_LOT_ATTRIBUTE & " a " & _
                   " where " & gsCAT_TLATT_LOTID & " = '" & sScanLotID & "' "
        
            Set colRS = moProRawSql.QueryDatabase(sSQL)
            If colRS.Count = 1 Then
                sLotStatus = colRS.Item(1).Item(gsCAT_TLATT_LOTSTATUS1)
            End If
            
            If sLotStatus = gsLOTSTATUS_HOLD Then
                sErrInfo = "Lot: " & sScanLotID & "被Hold住"
            End If
            
            If sErrInfo <> "" Then
                sErrMsg = "此為虛擬併批Lot，已不符合虛擬併批測試條件，請先確認虛擬併批測試條件。" & vbNewLine & _
                          "Please confirm the testing conditions of this Virtual Merge lot." & vbNewLine & _
                          "虛擬併批檢核: " & sErrInfo
                GoTo ExitHandler
            End If

        Next
        sLotStatus = "" '由於TrackIn會回傳, 因此先清空
        'Add by Weilun on 20210401 for Project.CP Merge Test <end>
        
        '準備AssignWaferID相關資料(M5 Server在這裡要重新準備)
        If ofrmLotStart.PrepareVirtualMapping(sVirtualLotId, colCurLotList, sVirAllWaferID) = False Then
            sErrMsg = "虛擬併批取得SlotNo異常, 請檢查Virtual Merge的資料是否完整." & vbNewLine & _
                      "Please check the SlotNo info. of Virtual Merge data."
            GoTo ExitHandler
        End If

        sMainVirtualLotID = sVirtualLotId
    
    Else
        Set colCurLotList = New Collection 'Add by Weilun on 20210319 for Project.CP Merge Test
        colCurLotList.Add oLot.Id '一般Lot
    End If

    'Lot檢查
    If Not colCurLotList Is Nothing Then
        For lIndex = 1 To colCurLotList.Count
            If sLotID = colCurLotList.Item(lIndex) Then '有找到並設定Lot資訊
                sSampleLotID = sLotID
            End If
        Next
    End If
    
    If Trim(sSampleLotID) = "" Then
        sErrMsg = "輸入的LotID與實際要執行的Lot不匹配, 請重新執行或通知IT人員檢查."
        GoTo ExitHandler
    End If
    
    'Add by Weilun on 20210406 for Project.CP Merge Test <start>
170 sTrackStep = "08_VirRecipeExtraCheck"
    If sMainVirtualLotID <> "" Then
        'Recipe額外檢查, 由於與TrackIn的Spread共用, 記得清空
        ofrmLotStart.spdTrackInInfo.MaxRows = 0
        If VirRecipeExtraCheck(colCurLotList, sSampleLotID, sEqType2, ofrmLotStart, sErrMsg) = False Then '錯誤訊息在裡面
            GoTo ExitHandler
        End If
        ofrmLotStart.spdTrackInInfo.MaxRows = 0
    End If
    'Add by Weilun on 20210406 for Project.CP Merge Test <end>

    '開始取得Lot資料
    For lIndex = 1 To colCurLotList.Count
180     sTrackStep = "09_Loop_QueryLotAttr(" & lIndex & ")"
        sLotID = colCurLotList.Item(lIndex)
        Set oLot = FwuRetrieveLot(moFwWIP, sLotID, moAppLog)
        If oLot Is Nothing Then
            sErrMsg = "Lot:" & sLotID & " is not Exists!"
            GoTo ExitHandler
        End If
        sIPN = oLot.CustomAttributes(gsLOT_CUSTOMATTR_IPN)
        
        
        sSQL = "select a." & gsCAT_TLATT_STAGE & " , a." & gsCAT_TLATT_ROUTE & " ,b." & gsCAT_TLI_ERUNTICNO & " " & _
               " ,a." & gsCAT_TLATT_PRODGROUP & " , a." & gsCAT_TLATT_STEPID & " " & _
               " ,a." & gsCAT_TLATT_STEPNAME & " , a." & gsCAT_TLATT_ROUTE & " " & _
               " ,b." & gsCAT_TLI_ASSIGNPROBECARD & " , b." & gsCAT_TLI_ASSIGNSUBSYSTEM & " " & _
               " , b." & gsCAT_TLI_TECN_LOT_ID & " " & _
               " from " & gsCAT_TBL_LOT_ATTRIBUTE & " a , " & gsCAT_TBL_LOT_INFO & " b " & _
               " where a." & gsCAT_TLATT_LOTID & " = b." & gsCAT_TLI_LOT_ID & " " & _
               " and a." & gsCAT_TLATT_LOTID & " = '" & sLotID & "' "
        Set colRS = moProRawSql.QueryDatabase(sSQL)
        If colRS.Count > 0 Then
            sPath = colRS.Item(1).Item(gsCAT_TLATT_ROUTE)
            sStage = colRS.Item(1).Item(gsCAT_TLATT_STAGE)
            sProdGroup = colRS.Item(1).Item(gsCAT_TLATT_PRODGROUP)
            sStepID = colRS.Item(1).Item(gsCAT_TLATT_STEPID)
            sStepName = colRS.Item(1).Item(gsCAT_TLATT_STEPNAME)
            sErunTicNO = colRS.Item(1).Item(gsCAT_TLI_ERUNTICNO)
            sAssignProbecardType = colRS.Item(1).Item(gsCAT_TLI_ASSIGNPROBECARD)
            sAssignSubSystem = colRS.Item(1).Item(gsCAT_TLI_ASSIGNSUBSYSTEM)
            sTecnLotID = colRS.Item(1).Item(gsCAT_TLI_TECN_LOT_ID)
        End If
        
        sSQL = "select a." & gsCAT_TER_FOLLOW_PRODUCT & " " & _
               " from " & gsCAT_TBL_ERUN_REQ & " a " & _
               " where a." & gsCAT_TER_TICKET_NO & " = '" & sErunTicNO & "' " & _
               " and a." & gsCAT_TER_LOT_ID & " = '" & sLotID & "' " & _
               " and a." & gsCAT_TER_DELETE_FLAG & " = 'N' " & _
               " and a." & gsCAT_TER_STAGE & " = '" & sStage & "' "
        Set colRS = moProRawSql.QueryDatabase(sSQL)
        If colRS.Count > 0 Then
            sFollowProd = colRS.Item(1).Item(gsCAT_TER_FOLLOW_PRODUCT)
        End If
        
190     sTrackStep = "10_Loop_GetRecipe(" & sLotID & ")"
        If sFollowProd = "N" Then
            Call GetErunRecipe(sErunTicNO, sStepID, sEqType2 _
                               , sCheckPGName, sCheckPGID, sCheckPgMode, sCheckTemperature _
                               , sCheckProbeCardType, sCheckWsDeviceFile, dProcTime, sProcUnit, sSpecialLotID, sAssignSubSystem)
            
        ElseIf sTecnLotID <> "" Then
            Call GetLotRecipe(sLotID, sIPN, sStage, sPath, sTecnLotID, sStepID, sEqType2, sAssignSubSystem _
                               , sCheckPGName, sCheckPGID, sCheckPgMode _
                               , sCheckTemperature, sCheckProbeCardType, sCheckWsDeviceFile _
                               , sSpecifyEQ, sSpecifyEqIds, dProcTime, sProcUnit, sSiteDie)
        
        Else
            Call GetProdSpecRecipe(sLotID, sIPN, sStage, sPath, sProdGroup, sStepID, sEqType2, sAssignSubSystem _
                               , sCheckPGName, sCheckPGID, sCheckPgMode _
                               , sCheckTemperature, sCheckProbeCardType, sCheckWsDeviceFile _
                               , sSpecifyEQ, sSpecifyEqIds, sStopTicNo, dProcTime, sProcUnit, sSiteDie)
        End If
        
200     sTrackStep = "11_Loop_CheckLotRules(" & sLotID & ")"
        If sMainVirtualLotID <> "" Then
            sSorterFlag = ""
            sSQL = " Select A." & gsCAT_TLI_SORTER_FLAG & " from " & gsCAT_TBL_LOT_INFO & " A " & _
                   " where A." & gsCAT_TLI_LOT_ID & "='" & sLotID & "' "
            Set colRS = moProRawSql.QueryDatabase(sSQL)
            If colRS.Count > 0 Then
                sSorterFlag = colRS.Item(1).Item(gsCAT_TLI_SORTER_FLAG)
                If Not (sSorterFlag = "P" Or _
                        sSorterFlag = "M") Then
                    sErrMsg = "虛擬併批中有批號的SorterFlag不為P或M." & vbNewLine & _
                              "The SorterFlag is not P or M in one of this virtual merge lot."
                    GoTo ExitHandler
                End If
            End If
        End If
        
        If Not (oLot.CustomAttributes(gsLOT_CUSTOMATTR_STATUS) = gsLOTSTATUS_WAITR Or _
            oLot.CustomAttributes(gsLOT_CUSTOMATTR_STATUS) = gsLOTSTATUS_BREAK) Then
            
            sErrMsg = "Lot status must be WAITR/BREAK !"
            GoTo ExitHandler
        End If
        
        If sFollowProd <> "N" Then
            If CheckIPNRelease(sIPN, moFwWIP, moAppLog, moProRawSql) = False Then
                sErrMsg = "IPN尚未Release，請通知PE處理!!" & vbNewLine & _
                          "(需求單號:JC201400015)"
                GoTo ExitHandler
            End If
        End If
        
        '*****
        '* Check the Lot is identified or not
        '*****
        If Not oLot.UnitTrace Then
            sErrMsg = "Wafer has not identified!"
            GoTo ExitHandler
        End If
        '*****
        
        '*****
        '* Check Loc Id is null or not
        '*****
        If Len(Trim(oLot.CustomAttributes(modConstFwAttr.gsLOT_CUSTOMATTR_LOC_ID).Value)) <> 0 Then
            sErrMsg = "此Lot在儲位內,請先執行下架作業."
            GoTo ExitHandler
        End If
        '*****
        
        'Add by Weilun on 20210721 for Project.BE MES Phase 62 RDL outsourcing <start>
        '*****
        '* Check Lotinfo SD_PONO or SD_POITEM(都沒有才True)
        '*****
        If CheckLotInfoSD(oLot.Id) = False Then
            sErrMsg = "RDL process done, cannot run."
            GoTo ExitHandler
        End If
        'Add by Weilun on 20210721 for Project.BE MES Phase 62 RDL outsourcing <end>
        
        sMsg = ""
        sMsg = CheckStopTest(oLot.Id, oEqp.Id)
        If sMsg <> "" Then
            sErrMsg = sMsg
            GoTo ExitHandler
        End If
        
        sMsg = ""
        sMsg = CheckLotRecipe(sEqID, sCheckProbeCardType, sCheckWsDeviceFile, sCheckTemperature)
        If sMsg <> "" Then
            sErrMsg = sMsg
            GoTo ExitHandler
        End If
210     sTrackStep = "12_Loop_FrmCpSampling(" & sLotID & ")"
        Set mfrmMain = New frmCpSampling
        Load mfrmMain
        With mfrmMain
           Set .CwMbxControl = moCwMbx
           Set .FwMDLControl = moFwMDL
           Set .FwWIPControl = moFwWIP
           Set .FwOPRControl = moFwOPR
           Set .FwPRPControl = moFwPRP
           Set .FwWFControl = moFwWF
           Set .FwCATControl = moFwCAT
           Set .MainTraceLog = moAppLog
           Set .ProRawSqlControl = moProRawSql
               .RuleName = msRuleName
               .LotID = sLotID
               '.EqpId = msEqpId
               .Init
               sCpSamplingCount = .CpSamplingCount 'CpSamplingCount設定筆數(判斷0或>1)
               sSixthDigitErrorMessage = .SixthDigitErrorMessage '6thDigitErrorMessage
               sWaitTestPCs = .WaitTestPCs '待抽測片數
               sTestedWaferId = .TestedWaferId
               sUntestedWaferId = .UntestedWaferId 'Add by Weilun on 20201216 for ReqNo.BE#202000478
            
        End With
        Unload mfrmMain
        Set mfrmMain = Nothing
        
        DoEvents '為了記憶體釋放的嘗試追加項, Add by Weilun on 20210531 for M5 Server 改善
        
        If sMainVirtualLotID <> "" Then '重新部署一次
            Call ofrmLotStart.SetVirtualMappingCheck(ofrmLotStart.MAPPING_SYSTEM_COL, sUntestedWaferId, sLotID)
        End If
        
        sAllLotFlag = "N" 'LoadProgram 加傳之Item-1.固定N
'        sUntestedWaferId = sWaferID 'LoadProgram 加傳之Item-2.

220     sTrackStep = "13_Loop_CheckUsagePMAndSampling(" & sLotID & ")"
        If sErunTicNO = "" Then '工程品含FollowProd皆不執行
            If sUntestedWaferId <> "" Then
                vUntestWQty = Split(sUntestedWaferId, ",")
                iUnTestWQty = UBound(vUntestWQty) + 1
            Else
                iUnTestWQty = 0
            End If
            sRtnMsg = "Y"
            If CheckEqAccUsage(moProRawSql, moAppLog, oEqp, oLot, CStr(iUnTestWQty), sRtnMsg) = False Then
                sErrMsg = sRtnMsg
                GoTo ExitHandler
            End If
            sRtnMsg = "Y"
            If CheckPMDate(moProRawSql, moAppLog, oLot, oEqp, sCheckPGID, sCheckPGName, sAssignSubSystem, CStr(iUnTestWQty), sRtnMsg) = False Then
                sErrMsg = sRtnMsg
                GoTo ExitHandler
            End If
        End If
            
        If sStepName Like "SORT*" And Mid(sStepID, 3, 1) <> "2" Then
            sHoldComment_CH = ""
            sHoldComment_EN = ""
            If Val(sCpSamplingCount) = 0 Then
                sHoldComment_CH = "Tbl_Cp_Sampling_Rule未串到任一筆設定，Hold PE處置。"
                sHoldComment_EN = "Hold PE check because no sampling test rule was found for this lot."
            ElseIf Val(sCpSamplingCount) > 1 Then
                sHoldComment_CH = "Tbl_Cp_Sampling_Rule同一Priority串到多筆設定，請洽PE人員。"
                sHoldComment_EN = "Hold PE check because multi-sampling test rule was found for this lot."
            ElseIf Trim(sSixthDigitErrorMessage) <> "" Then
                sHoldComment_CH = "此Lot 6th-digit 不符合抽測條件, 請PE確認抽測 rule。"
                sHoldComment_EN = "Hold PE check because 6th-digit sampling test rule was not matched for this lot."
            ElseIf Val(sWaitTestPCs) <= 0 Then '已滿足抽測片數，不允許執行Lot start
                sHoldComment_CH = "Lot 已滿足抽測片數規則，Hold PE處置。"
                sHoldComment_EN = "Hold PE check because tested wafer has matched the criteria of sampling test rule."
            End If
            
            '上述四種case皆Hold MK330，HoldReason=HOLD PEIS，HoldComment寫入錯誤訊息內容。
            If sHoldComment_CH <> "" Then
                sSQL = "SELECT REASONCODE FROM TBL_REASONCODE WHERE GROUP1='PE' and CATEGORY='Department'"
                Set colResult = moProRawSql.QueryDatabase(sSQL)
                If colResult.Count > 0 Then
                    sDeptNo = colResult.Item(1).Item(1)
                Else
                    sDeptNo = "MK330"
                End If
                
                sGroupHistory = msRuleName & "-" & GetTxnSeq(moProRawSql, moAppLog)
                
                Call modCustom.HoldLot(moAppLog, moFwWIP, moFwWF, moCwMbx, oLot, _
                                      sDeptNo, "HOLD PEIS", _
                                      gsHOLD_TYPE_SYS_HOLD, moFwOPR.ActiveUser.UserName, sGroupHistory, _
                                      sHoldComment_CH & " " & sHoldComment_EN)
                
                sErrMsg = sHoldComment_CH & vbNewLine & _
                          sHoldComment_EN & vbNewLine & _
                          "[Y2017-BE 工業 3.5 Phase 12 - CP 抽測、重工、續測自動化]"
                                      
                GoTo ExitHandler
            End If
        End If
        
        '儲存TrackIn會用到的資料
230     sTrackStep = "14_Loop_WriteSpdTrackInInfo(" & sLotID & ")"
        With ofrmLotStart.spdTrackInInfo
            .MaxRows = .MaxRows + 1
            Call .SetText(miSPDTRACKININFO_LOT_ID, .MaxRows, sLotID)
            Call .SetText(miSPDTRACKININFO_IPN, .MaxRows, sIPN)
            Call .SetText(miSPDTRACKININFO_STEP, .MaxRows, sStepName)
            Call .SetText(miSPDTRACKININFO_ERUN_TIC_NO, .MaxRows, sErunTicNO)
            Call .SetText(miSPDTRACKININFO_PGNAME, .MaxRows, sCheckPGName)
            Call .SetText(miSPDTRACKININFO_PROC_TIME, .MaxRows, CStr(dProcTime))
            Call .SetText(miSPDTRACKININFO_PROC_TIME_UNIT, .MaxRows, sProcUnit)
            Call .SetText(miSPDTRACKININFO_TEMP, .MaxRows, sCheckTemperature)
            Call .SetText(miSPDTRACKININFO_DOCTYPE, .MaxRows, sCheckPgMode)
            Call .SetText(miSPDTRACKININFO_ASSIGNPROBECARD, .MaxRows, sAssignProbecardType)
            Call .SetText(miSPDTRACKININFO_ASSIGNSUBSYSTEM, .MaxRows, sAssignSubSystem)
            
            '指定規格, Modify by Weilun on 202220314 for Req.為AutoCPLotServer設計資料存取物件, 以取代使用Spread造成的異常
'            Call .SetText(.MaxCols, .MaxRows, oLot.TimeStamp)
            Call .SetText(miSPDTRACKININFO_TIMESTAMP, .MaxRows, oLot.TimeStamp)
            
            
        End With
        
        If sLotID = sSampleLotID Then
            '單一批號或虛擬併批輸入批的用於跑LoadProgram
            '但是不用於TrackIn(要全部), 請注意
        
            'sSampleLotID已取
            sSampleStep = sStepName
            sSampleFollowProd = sFollowProd
            sSampleIPN = sIPN
            sSampleErunticno = sErunTicNO
            sSamplePgMode = sCheckPgMode
            sSamplePgName = sCheckPGName
            sSamplePgID = sCheckPGID
            sSampleSite = sSiteDie
            sSampleTemp = sCheckTemperature
            sSampleWsDeviceFile = sCheckWsDeviceFile
            sSampleSpecialLotID = sSpecialLotID
            
            sSampleProbecardType = sAssignProbecardType 'Recipe比較用
            sSampleSubSystem = sAssignSubSystem         'Recipe比較用
                    
        End If
    Next
    
    '整理一下TrackIn專用
    'Mark by Weilun on 20220314 for Req.為AutoCPLotServer設計資料存取物件, 以取代使用Spread造成的異常
'    Call ofrmLotStart.spdTrackInInfo.SetCellBorder(0, 0, ofrmLotStart.spdTrackInInfo.MaxCols, ofrmLotStart.spdTrackInInfo.MaxRows, 15, -1, CellBorderStyleSolid)
'    Call ResizeSpdColumn(ofrmLotStart.spdTrackInInfo, moAppLog)
    
    'Add by Weilun on 20210503 for Project.CP Merge Test fix
    '由於CP Merge Test而將Lot和EQ分開TrcakIn, 但是報表需要兩邊GroupHistory一致, 所以改在開始執行前先取得(前面Hold用的GroupHistory部份不干涉)
240 sTrackStep = "15_GetTxnSeqAndWaferSort"
    sGroupHistory = msRuleName & "-" & GetTxnSeq(moProRawSql, moAppLog)
    
    'Mark by Weilun on 20210326 for Project.CP Merge Test <start>
'    'Recipe比較
'    With ofrmLotStart.spdTrackInInfo
'        For lRow = 1 To .MaxRows
'            Call .GetText(miSPDTRACKININFO_ASSIGNPROBECARD, lRow, vProbecardType)
'            Call .GetText(miSPDTRACKININFO_ASSIGNSUBSYSTEM, lRow, vSubSystem)
'            Call .GetText(miSPDTRACKININFO_PGNAME, lRow, vPgName)
'            Call .GetText(miSPDTRACKININFO_TEMP, lRow, vTemp)
'
'            If vPgName <> sSamplePgName Or _
'               vTemp <> sSampleTemp Or _
'               vSubSystem <> sSampleSubSystem Or _
'               vProbecardType <> sSampleProbecardType Then
'
'                sErrInfo = "Recipe異常導致Lot無法勾選或列出"
'                sErrMsg = "此為虛擬併批Lot，已不符合虛擬併批測試條件，請先執行(虛擬併批)完整還原。" & vbNewLine & _
'                          "This Prod / ProdLevel / PGM is not allowed to merge test, please split to original lot." & vbNewLine & _
'                          "虛擬併批檢核: " & sErrInfo
'            End If
'        Next
'    End With
    'Mark by Weilun on 20210326 for Project.CP Merge Test <end>

    'Add by Weilun on 20180201 for ReqNo.BE#201800049_MES 更新 for 自動設定抽測刻號 <start>
    If sMainVirtualLotID <> "" Then
        sSystemChecked = ofrmLotStart.GetVirtualMappingCheck(ofrmLotStart.MAPPING_SYSTEM_COL)
    Else '原本的
        sSystemChecked = sUntestedWaferId '系統選擇的先存起來
    End If
    
    '取得使用者勾選的WaferID
    
    If sWaferID = "" Then
        sErrMsg = "請勾選Assigned Wafer Id."
        GoTo ExitHandler
    End If
    
    If Left(sWaferID, 1) = "," Then
        sWaferID = Mid(sWaferID, 2)
    End If
    
    sWaferID = SortWaferID(sWaferID, ",")
    
    sUntestedWaferId = sWaferID '在此之前的是By each Lot, 這之後就是User選擇的
    'Add by Weilun on 20180201 for ReqNo.BE#201800049_MES 更新 for 自動設定抽測刻號 <end>
    
    If sMainVirtualLotID <> "" Then 'Add by Weilun on 20210127 for Project.CP Merge Test
        Call ofrmLotStart.SetVirtualMappingCheck(ofrmLotStart.MAPPING_USER_COL, sWaferID)
    End If

    '===========================
    '開始執行
    '===========================
 
    sTestMode = Replace(UCase(sSampleStep), "ORT", "")
    
250 sTrackStep = "16_GetRecipeOrIPNInfo"
    If sSampleFollowProd = "N" Then
        Call GetRecipeInfo(sSampleLotID, sSampleErunticno, sSampleIPN, sCheckSum, sPkgType, sSpeed, sCode, sProdGroup)
    Else
        Call GetIPNInfo(sSampleIPN, sCheckSum, sPkgType, sSpeed, sCode, sProdGroup)
    End If
    
    If Not GetEqInfoForLoabProgram(sEqID, sSubSysID, sAccNo) Then
        sErrMsg = "Call GetEqInfoForLoabProgram Fail!" '避免控訊息導致Sikuli無法運作, Add by Weilun on 20211221 for Project.BE 工業 3.5 Phase 39 - CP AGV導入專案 - 建立 AGV 派工 & Status 監控系統
        GoTo ExitHandler
    End If
                            
260 sTrackStep = "17_QueryPgmList"
    sSQL = "Select * from (" & _
           "  Select a." & gsCAT_TPL_PG_NAME & " ,a." & gsCAT_TPL_SOURCE & _
           "  from " & gsCAT_TBL_PGM_LIST & " a " & _
           "  where a." & gsCAT_TPL_CURRENT_TESTER_ID & " = '" & sEqID & "' " & _
           "  order by a." & gsCAT_TPL_CREATE_TIME & " desc " & _
           ") where rownum = 1"
    Set colRS = moProRawSql.QueryDatabase(sSQL)
    If colRS.Count > 0 Then
        Call modLogCtrl.LogTrace("New PGM = " & sCheckPGName & ", Old Pgm in TBL_PGM_LIST, PGMName = " & colRS.Item(1).Item(gsCAT_TPL_PG_NAME) & ".", moAppLog) '20170929 log for tracking
        If colRS.Item(1).Item(gsCAT_TPL_SOURCE) = "Setup" Then
            sChangePGM = "Y"
        Else
            If sCheckPGName = colRS.Item(1).Item(gsCAT_TPL_PG_NAME) Then
                sChangePGM = "N"
            Else
                sChangePGM = "Y"
            End If
        End If
    Else
        sChangePGM = "Y"
        Call modLogCtrl.LogTrace("No Record found in TBL_PGM_NAME, EqID = " & sEqID & ".", moAppLog) '20170929 log for tracking
    End If
    
    Call modLogCtrl.LogTrace("Change PGM = " & sChangePGM & ".", moAppLog)
                
    'Add by Weilun on 20210318 for Project.CP Merge Test <start>
    If sMainVirtualLotID <> "" Then
        Call modLogCtrl.LogTrace("MainVirtualLotID = " & sMainVirtualLotID, moAppLog) 'Add by Samson AutoCPLotStart 新增Log -改善無預警Hang 住 on 20260929
        Set colVirMap = ofrmLotStart.GetVirtualMappingCollecion(colCurLotList)
    End If
    'Add by Weilun on 20210318 for Project.CP Merge Test <end>
            
    '===========
    'LOADPROGRAM
    Call modLogCtrl.LogTrace("[Process_LotStart] Before frmLoadProgram.cmdOk_Click: Lot=" & sSampleLotID & ", Eq=" & sEqID & ", PGM=" & sSamplePgName, moAppLog)
    Set mfrmLoadProgram = New frmLoadProgram
    Load mfrmLoadProgram
    With mfrmLoadProgram
        Set .FwOPRControl = moFwOPR
        Set .FwMDLControl = moFwMDL
        Set .FwCATControl = moFwCAT
        Set .FwWFControl = moFwWF
        Set .FwWIPControl = moFwWIP
        Set .FwPRPControl = moFwPRP
        Set .CwMbxControl = moCwMbx
        Set .MainTraceLog = moAppLog
        Set .ProRawSqlControl = moProRawSql
        '.RuleName = msRuleName
    
        .ProdCode = Left(sProdGroup, 5)
        .PgMode = sSamplePgMode
        .PgId = sSamplePgID
        .Site = sSampleSite
        .SubSystem = sSubSysID
        .AccessoryNo = sAccNo
        .Source = "WsSikuliLotStart"
        .LotID = sSampleLotID
        'Show Load Program info on form "frmLoadProgram"
        .lblOperatorID.Caption = moFwOPR.ActiveUser.UserName
        .lblLotId.Caption = sSampleLotID
        .lblTesterID.Caption = sEqID
        .lblIPN.Caption = sSampleIPN
        .lblTestMode.Caption = sTestMode
        .lblCheckSum.Caption = sCheckSum
        .lblPkgType.Caption = sPkgType
        .lblSpeed.Caption = sSpeed
        .lblProgramName.Caption = sSamplePgName
        .lblCodeNumber.Caption = sCode
        .lblTemperature.Caption = sSampleTemp
        .lblWSDeviceFile.Caption = sSampleWsDeviceFile
    
        .lblSpecialLotID.Caption = sSampleSpecialLotID
    
        .AllLotFlag = sAllLotFlag 'LoadProgram 加傳之Item-1.
        .UntestedWaferId = sUntestedWaferId 'LoadProgram 加傳之Item-2.
        
        '用於寫入tbl_pgm_list
'        .SystemChecked = sWaferID
        .SystemChecked = sSystemChecked 'Add by Weilun on 20201216 for ReqNo.BE#202000478
        .UserChecked = sWaferID
    
        Set .colVirMap = colVirMap 'Add by Weilun on 20210326 for Project.CP Merge Test
        'Modified by Samson 20261214 for LogTrace
        .Init
        Call .cmdOk_Click
        sProbeVendor = .ProbeVendor
    End With
    Unload mfrmLoadProgram
    Set mfrmLoadProgram = Nothing
    Call modLogCtrl.LogTrace("[Process_LotStart] After frmLoadProgram.cmdOk_Click: ProbeVendor=" & sProbeVendor, moAppLog)
    '===========
    
    oEqp.Refresh
    If oEqp.State = gsEQPSTATUS_ERUN Or oEqp.State = gsEQPSTATUS_RUN Then
        sEqpLotIDs = oEqp.CustomAttributes(gsEQP_CUSTOMATTR_CUR_LOT_ID)
        sEqpLotIPNs = oEqp.CustomAttributes(gsEQP_CUSTOMATTR_CUR_IPN)
        
        'Add by Weilun on 20210707 for ReqNo.BE#202100174 <start>
        sActualEqpLotIDs = sEqpLotIDs
        sActualEqpLotIPNs = sEqpLotIPNs
        'Add by Weilun on 20210707 for ReqNo.BE#202100174 <end>
    End If
    
    'Add by Weilun on 20211006 for Project.BE 工業 3.5 Phase 36 - CP AGV導入專案 <start>
    'TimeStamp拉出來先檢查 (尤其是虛擬併批)
    With ofrmLotStart.spdTrackInInfo
        For lRow = 1 To .MaxRows
            Call .GetText(miSPDTRACKININFO_LOT_ID, lRow, vLotID) 'Get Lot Id

            Set oLot = moFwWIP.LotById(vLotID)
            If oLot Is Nothing Then
                Call RaiseError(glERR_INVALIDOBJECT, _
                                FormatErrorText(gsETX_INVALIDOBJECT, "FwLot"))
            End If
            
            '如果返回空值表示這片的WaferID沒勾選到
            If sMainVirtualLotID <> "" Then
                sTrackInWaferID = ofrmLotStart.GetVirtualMappingCheck(ofrmLotStart.MAPPING_USER_COL, CStr(vLotID))
                Call modLogCtrl.LogTrace("TrackInWaferID_v1 = " & sTrackInWaferID, moAppLog) 'Add by Samson AutoCPLotStart 新增Log -改善無預警Hang 住 on 20260929
            Else
                sTrackInWaferID = sWaferID '一般批
                Call modLogCtrl.LogTrace("TrackInWaferID_v2 = " & sTrackInWaferID, moAppLog) 'Add by Samson AutoCPLotStart 新增Log -改善無預警Hang 住 on 20260929
            End If
            
            If sTrackInWaferID <> "" Then
                '從Me.TimeStampChange_M5改為.SBoxSpread_CheckData, Modify by Weilun on 20220314 for Req.為AutoCPLotServer設計資料存取物件, 以取代使用Spread造成的異常
'                If Me.TimeStampChange_M5(oLot.Id, oLot.TimeStamp, ofrmLotStart.spdTrackInInfo, miSPDTRACKININFO_LOT_ID) = True Then
                If .SBoxSpread_CheckData(miSPDTRACKININFO_LOT_ID, oLot.Id, miSPDTRACKININFO_TIMESTAMP, oLot.TimeStamp) = False Then
                'UtShowMsgBox gsMSG_TIMESTAMP_CHANGE & " :LotId=" & sLotID, , "Lot TimeStamp Change"
                    sErrMsg = gsMSG_TIMESTAMP_CHANGE & " :LotId=" & sLotID
                    Call modLogCtrl.LogTrace("SBoxSpread_ErrMsg = " & sErrMsg, moAppLog) 'Add by Samson AutoCPLotStart 新增Log -改善無預警Hang 住 on 20260929
                    GoTo ExitHandler
                End If
            End If
        Next
    End With
    'Add by Weilun on 20211006 for Project.BE 工業 3.5 Phase 36 - CP AGV導入專案 <end>
                
    With ofrmLotStart.spdTrackInInfo
        For lRow = 1 To .MaxRows
            Call .GetText(miSPDTRACKININFO_LOT_ID, lRow, vLotID) 'Get Lot Id

            Set oLot = moFwWIP.LotById(vLotID)
            If oLot Is Nothing Then
                Call RaiseError(glERR_INVALIDOBJECT, _
                                FormatErrorText(gsETX_INVALIDOBJECT, "FwLot"))
            End If
            
            '如果返回空值表示這片的WaferID沒勾選到
            If sMainVirtualLotID <> "" Then
                sTrackInWaferID = ofrmLotStart.GetVirtualMappingCheck(ofrmLotStart.MAPPING_USER_COL, CStr(vLotID))
                Call modLogCtrl.LogTrace("TrackInWaferID_v3 = " & sTrackInWaferID, moAppLog) 'Add by Samson AutoCPLotStart 新增Log -改善無預警Hang 住 on 20260929
            Else
                sTrackInWaferID = sWaferID '一般批
                Call modLogCtrl.LogTrace("TrackInWaferID_v4 = " & sTrackInWaferID, moAppLog) 'Add by Samson AutoCPLotStart 新增Log -改善無預警Hang 住 on 20260929
            End If

            'If TimeStampChange(oLot.Id, oLot.TimeStamp, ofrmLotStart.spdTrackInInfo, miSPDTRACKININFO_LOT_ID) = False Then 'Mark by Weilun on 20211006 for Project.BE 工業 3.5 Phase 36 - CP AGV導入專案
                If sTrackInWaferID <> "" Then
                                    
                    sEqpLotIDs = sEqpLotIDs & "," & oLot.Id
                    '重複IPN不串,Modify by Weilun on 20210303 for Project.CP Merge Test
                    If GetStrPosInArray(sEqpLotIPNs, oLot.CustomAttributes(gsLOT_CUSTOMATTR_IPN)) = 0 Then
                        sEqpLotIPNs = sEqpLotIPNs & "," & oLot.CustomAttributes(gsLOT_CUSTOMATTR_IPN)
                        Call modLogCtrl.LogTrace("EqpLotIPNs = " & sEqpLotIPNs, moAppLog) 'Add by Samson AutoCPLotStart 新增Log -改善無預警Hang 住 on 20260929
                    End If
                    
                    'Add by Weilun on 20210707 for ReqNo.BE#202100174 <start>
                    '用於Rebuild EQ Info
                    sActualEqpLotIDs = sActualEqpLotIDs & "," & oLot.Id
                    If GetStrPosInArray(sActualEqpLotIPNs, oLot.CustomAttributes(gsLOT_CUSTOMATTR_IPN)) = 0 Then
                        sActualEqpLotIPNs = sActualEqpLotIPNs & "," & oLot.CustomAttributes(gsLOT_CUSTOMATTR_IPN)
                        Call modLogCtrl.LogTrace("ActualEqpLotIPNs = " & sActualEqpLotIPNs, moAppLog) 'Add by Samson AutoCPLotStart 新增Log -改善無預警Hang 住 on 20260929
                    End If
                    'Add by Weilun on 20210707 for ReqNo.BE#202100174 <end>
                
                    '===========================
                    '取得Track In 需要的資料 (each Lot)
                    '===========================
                    Call .GetText(miSPDTRACKININFO_IPN, lRow, vIPN)
                    Call .GetText(miSPDTRACKININFO_STEP, lRow, vStep)
                    Call .GetText(miSPDTRACKININFO_ERUN_TIC_NO, lRow, vErunticno)
                    Call .GetText(miSPDTRACKININFO_PGNAME, lRow, vPgName)
                    Call .GetText(miSPDTRACKININFO_PROC_TIME, lRow, vProcTime)
                    Call .GetText(miSPDTRACKININFO_PROC_TIME_UNIT, lRow, vProcTimeUnit)
                    Call .GetText(miSPDTRACKININFO_TEMP, lRow, vTemp)
                    Call .GetText(miSPDTRACKININFO_DOCTYPE, lRow, vDocType)
                    
                    '===========================
                    'Track In
                    '===========================
                    '初始化Rule使用記錄
                    sRuleStartTime = GetCurrentTime(moAppLog, moProRawSql)
                    Call InsertMesRunRuleHist(moAppLog, moProRawSql, App.EXEName, "Auto", sRuleStartTime, moFwOPR.ActiveUser.UserName, oLot.Id, oEqp.Id)
        
                    'sGroupHistory add by Weilun on 20210503 for Project.CP Merge Test fix
                    Call TrackIn(CStr(vLotID), _
                             oEqp, _
                             CStr(vStep), _
                             moFwOPR.ActiveUser.UserName, _
                             CStr(vPgName), CStr(vProcTime), CStr(vProcTimeUnit), _
                             CStr(vTemp), CStr(vDocType), CStr(vIPN), _
                             sLotStatus, CStr(vErunticno), sComments, False, sGroupHistory)
                    oLot.Refresh
                    
                    iTrcakInCount = iTrcakInCount + 1
                    
                    'Modified by Jack on 2017/10/25 for BE 工業 3.5 Phase 12 - CP 抽測、重工、續測自動化. <Start>
                    'Call ChkTdsTestSum(oLot, sCheckPGName, msOprID, sTestWaferNO)
                    'sCheckTemperature added by Jack on 2018/06/28 for BE 工業 3.5 Phase 11– MES 生產資訊自動化 - TECN自動化 Enhance.
                    Call ChkTdsTestSum(oLot, sEqID, CStr(vPgName), moFwOPR.ActiveUser.UserName, sTrackInWaferID, CStr(vTemp))
                    'Modified by Jack on 2017/10/25 for BE 工業 3.5 Phase 12 - CP 抽測、重工、續測自動化. <End>
                    Call modLogCtrl.LogTrace("ChkTdsTestSum Finish", moAppLog) 'Add by Samson AutoCPLotStart 新增Log -改善無預警Hang 住 on 20260929
                    'Add by Weilun on 20180330 for BE工業 3.5 Phase 16 - CP Auto Lot Complete <start>
                    Call InitCPAutoComplete(moAppLog, moProRawSql, CStr(vLotID), CStr(sStepName), moFwOPR.ActiveUser.UserName)
                    'Add by Weilun on 20180330 for BE工業 3.5 Phase 16 - CP Auto Lot Complete <end>
                    Call modLogCtrl.LogTrace("InitCPAutoComplete Finish", moAppLog) 'Add by Samson AutoCPLotStart 新增Log -改善無預警Hang 住 on 20260929
                    'Add by Weilun on 20180205 for ReqNo.BE#201800049_MES 更新 for 自動設定抽測刻號 <start>
                    '寫入Rule完成記錄
                    Call UpdateMesRunRuleHist(moAppLog, _
                                             moProRawSql, _
                                             App.EXEName, _
                                             "Auto", _
                                             sRuleStartTime, _
                                             moFwOPR.ActiveUser.UserName, _
                                             GetCurrentTime(moAppLog, moProRawSql), _
                                             "")
                    'Add by Weilun on 20180205 for ReqNo.BE#201800049_MES 更新 for 自動設定抽測刻號 <end>
        
                    If CStr(vLotID) = sSampleLotID Then
                        sSampleAccNo = sAccNo
                        sSampleChangePGM = sChangePGM
                        sSampleProbeVendor = sProbeVendor
                    End If
        
                    If sMainVirtualLotID = "" Then '非虛擬併批TrackIn完就離開了
                        Call modLogCtrl.LogTrace("MainVirtualLotIDExit For", moAppLog) 'Add by Samson AutoCPLotStart 新增Log -改善無預警Hang 住 on 20260929
                        Exit For
                    End If
                ElseIf sTrackInWaferID = "" And _
                       sMainVirtualLotID <> "" And _
                       oLot.CustomAttributes(gsLOT_CUSTOMATTR_STATUS) = gsLOTSTATUS_WAITR Then
        
                     'Add by Weilun on 20210707 for ReqNo.BE#202100174 <start>
                     sEqpLotIDs = sEqpLotIDs & "," & oLot.Id
                     Call modLogCtrl.LogTrace("MainVirtualLotID = " & sMainVirtualLotID & ", CUSTOMATTR_STATUS = " & oLot.CustomAttributes(gsLOT_CUSTOMATTR_STATUS) & ", EqpLotIDs = " & sEqpLotIDs & ".", moAppLog) 'Add by Samson AutoCPLotStart 新增Log -改善無預警Hang 住 on 20260929
                     If GetStrPosInArray(sEqpLotIPNs, oLot.CustomAttributes(gsLOT_CUSTOMATTR_IPN)) = 0 Then
                         sEqpLotIPNs = sEqpLotIPNs & "," & oLot.CustomAttributes(gsLOT_CUSTOMATTR_IPN)
                         Call modLogCtrl.LogTrace("EqpLotIPNs = " & sEqpLotIPNs, moAppLog) 'Add by Samson AutoCPLotStart 新增Log -改善無預警Hang 住 on 20260929
                     End If
                     'Add by Weilun on 20210707 for ReqNo.BE#202100174 <end>
        
                    If ChkLotAlreadyTest(CStr(vLotID)) = True Then
                        Call modLogCtrl.LogTrace("ChkLotAlreadyTest Start", moAppLog) 'Add by Samson AutoCPLotStart 新增Log -改善無預警Hang 住 on 20260929
                        '為虛擬併批中已測完的WAITR子批, Lot狀態轉BREAK
                        '可能換機台測造成此問題
                        
                        'sGroupHistory = msRuleName & "-" & GetTxnSeq(moProRawSql, moAppLog) '改為TrackIn前取得, Mark by Weilun on 20210503 for Project.CP Merge Test fix
                        
                        Set oComment = moFwWIP.CreateFwComment
                        oComment.Initialize msRuleName, msRuleName, "已測完的WAITR虛擬併批子批轉狀態為BREAK"
                        oLot.Refresh
                        oLot.AddComment oComment, moFwOPR.ActiveUser.UserName, sGroupHistory
                        oLot.Refresh
                        
                        'Modify lot Attribute Temperature to empty
                        Call modFwU.FwuModifyLotCustomAttribute(oLot, modConstFwAttr.gsLOT_CUSTOMATTR_TEMPERATURE, "", _
                                                                moFwOPR.ActiveUser.UserName, sGroupHistory, moAppLog, , False)
                        
                        'Modify lot Lotstatus to "BREAK"
                        Call modFwU.FwuModifyLotCustomAttribute(oLot, gsLOT_CUSTOMATTR_STATUS, gsLOTSTATUS_BREAK, _
                                                                moFwOPR.ActiveUser.UserName, sGroupHistory, moAppLog)
                        Call modLogCtrl.LogTrace("ChkLotAlreadyTest Finish", moAppLog) 'Add by Samson AutoCPLotStart 新增Log -改善無預警Hang 住 on 20260929
                    Else 'Add by Weilun on 20210707 for ReqNo.BE#202100174
                        '其餘Case, 狀態本身不變, 只是做一次轉狀態寫GroupHistory
                        Call modFwU.FwuModifyLotCustomAttribute(oLot, gsLOT_CUSTOMATTR_STATUS, oLot.CustomAttributes(gsLOT_CUSTOMATTR_STATUS), _
                                                                moFwOPR.ActiveUser.UserName, sGroupHistory, moAppLog)
                    End If
                ElseIf sTrackInWaferID = "" And _
                       sMainVirtualLotID <> "" And _
                       oLot.CustomAttributes(gsLOT_CUSTOMATTR_STATUS) = gsLOTSTATUS_BREAK Then 'Add by Weilun on 20210707 for ReqNo.BE#202100174
                       
                    sEqpLotIDs = sEqpLotIDs & "," & oLot.Id
                    Call modLogCtrl.LogTrace("TrackInWaferID = " & sTrackInWaferID & ", EqpLotIDs = " & sEqpLotIDs, moAppLog) 'Add by Samson AutoCPLotStart 新增Log -改善無預警Hang 住 on 20260929
                    If GetStrPosInArray(sEqpLotIPNs, oLot.CustomAttributes(gsLOT_CUSTOMATTR_IPN)) = 0 Then
                        sEqpLotIPNs = sEqpLotIPNs & "," & oLot.CustomAttributes(gsLOT_CUSTOMATTR_IPN)
                    End If
                    
                    '狀態本身不變, 只是做一次轉狀態寫GroupHistory
                    Call modFwU.FwuModifyLotCustomAttribute(oLot, gsLOT_CUSTOMATTR_STATUS, oLot.CustomAttributes(gsLOT_CUSTOMATTR_STATUS), _
                                                            moFwOPR.ActiveUser.UserName, sGroupHistory, moAppLog)
                End If
            'End If
        Next
    End With
    
    If Left(sEqpLotIDs, 1) = "," Then sEqpLotIDs = Mid(sEqpLotIDs, 2)
    If Left(sEqpLotIPNs, 1) = "," Then sEqpLotIPNs = Mid(sEqpLotIPNs, 2)
                
    'Add by Weilun on 20210707 for ReqNo.BE#202100174 <start>
    If Left(sActualEqpLotIDs, 1) = "," Then sActualEqpLotIDs = Mid(sActualEqpLotIDs, 2)
    If Left(sActualEqpLotIPNs, 1) = "," Then sActualEqpLotIPNs = Mid(sActualEqpLotIPNs, 2)
    'Add by Weilun on 20210707 for ReqNo.BE#202100174 <end>
                                    
    If iTrcakInCount = 0 Then '沒有Lot成功TrackIn, 機台不該變更狀態
        sErrMsg = "No Lot Track In!" '避免控訊息導致Sikuli無法運作, Add by Weilun on 20211221 for Project.BE 工業 3.5 Phase 39 - CP AGV導入專案 - 建立 AGV 派工 & Status 監控系統
        GoTo ExitHandler
    End If
                
    '機台變更狀態
    'sGroupHistory add by Weilun on 20210503 for Project.CP Merge Test fix
    Call TrackIn_EqOnly(oEqp, sEqpLotIDs, sEqpLotIPNs, sSamplePgName, moFwOPR.ActiveUser.UserName, sSampleErunticno, iTrcakInCount, ofrmLotStart, sGroupHistory)
    Call modLogCtrl.LogTrace("TrackIn_EqOnly Finish", moAppLog) 'Add by Samson AutoCPLotStart 新增Log -改善無預警Hang 住 on 20260929
    
    Call RebuildEqInfo(oEqp, sActualEqpLotIDs, sActualEqpLotIPNs, moFwOPR.ActiveUser.UserName) 'Add by Weilun on 20210707 for ReqNo.BE#202100174
    Call modLogCtrl.LogTrace("RebuildEqInfo Finish", moAppLog) 'Add by Samson AutoCPLotStart 新增Log -改善無預警Hang 住 on 20260929
         
    If sMainVirtualLotID <> "" Then 'Add by Weilun on 20210408 for Project.CP Merge Test
        Process_LotStart = SetXMLTag("FLAG", "LotStart") & _
                           SetXMLTag("PF", "P") & _
                           CallSikuli(sMainVirtualLotID, sEqID, sEqType2, sSampleAccNo, sEQUser, sEQPasswd, sEqIP, sSampleChangePGM, sSampleProbeVendor)
    Else
        Process_LotStart = SetXMLTag("FLAG", "LotStart") & _
                           SetXMLTag("PF", "P") & _
                           CallSikuli(sSampleLotID, sEqID, sEqType2, sSampleAccNo, sEQUser, sEQPasswd, sEqIP, sSampleChangePGM, sSampleProbeVendor)
    End If
                
'----
' Done
'----

ExitHandler:
    ' 1. 第一時間保留行號與錯誤資訊
    lErrLine = Erl
    Call GetErrInfo(msMODULE_ID, sProcID, typErrInfo, lErrLine)
    Call LogProcOut(msMODULE_ID, sProcID, typErrInfo, moAppLog)

    ' 2. 解除作用中的錯誤狀態，安全開啟 Resume Next
    On Error GoTo -1
    On Error Resume Next

    ' 3. 僅在發生執行期錯誤時，於清空物件前輸出完整診斷快照
    If typErrInfo.lErrNumber <> 0 Then
        sDiag = "[Process_LotStart ErrorDiag] Err=" & typErrInfo.lErrNumber & _
                " (" & typErrInfo.sErrDescription & ")" & _
                " | Step=" & sTrackStep & _
                " | Erl=" & lErrLine & _
                " | Lot=" & sLotID & _
                " | Eq=" & sEqID & _
                " | Wafer=" & sWaferID & _
                " | PGM=" & sCheckPGName
        If Not colRS Is Nothing Then
            sDiag = sDiag & " | colRS.Count=" & colRS.Count
            If colRS.Count > 0 Then
                ' 印出第 1 筆回傳有幾個欄位，方便判斷是否 ProRawSql 回覆錯位
                sDiag = sDiag & " | Row1Cols=" & colRS.Item(1).Count
            End If
        Else
            sDiag = sDiag & " | colRS=Nothing"
        End If
        If Len(sSQL) > 0 Then
            sDiag = sDiag & " | LastSQL=" & Left$(sSQL, 500)
        End If
        If Not moAppLog Is Nothing Then
            Call LogTrace(sDiag, moAppLog)
        End If
    End If

    ' 4. 清理 Form 與 COM 物件
    If Not mfrmLoadProgram Is Nothing Then
        Unload mfrmLoadProgram
        Set mfrmLoadProgram = Nothing
    End If
    If Not mfrmMain Is Nothing Then
        Unload mfrmMain
        Set mfrmMain = Nothing
    End If
    If Not ofrmLotStart Is Nothing Then
        Unload ofrmLotStart
        Set ofrmLotStart = Nothing
    End If
    Set oLot = Nothing
    Set oEqp = Nothing
    Set colRS = Nothing
    Set colRaws = Nothing
    Set colCurLotList = Nothing
    Set colVirMap = Nothing
    Set colVirtualList = Nothing
    On Error GoTo 0

    If sErrMsg <> "" Then
        Process_LotStart = SetXMLTag("FLAG", "LotStart") & _
                           SetXMLTag("PF", "F") & _
                           SetXMLTag("LOTID", sLotID) & _
                           SetXMLTag("FAILREASON", sErrMsg)
        Call SendToCPMonitor(gsEVENT_TYPE_AGV_LS_ERROR, sLotID, sEqID, sErrMsg, sSQL)
        sErrMsg = ""
    End If

ErrorHandler:
    If typErrInfo.lErrNumber Then
        Process_LotStart = SetXMLTag("FLAG", "LotStart") & _
                           SetXMLTag("PF", "F") & _
                           SetXMLTag("LOTID", sLotID) & _
                           SetXMLTag("FAILREASON", typErrInfo.sErrDescription)
        Call SendToCPMonitor(gsEVENT_TYPE_AGV_LS_ERROR, sLotID, sEqID, typErrInfo.sErrDescription, sSQL)
        If mbRestarting Then Exit Function

        Select Case typErrInfo.lErrNumber
            Case glERR_INVALIDOBJECT
            Case Else
                typErrInfo.sUserText = "Fail to execute application, please call IT support!!" & vbCrLf & _
                                        "程式執行失敗, 請洽IT人員處理"
        End Select

        On Error Resume Next
        If Not moFwOPR Is Nothing And Not moProRawSql Is Nothing Then
            Call UpdateMesRunRuleHist(moAppLog, _
                                     moProRawSql, _
                                     App.EXEName, _
                                     "Auto", _
                                     sRuleStartTime, _
                                     moFwOPR.ActiveUser.UserName, _
                                     GetSystemTime(moAppLog, moFwWIP, moFwWF, moCwMbx), _
                                     "System Error")
        End If
        Call HandleError(False, typErrInfo, , moAppLog, False, sSQL)
        Call RestartMain
    End If

End Function
'Mark By Weilun on 20210223 for Project.CP Merge Test
''================================================================================
'' Sub: Process_LotStart()
''--------------------------------------------------------------------------------
'' Description:  <Type your Sub description here...>
''--------------------------------------------------------------------------------
'' Author:       Sam, CIT 2020-05-13
''--------------------------------------------------------------------------------
'' Parameters:
''................................................................................
'' ARGUMENTS
''   oLogCtrl            (I) [Optional] Valid reference to a Object object
''   Argument2           (I) <Description goes here...>
''   Argument3           (O) <Description goes here...>
''
'' NON-LOCAL ARGS
''   NonLoc1         (I) <Description goes here...>
''   NonLoc2         (I) <Description goes here...>
''
''--------------------------------------------------------------------------------
'' Revision History:
''................................................................................
'' [REV 01] <AuthorName>, <CompanyName> <YYYY/MM/DD>
'' 1) <Description goes here...>
''    <Line 2...>
''
'' [REV 02] <AuthorName>, <CompanyName> <YYYY/MM/DD>
'' 1) <Description goes here...>
''    <Line 2...>
''
''================================================================================
'Private Function Process_LotStart_Old(ByVal sLotID As String, ByVal sEqID As String, ByVal sWaferID As String) As String
'On Error GoTo ExitHandler:
'Dim sProcID As String
'Dim typErrInfo As tErrInfo
'
'Dim mfrmLoadProgram As frmLoadProgram
'Dim mfrmTECN        As frmTECN
'Dim ofrm As Object
'
'Dim sSQL As String
'Dim colRaws As Collection
'Dim colRS As Collection
'Dim oEqp As FwEquipment
'Dim oLot As FwLot
'
'Dim sIPN As String
'Dim sErunTicNO As String
'Dim sFollowProd As String
'Dim sStage As String
'Dim sPath As String
'Dim sSubSysID As String
'Dim sTECNLotID As String
'Dim sAssignProbecardType As String
'Dim sAssignSubSystem As String
'
'Dim sStepID As String
'Dim sStepName As String
'Dim sProdGroup As String
'
'Dim sSpecifyEQ As String
'Dim sSpecifyEqIds As String
'
'Dim sCheckPGID As String
'Dim sCheckPGName As String
'Dim sCheckPgMode As String
'Dim sCheckProbeCardType As String
'Dim sCheckTemperature As String
'Dim sCheckWsDeviceFile As String
'
'Dim sSpecialLotID As String
'
'Dim dProcTime As Double
'Dim sProcUnit As String
'
'Dim sTestWaferNO As String
'Dim lTestWaferCount As Long
'Dim sTestMode       As String
'Dim sCheckSum       As String
'Dim sPkgType        As String
'Dim sSpeed          As String
'Dim sCode           As String
'Dim sSiteDie As String
'
'Dim sAccNo As String
'Dim sLotStatus As String
'Dim sComments As String
'Dim sEqType2 As String
'Dim sStopTicNo As String
'
'Dim sLocalIP As String
'Dim sEqIP As String
'Dim sPCIP As String
'
'Dim sChangePGM As String
'Dim sPgName As String
'
'Dim sDeptNo As String
'
'Dim sCheckResult            As String
'Dim sAllLotFlag             As String 'LoadProgram 加傳之Item-1.
'Dim sUntestedWaferId        As String 'LoadProgram 加傳之Item-2.
'Dim sCpSamplingCount        As String 'CpSamplingCount設定筆數(判斷0或>1)
'Dim sSixthDigitErrorMessage As String '6thDigitErrorMessage
'Dim sWaitTestPCs            As String '待抽測片數
'Dim sTestedWaferId          As String
'Dim sSystemChecked          As String 'Add by Weilun on 20201216 for ReqNo.BE#202000478
'
'Dim mfrmMain                As New frmCpSampling
'Dim colResult               As Collection
'Dim sGroupHistory           As String
'Dim sHoldComment_CH         As String
'Dim sHoldComment_EN         As String
'Dim sProbeVendor            As String
'Dim sProbeType              As String
'Dim sSubSys1                As String
'Dim iResult                 As VbMsgBoxResult
'
'Dim chkID                   As CheckBox
'Dim sRuleStartTime          As String
'
'Dim vUntestWQty As Variant
'Dim iUnTestWQty As Integer
'
'Dim sErrMsg As String
'Dim sMsg  As String
'
'Dim vWafer As Variant
'Dim lIdx As Long
'
'Dim sTimeStamp As String
'
'Dim sEQUser As String
'Dim sEQPasswd As String
'
'Dim sRtnMsg As String
'
''-----
'' Init
''----
'
'    sProcID = "Process_LotStart"
'    Call LogProcIn(msMODULE_ID, sProcID, moAppLog) '"Entering Function...", moapplog, glLOG_PROC, msMODULE_ID, sProcID)
'    sProbeVendor = ""
'
'    Set oLot = FwuRetrieveLot(moFwWIP, sLotID, moAppLog)
'
'    sTimeStamp = oLot.TimeStamp
'
'    Set oEqp = FwuRetrieveEqp(moFwMDL, sEqID)
'
'    sSQL = "select a." & gsCAT_TEIP_EQIP & ",a." & gsCAT_TEIP_PCIP & " from " & gsCAT_TBL_EQ_IP & " a where a." & gsCAT_TEIP_EQID & " = '" & sEqID & "' "
'    Set colRS = moProRawSql.QueryDatabase(sSQL)
'    If colRS.Count > 0 Then
'        sEqIP = colRS.Item(1).Item(gsCAT_TEIP_EQIP)
'        sPCIP = colRS.Item(1).Item(gsCAT_TEIP_PCIP)
'    End If
'
'    Call GetEQUserInfo(sLotID, sEqID, sEQUser, sEQPasswd)
'
'    '初始化Rule使用記錄, 對應為Done之前(End)與Error Handler(Error)
'    sRuleStartTime = GetSystemTime(moAppLog, moFwWIP, moFwWF, moCwMbx)
'    Call InsertMesRunRuleHist(moAppLog, moProRawSql, App.EXEName, "Auto", sRuleStartTime, moFwOPR.ActiveUser.UserName, oLot.Id, oEqp.Id)
'
'    sIPN = oLot.CustomAttributes(gsLOT_CUSTOMATTR_IPN)
'    sEqType2 = oEqp.CustomAttributes(gsEQP_CUSTOMATTR_EQ_TYPE2)
'
'    sSQL = "select a." & gsCAT_TLATT_STAGE & " , a." & gsCAT_TLATT_ROUTE & " ,b." & gsCAT_TLI_ERUNTICNO & " " & _
'           " ,a." & gsCAT_TLATT_PRODGROUP & " , a." & gsCAT_TLATT_STEPID & " " & _
'           " ,a." & gsCAT_TLATT_STEPNAME & " , a." & gsCAT_TLATT_ROUTE & " " & _
'           " ,b." & gsCAT_TLI_ASSIGNPROBECARD & " , b." & gsCAT_TLI_ASSIGNSUBSYSTEM & " " & _
'           " , b." & gsCAT_TLI_TECN_LOT_ID & " " & _
'           " from " & gsCAT_TBL_LOT_ATTRIBUTE & " a , " & gsCAT_TBL_LOT_INFO & " b " & _
'           " where a." & gsCAT_TLATT_LOTID & " = b." & gsCAT_TLI_LOT_ID & " " & _
'           " and a." & gsCAT_TLATT_LOTID & " = '" & sLotID & "' "
'    Set colRS = moProRawSql.QueryDatabase(sSQL)
'    If colRS.Count > 0 Then
'        sPath = colRS.Item(1).Item(gsCAT_TLATT_ROUTE)
'        sStage = colRS.Item(1).Item(gsCAT_TLATT_STAGE)
'        sProdGroup = colRS.Item(1).Item(gsCAT_TLATT_PRODGROUP)
'        sStepID = colRS.Item(1).Item(gsCAT_TLATT_STEPID)
'        sStepName = colRS.Item(1).Item(gsCAT_TLATT_STEPNAME)
'        sErunTicNO = colRS.Item(1).Item(gsCAT_TLI_ERUNTICNO)
'        sAssignProbecardType = colRS.Item(1).Item(gsCAT_TLI_ASSIGNPROBECARD)
'        sAssignSubSystem = colRS.Item(1).Item(gsCAT_TLI_ASSIGNSUBSYSTEM)
'        sTECNLotID = colRS.Item(1).Item(gsCAT_TLI_TECN_LOT_ID)
'    End If
'
'    sSQL = "select a." & gsCAT_TER_FOLLOW_PRODUCT & " " & _
'           " from " & gsCAT_TBL_ERUN_REQ & " a " & _
'           " where a." & gsCAT_TER_TICKET_NO & " = '" & sErunTicNO & "' " & _
'           " and a." & gsCAT_TER_LOT_ID & " = '" & sLotID & "' " & _
'           " and a." & gsCAT_TER_DELETE_FLAG & " = 'N' " & _
'           " and a." & gsCAT_TER_STAGE & " = '" & sStage & "' "
'    Set colRS = moProRawSql.QueryDatabase(sSQL)
'    If colRS.Count > 0 Then
'        sFollowProd = colRS.Item(1).Item(gsCAT_TER_FOLLOW_PRODUCT)
'    End If
'
'    If sFollowProd = "N" Then
'        Call GetErunRecipe(sErunTicNO, sStepID, sEqType2 _
'                           , sCheckPGName, sCheckPGID, sCheckPgMode, sCheckTemperature _
'                           , sCheckProbeCardType, sCheckWsDeviceFile, dProcTime, sProcUnit, sSpecialLotID, sAssignSubSystem)
'
'    ElseIf sTECNLotID <> "" Then
'        Call GetLotRecipe(sLotID, sIPN, sStage, sPath, sTECNLotID, sStepID, sEqType2, sAssignSubSystem _
'                           , sCheckPGName, sCheckPGID, sCheckPgMode _
'                           , sCheckTemperature, sCheckProbeCardType, sCheckWsDeviceFile _
'                           , sSpecifyEQ, sSpecifyEqIds, dProcTime, sProcUnit, sSiteDie)
'
'    Else
'        Call GetProdSpecRecipe(sLotID, sIPN, sStage, sPath, sProdGroup, sStepID, sEqType2, sAssignSubSystem _
'                           , sCheckPGName, sCheckPGID, sCheckPgMode _
'                           , sCheckTemperature, sCheckProbeCardType, sCheckWsDeviceFile _
'                           , sSpecifyEQ, sSpecifyEqIds, sStopTicNo, dProcTime, sProcUnit, sSiteDie)
'    End If
'
'
''----
'' Condition Checking
''----
'
'    If oEqp.CustomAttributes(gsEQP_CUSTOMATTR_SUBSYS1) <> "" Then
'        sSubSysID = oEqp.CustomAttributes(gsEQP_CUSTOMATTR_SUBSYS1)
'    End If
'    If oEqp.CustomAttributes(gsEQP_CUSTOMATTR_SUBSYS2) <> "" Then
'        If sSubSysID = "" Then
'            sSubSysID = oEqp.CustomAttributes(gsEQP_CUSTOMATTR_SUBSYS2)
'        Else
'            sSubSysID = sSubSysID & "," & oEqp.CustomAttributes(gsEQP_CUSTOMATTR_SUBSYS2)
'        End If
'    End If
'
'   sPgName = oEqp.CustomAttributes(gsEQP_CUSTOMATTR_CUR_PG_NAME) 'Add by Sam on 20170731
'
'    If sFollowProd <> "N" Then
'        If CheckIPNRelease(sIPN, moFwWIP, moAppLog, moProRawSql) = False Then
'            sErrMsg = "IPN尚未Release，請通知PE處理!!" & vbNewLine & _
'                         "(需求單號:JC201400015)"
'            GoTo ExitHandler
'        End If
'    End If
'
'    sMsg = ""
'    sMsg = CheckStopTest(oLot.Id, oEqp.Id)
'    If sMsg <> "" Then
'        sErrMsg = sMsg
'        GoTo ExitHandler
'    End If
'
'    sMsg = ""
'    sMsg = CheckLotRecipe(sEqID, sCheckProbeCardType, sCheckWsDeviceFile, sCheckTemperature)
'    If sMsg <> "" Then
'        sErrMsg = sMsg
'        GoTo ExitHandler
'    End If
'
'    If sWaferID = "" Then
'        sErrMsg = "請勾選Assigned Wafer Id."
'        GoTo ExitHandler
'    End If
'
'    sWaferID = Replace(sWaferID, ";", ",")
'    vWafer = Split(sWaferID, ",")
'    sWaferID = ""
'    For lIdx = LBound(vWafer) To UBound(vWafer)
'        sWaferID = sWaferID & "," & Format(vWafer(lIdx), "00")
'    Next
'    If Left(sWaferID, 1) = "," Then sWaferID = Mid(sWaferID, 2)
'    sWaferID = SortWaferID(sWaferID, ",")
'
''----
'' Action
''----
'
'    Load mfrmMain
'    With mfrmMain
'       Set .CwMbxControl = moCwMbx
'       Set .FwMDLControl = moFwMDL
'       Set .FwWIPControl = moFwWIP
'       Set .FwOPRControl = moFwOPR
'       Set .FwPRPControl = moFwPRP
'       Set .FwWFControl = moFwWF
'       Set .FwCATControl = moFwCAT
'       Set .MainTraceLog = moAppLog
'       Set .ProRawSqlControl = moProRawSql
'           .RuleName = msRuleName
'           .LotID = sLotID
'           '.EqpId = msEqpId
'           .Init
'           sCpSamplingCount = .CpSamplingCount 'CpSamplingCount設定筆數(判斷0或>1)
'           sSixthDigitErrorMessage = .SixthDigitErrorMessage '6thDigitErrorMessage
'           sWaitTestPCs = .WaitTestPCs '待抽測片數
'           sTestedWaferId = .TestedWaferId
'           sSystemChecked = .UntestedWaferId 'Add by Weilun on 20201216 for ReqNo.BE#202000478
'
'        Unload mfrmMain
'    End With
'
'    sAllLotFlag = "N" 'LoadProgram 加傳之Item-1.固定N
'    sUntestedWaferId = sWaferID 'LoadProgram 加傳之Item-2.
'
'    If sErunTicNO = "" Then '工程品含FollowProd皆不執行
'        If sUntestedWaferId <> "" Then
'            vUntestWQty = Split(sUntestedWaferId, ",")
'            iUnTestWQty = UBound(vUntestWQty) + 1
'        Else
'            iUnTestWQty = 0
'        End If
'        sRtnMsg = "Y"
'        If CheckEqAccUsage(moProRawSql, moAppLog, oEqp, oLot, CStr(iUnTestWQty), sRtnMsg) = False Then
'            sErrMsg = sRtnMsg
'            GoTo ExitHandler
'        End If
'        sRtnMsg = "Y"
'        If CheckPMDate(moProRawSql, moAppLog, oLot, oEqp, sCheckPGID, sCheckPGName, sAssignSubSystem, CStr(iUnTestWQty), sRtnMsg) = False Then
'            sErrMsg = sRtnMsg
'            GoTo ExitHandler
'        End If
'    End If
'
'    If sStepName Like "SORT*" And Mid(sStepID, 3, 1) <> "2" Then
'        sHoldComment_CH = ""
'        sHoldComment_EN = ""
'        If Val(sCpSamplingCount) = 0 Then
'            sHoldComment_CH = "Tbl_Cp_Sampling_Rule未串到任一筆設定，Hold PE處置。"
'            sHoldComment_EN = "Hold PE check because no sampling test rule was found for this lot."
'        ElseIf Val(sCpSamplingCount) > 1 Then
'            sHoldComment_CH = "Tbl_Cp_Sampling_Rule同一Priority串到多筆設定，請洽PE人員。"
'            sHoldComment_EN = "Hold PE check because multi-sampling test rule was found for this lot."
'        ElseIf Trim(sSixthDigitErrorMessage) <> "" Then
'            sHoldComment_CH = "此Lot 6th-digit 不符合抽測條件, 請PE確認抽測 rule。"
'            sHoldComment_EN = "Hold PE check because 6th-digit sampling test rule was not matched for this lot."
'        ElseIf Val(sWaitTestPCs) <= 0 Then '已滿足抽測片數，不允許執行Lot start
'            sHoldComment_CH = "Lot 已滿足抽測片數規則，Hold PE處置。"
'            sHoldComment_EN = "Hold PE check because tested wafer has matched the criteria of sampling test rule."
'        End If
'
'        '上述四種case皆Hold MK330，HoldReason=HOLD PEIS，HoldComment寫入錯誤訊息內容。
'        If sHoldComment_CH <> "" Then
'            sSQL = "SELECT REASONCODE FROM TBL_REASONCODE WHERE GROUP1='PE' and CATEGORY='Department'"
'            Set colResult = moProRawSql.QueryDatabase(sSQL)
'            If colResult.Count > 0 Then
'                sDeptNo = colResult.Item(1).Item(1)
'            Else
'                sDeptNo = "MK330"
'            End If
'
'            sGroupHistory = msRuleName & "-" & GetTxnSeq(moProRawSql, moAppLog)
'
'            Call modCustom.HoldLot(moAppLog, moFwWIP, moFwWF, moCwMbx, oLot, _
'                                  sDeptNo, "HOLD PEIS", _
'                                  gsHOLD_TYPE_SYS_HOLD, moFwOPR.ActiveUser.UserName, sGroupHistory, _
'                                  sHoldComment_CH & " " & sHoldComment_EN)
'
'            sErrMsg = sHoldComment_CH & vbNewLine & _
'                      sHoldComment_EN & vbNewLine & _
'                      "[Y2017-BE 工業 3.5 Phase 12 - CP 抽測、重工、續測自動化]"
'
'            GoTo ExitHandler
'        End If
'    End If
'
'    sSQL = "select B.VALDATA  from fweqpcurrentstate A, FWEQPCURRENTSTATE_PN2M B " & _
'           "  Where A.SysID = B.FROMID AND A.EQUIPMENTNAME = '" & oEqp.Id & "' AND B.KEYDATA = 'SubSys1'"
'    Set colRS = moProRawSql.QueryDatabase(sSQL)
'    If colRS.Count > 0 Then
'        sSubSys1 = colRS.Item(1).Item(1)
'    End If
'
'    sSQL = "select AREA4 as EQGROUP From VIEW_B2B_FWEQAREA a where a.EQID = '" & sSubSys1 & "' "
'    Set colRS = moProRawSql.QueryDatabase(sSQL)
'    If colRS.Count > 0 Then
'        sProbeType = colRS.Item(1).Item(1)
'    End If
'    If Trim(sProbeType) = "" Then
'        sProbeType = Space(1)
'    End If
'
'    sSQL = " select A." & gsCAT_TEV_VENDORNAME & " From " & gsCAT_TBL_EQ_VENDOR & " a " & _
'           " where a." & gsCAT_TEV_DELETEFLAG & " = 'N' and a." & gsCAT_TEV_EQGROUP & " = '" & sProbeType & "'"
'    Set colRS = moProRawSql.QueryDatabase(sSQL)
'    If colRS.Count > 0 Then
'        sProbeVendor = colRS.Item(1).Item(1)
'    End If
'    If Trim(sProbeVendor) = "" Then
'        sProbeVendor = Space(1)
'    End If
'
'    sTestMode = Replace(UCase(sStepName), "ORT", "")
'
'    If sFollowProd = "N" Then
'        Call GetRecipeInfo(sLotID, sErunTicNO, sIPN, sCheckSum, sPkgType, sSpeed, sCode, sProdGroup)
'    Else
'        Call GetIPNInfo(sIPN, sCheckSum, sPkgType, sSpeed, sCode, sProdGroup)
'    End If
'
'    If Not GetEqInfoForLoabProgram(sEqID, sSubSysID, sAccNo) Then
'        GoTo ExitHandler
'    End If
'
'    sSQL = "Select a." & gsCAT_TPL_PG_NAME & " ,a." & gsCAT_TPL_SOURCE & " from " & gsCAT_TBL_PGM_LIST & " a " & _
'           " where a." & gsCAT_TPL_CURRENT_TESTER_ID & " = '" & sEqID & "' " & _
'           " order by a." & gsCAT_TPL_CREATE_TIME & " desc "
'    Set colRS = moProRawSql.QueryDatabase(sSQL)
'    If colRS.Count > 0 Then
'        Call modLogCtrl.LogTrace("New PGM = " & sCheckPGName & ", Old Pgm in TBL_PGM_LIST, PGMName = " & colRS.Item(1).Item(gsCAT_TPL_PG_NAME) & ".", moAppLog) '20170929 log for tracking
'        If colRS.Item(1).Item(gsCAT_TPL_SOURCE) = "Setup" Then
'            sChangePGM = "Y"
'        Else
'            If sCheckPGName = colRS.Item(1).Item(gsCAT_TPL_PG_NAME) Then
'                sChangePGM = "N"
'            Else
'                sChangePGM = "Y"
'            End If
'        End If
'    Else
'        sChangePGM = "Y"
'        Call modLogCtrl.LogTrace("No Record found in TBL_PGM_NAME, EqID = " & sEqID & ".", moAppLog) '20170929 log for tracking
'    End If
'
'    Call modLogCtrl.LogTrace("Change PGM = " & sChangePGM & ".", moAppLog)
'
'    '===========
'    'LOADPROGRAM
'    Set mfrmLoadProgram = New frmLoadProgram
'    Load mfrmLoadProgram
'    With mfrmLoadProgram
'        Set .FwOPRControl = moFwOPR
'        Set .FwMDLControl = moFwMDL
'        Set .FwCATControl = moFwCAT
'        Set .FwWFControl = moFwWF
'        Set .FwWIPControl = moFwWIP
'        Set .FwPRPControl = moFwPRP
'        Set .CwMbxControl = moCwMbx
'        Set .MainTraceLog = moAppLog
'        Set .ProRawSqlControl = moProRawSql
'        '.RuleName = msRuleName
'
'        .ProdCode = Left(sProdGroup, 5)
'        .PgMode = sCheckPgMode
'        .PgId = sCheckPGID
'        .Site = sSiteDie
'        .SubSystem = sSubSysID
'        .AccessoryNo = sAccNo
'        .Source = "WsSikuliLotStart"
'        .LotID = sLotID
'        'Show Load Program info on form "frmLoadProgram"
'        .lblOperatorID.Caption = moFwOPR.ActiveUser.UserName
'        .lblLotId.Caption = sLotID
'        .lblTesterID.Caption = sEqID
'        .lblIPN.Caption = sIPN
'        .lblTestMode.Caption = sTestMode
'        .lblCheckSum.Caption = sCheckSum
'        .lblPkgType.Caption = sPkgType
'        .lblSpeed.Caption = sSpeed
'        .lblProgramName.Caption = sCheckPGName
'        .lblCodeNumber.Caption = sCode
'        .lblTemperature.Caption = sCheckTemperature
'        .lblWSDeviceFile.Caption = sCheckWsDeviceFile
'
'        .lblSpecialLotID.Caption = sSpecialLotID
'
'        .AllLotFlag = sAllLotFlag 'LoadProgram 加傳之Item-1.
'        .UntestedWaferId = sUntestedWaferId 'LoadProgram 加傳之Item-2.
'
'        '用於寫入tbl_pgm_list
''        .SystemChecked = sWaferID
'        .SystemChecked = sSystemChecked 'Add by Weilun on 20201216 for ReqNo.BE#202000478
'        .UserChecked = sWaferID
'
'        .Init
'
'        Call .cmdOk_Click
'        sProbeVendor = .ProbeVendor
'    End With
'    Unload mfrmLoadProgram
'    '===========
'
'    If oLot.TimeStamp <> sTimeStamp Then
'        sErrMsg = gsMSG_TIMESTAMP_CHANGE & " :LotId=" & sLotID & ", Lot TimeStamp Change"
'        GoTo ExitHandler
'    Else
'        Call TrackIn(sLotID, _
'                 oEqp, _
'                 sStepID, _
'                 moFwOPR.ActiveUser.UserName, _
'                 sCheckPGName, CStr(dProcTime), sProcUnit, _
'                 sCheckTemperature, sCheckPgMode, sIPN, _
'                sLotStatus, sErunTicNO, sComments)
'
'                oLot.Refresh
'
'        Process_LotStart = SetXMLTag("FLAG", "LotStart") & _
'                           SetXMLTag("PF", "P") & _
'                           CallSikuli(sLotID, sEqID, sEqType2, sAccNo, sEQUser, sEQPasswd, sEqIP, sChangePGM, sProbeVendor)
'
'        Call ChkTdsTestSum(oLot, sEqID, sCheckPGName, moFwOPR.ActiveUser.UserName, sUntestedWaferId, sCheckTemperature)
'
'    End If
'
'    Call InitCPAutoComplete(moAppLog, moProRawSql, sLotID, sStepName, moFwOPR.ActiveUser.UserName)
'
'    '寫入Rule完成記錄
'    Call UpdateMesRunRuleHist(moAppLog, _
'                             moProRawSql, _
'                             App.EXEName, _
'                             "Auto", _
'                             sRuleStartTime, _
'                             moFwOPR.ActiveUser.UserName, _
'                             GetSystemTime(moAppLog, moFwWIP, moFwWF, moCwMbx), _
'                             "")
''----
'' Done
''----
'
'ExitHandler:
'    If sErrMsg <> "" Then
'        Process_LotStart = SetXMLTag("FLAG", "LotStart") & _
'                           SetXMLTag("PF", "F") & _
'                           SetXMLTag("LOTID", sLotID) & _
'                           SetXMLTag("FAILREASON", sErrMsg)
'    End If
'
'    ' NOTE 1:
'    ' MUST CALL GetErrInfo() here first before another action
'    Call GetErrInfo(msMODULE_ID, sProcID, typErrInfo, Erl)
'    Call LogProcOut(msMODULE_ID, sProcID, typErrInfo, moAppLog)
'    ' <Your cleaning up codes goes here...>
'
'ErrorHandler:
'    If typErrInfo.lErrNumber Then
'        Process_LotStart = SetXMLTag("FLAG", "LotStart") & _
'                           SetXMLTag("PF", "F") & _
'                           SetXMLTag("LOTID", sLotID) & _
'                           SetXMLTag("FAILREASON", typErrInfo.sErrDescription)
'
'
'        ' NOTE 2:
'        ' If you have custom handling of some Errors, please
'        ' UN-REMARED the following Select Case block!
'        ' Also, modify if neccessarily!!!
'        '---- Start of Select Case Block ----
'        Select Case typErrInfo.lErrNumber
'            Case glERR_INVALIDOBJECT
'                ' Retry code goes here...
'            Case Else
'                typErrInfo.sUserText = "Fail to execute application, please call IT support!!" & vbCrLf & _
'                                        "程式執行失敗, 請洽IT人員處理"
'            End Select
'        '---- Start of Select Case Block ----
'        On Error GoTo ExitHandler:
'        'Add by Weilun on 20180205 for ReqNo.BE#201800049_MES 更新 for 自動設定抽測刻號 <start>
'        '寫入Rule失敗記錄(sComments = "System Error")
'        Call UpdateMesRunRuleHist(moAppLog, _
'                                 moProRawSql, _
'                                 App.EXEName, _
'                                 "Auto", _
'                                 sRuleStartTime, _
'                                 moFwOPR.ActiveUser.UserName, _
'                                 GetSystemTime(moAppLog, moFwWIP, moFwWF, moCwMbx), _
'                                 "System Error")
'        Call HandleError(False, typErrInfo, , moAppLog, False)
'    End If
'
'End Function


'================================================================================
' Sub: GetErunRecipe()
'--------------------------------------------------------------------------------
' Description:  <Type your Sub description here...>
'--------------------------------------------------------------------------------
' Author:       Sam Chen, CIT 2011/10/20
'--------------------------------------------------------------------------------
' Parameters:
'................................................................................
' ARGUMENTS
'   oLogCtrl            (I) [Optional] Valid reference to a Object object
'   Argument2           (I) <Description goes here...>
'   Argument3           (O) <Description goes here...>
'
' NON-LOCAL ARGS
'   NonLoc1         (I) <Description goes here...>
'   NonLoc2         (I) <Description goes here...>
'
'--------------------------------------------------------------------------------
' Revision History:
'................................................................................
' [REV 01] <AuthorName>, <CompanyName> <YYYY/MM/DD>
' 1) <Description goes here...>
'    <Line 2...>
'
' [REV 02] <AuthorName>, <CompanyName> <YYYY/MM/DD>
' 1) <Description goes here...>
'    <Line 2...>
'================================================================================
Private Sub GetErunRecipe(ByVal sErunTicNO As String, ByVal sStepID As String, ByRef sEqType2 As String _
                              , ByRef sPgName As String, ByRef sPgId As String, ByRef sPgMode As String _
                              , ByRef sTemp As String, ByRef sProbecard As String, ByRef sWsDeviceFile As String _
                              , ByRef dProcTime As Double, ByRef sProcUnit As String, ByRef sSpecialLotID As String _
                              , Optional ByVal sSubsystem As String)
On Error GoTo ExitHandler:
Dim sProcID As String
Dim typErrInfo As tErrInfo
Dim colRaws As Collection

Dim sSQL As String
Dim colRS As Collection
Dim iIndex As Integer


'----
' Init
'----
    sProcID = "GetProdSpec"
    Call LogProcIn(msMODULE_ID, sProcID, moAppLog)

'----
' Condition Checking
'----
    ' <Put your condition checking codes here>...
    
'----
' Action
'----
'Modify by Sam on 20140708 for Project 機台vs配件停復測系統建構 ,增加回傳pgid pgmode
    sSQL = "SELECT " & gsCAT_TERE_EQTYPE2 & " ," & gsCAT_TERE_PGNAME & " ," & gsCAT_TERE_PGID & " ," & gsCAT_TERE_PGMODE & _
                      "," & gsCAT_TERE_TEMPERATURE & "," & gsCAT_TERE_WSDEVICEFILE & _
                      "," & gsCAT_TERE_PROBECARDTYPE & "," & gsCAT_TERE_SPECIAL_LOT_ID & " " & _
                      "," & gsCAT_TERE_PROCESSTIME & "," & gsCAT_TERE_PROCTIMEUNIT & _
                      " from " & gsCAT_TBL_ERUN_RECIPE & _
                      " where " & gsCAT_TERE_STEPNO & " ='" & sStepID & "'" & _
                      " and " & gsCAT_TERE_DOCNO & "='" & sErunTicNO & "' " & _
                      " and " & gsCAT_TERE_DELETE_FLAG & " = 'N' "
                      
    If Trim(sEqType2) <> "" Then
        sSQL = sSQL & " and " & gsCAT_TERE_EQTYPE2 & " = '" & sEqType2 & "' "
    End If
    
    If Trim(sSubsystem) <> "" Then
        sSQL = sSQL & " and subsystem='" & Trim(sSubsystem) & "' "
    End If
                            
    sSQL = sSQL & " order by " & gsCAT_TERE_PROCESSTIME & " "
    
    Set colRaws = moProRawSql.QueryDatabase(sSQL)
    If colRaws Is Nothing Then
        Call RaiseError(glERR_INVALIDOBJECT, _
                    FormatErrorText(gsETX_INVALIDOBJECT, "Collection"))
    End If
    
    If colRaws.Count = 0 Then '無資料時去掉subsystem條件
        sSQL = "SELECT " & gsCAT_TERE_EQTYPE2 & " ," & gsCAT_TERE_PGNAME & " ," & gsCAT_TERE_PGID & " ," & gsCAT_TERE_PGMODE & _
                          "," & gsCAT_TERE_TEMPERATURE & "," & gsCAT_TERE_WSDEVICEFILE & _
                          "," & gsCAT_TERE_PROBECARDTYPE & "," & gsCAT_TERE_SPECIAL_LOT_ID & " " & _
                          "," & gsCAT_TERE_PROCESSTIME & "," & gsCAT_TERE_PROCTIMEUNIT & _
                          " from " & gsCAT_TBL_ERUN_RECIPE & _
                          " where " & gsCAT_TERE_STEPNO & " ='" & sStepID & "'" & _
                          " and " & gsCAT_TERE_DOCNO & "='" & sErunTicNO & "' " & _
                          " and " & gsCAT_TERE_DELETE_FLAG & " = 'N' "
                          
        If Trim(sEqType2) <> "" Then
            sSQL = sSQL & " and " & gsCAT_TERE_EQTYPE2 & " = '" & sEqType2 & "' "
        End If
                                
        sSQL = sSQL & " order by " & gsCAT_TERE_PROCESSTIME & " "
        
        Set colRaws = moProRawSql.QueryDatabase(sSQL)
        If colRaws Is Nothing Then
            Call RaiseError(glERR_INVALIDOBJECT, _
                    FormatErrorText(gsETX_INVALIDOBJECT, "Collection"))
        End If

    End If
    If colRaws.Count > 0 Then
        sEqType2 = colRaws.Item(1).Item(gsCAT_TERE_EQTYPE2)
        sPgName = colRaws.Item(1).Item(gsCAT_TERE_PGNAME)
        sTemp = colRaws.Item(1).Item(gsCAT_TERE_TEMPERATURE)
        sProbecard = colRaws.Item(1).Item(gsCAT_TERE_PROBECARDTYPE)
        sWsDeviceFile = colRaws.Item(1).Item(gsCAT_TERE_WSDEVICEFILE)
        dProcTime = Val(colRaws.Item(1).Item(gsCAT_TERE_PROCESSTIME))
        sProcUnit = colRaws.Item(1).Item(gsCAT_TERE_PROCTIMEUNIT)
        sSpecialLotID = colRaws.Item(1).Item(gsCAT_TERE_SPECIAL_LOT_ID)
        
        '轉成HR
        Select Case sProcUnit
            Case "MINS"
                dProcTime = dProcTime / 60
            Case "SECS"
                dProcTime = dProcTime / 60 / 60
        End Select
        
        sPgId = colRaws.Item(1).Item(gsCAT_TERE_PGID)
        sPgMode = colRaws.Item(1).Item(gsCAT_TERE_PGMODE)
        
    Else
        sPgName = ""
        sTemp = ""
        sProbecard = ""
        sWsDeviceFile = ""
        dProcTime = 0
        sPgId = ""
        sPgMode = ""
        sProcUnit = ""
        sSpecialLotID = ""
    End If
        
'----
' Done
'----

ExitHandler:
    ' NOTE 1:
    ' MUST CALL GetErrInfo() here first before another action
    Call GetErrInfo(msMODULE_ID, sProcID, typErrInfo, Erl)
    Call LogProcOut(msMODULE_ID, sProcID, typErrInfo, moAppLog)
    ' <Your cleaning up codes goes here...>
ErrorHandler:
    If typErrInfo.lErrNumber Then
        ' NOTE 2:
        ' If you have custom handling of some Errors, please
        ' UN-REMARED the following Select Case block!
        ' Also, modify if neccessarily!!!
        '---- Start of Select Case Block ----
        Select Case typErrInfo.lErrNumber
            Case glERR_INVALIDOBJECT
                ' Retry code goes here...
            Case Else
                typErrInfo.sUserText = "Fail to execute application, please call IT support!!" & vbCrLf & _
                                        "程式執行失敗, 請洽IT人員處理"
            End Select
        '---- Start of Select Case Block ----
        On Error GoTo ExitHandler:
        Call HandleError(False, typErrInfo, , moAppLog, False)
        Call RestartMain
    End If
End Sub


'================================================================================
' Sub: GetProdSpecRecipe()
'--------------------------------------------------------------------------------
' Description:  <Type your Sub description here...>
'--------------------------------------------------------------------------------
' Author:       Sam Chen, CIT 2011/10/20
'--------------------------------------------------------------------------------
' Parameters:
'................................................................................
' ARGUMENTS
'   oLogCtrl            (I) [Optional] Valid reference to a Object object
'   Argument2           (I) <Description goes here...>
'   Argument3           (O) <Description goes here...>
'
' NON-LOCAL ARGS
'   NonLoc1         (I) <Description goes here...>
'   NonLoc2         (I) <Description goes here...>
'
'--------------------------------------------------------------------------------
' Revision History:
'................................................................................
' [REV 01] <AuthorName>, <CompanyName> <YYYY/MM/DD>
' 1) <Description goes here...>
'    <Line 2...>
'
' [REV 02] <AuthorName>, <CompanyName> <YYYY/MM/DD>
' 1) <Description goes here...>
'    <Line 2...>
'================================================================================
Private Sub GetProdSpecRecipe(ByVal sLotID As String, ByVal sIPN As String, ByVal sStage As String, ByVal sPath As String _
                              , ByVal sProdGroup As String, ByVal sStepID As String, ByVal sEqType2 As String, ByVal sSubsystem As String _
                              , ByRef sPgName As String, ByRef sPgId As String, sPgMode As String _
                              , ByRef sTemp As String, ByRef sProbecard As String, ByRef sWsDeviceFile As String _
                              , ByRef sSpecify As String, ByRef sSpecifyEqID As String, ByRef sStopTicNo As String _
                              , ByRef dProcTime As Double, ByRef sProcUnit As String, ByRef sSiteDie As String)
On Error GoTo ExitHandler:
Dim sProcID As String
Dim typErrInfo As tErrInfo
Dim colRaws As Collection

Dim sSQL As String
Dim colRS As Collection
Dim iIndex As Integer

Dim sProdGroupKey As String
Dim sProdCode As String
 
Dim sGrade As String
Dim sPGMTECNNo As String
Dim sGetPgm As String
Dim sGetPgID As String
Dim sPGMSource As String
Dim sTempTecnNo As String
Dim sGetTemp As String
Dim sTempSource As String
Dim sOverTime As String

Dim sTecnLevel As String
Dim sStepName As String

'----
' Init
'----
    sProcID = "GetProdSpecRecipe"
    Call LogProcIn(msMODULE_ID, sProcID, moAppLog)

'----
' Condition Checking
'----
    ' <Put your condition checking codes here>...
    
'----
' Action
'----
  
    sProdGroupKey = ""
    sProdCode = ""
    sGrade = ""
    sPGMTECNNo = ""
    sGetPgm = ""
    sGetPgID = ""
    sPGMSource = ""
    sTempTecnNo = ""
    sGetTemp = ""
    sTempSource = ""
    sOverTime = ""
    sTecnLevel = ""
    sSQL = "select A." & gsCAT_TIM_PRODGROUPKEY & ", a." & gsCAT_TIM_MASK_OPTION & ", a." & gsCAT_TIM_BE_OPTION & " ,a." & gsCAT_TIM_GRADE & " from " & gsCAT_TBL_IPN_MASTER & " a " & _
          " where a." & gsCAT_TIM_IPN & " = '" & sIPN & "' "
    Set colRS = moProRawSql.QueryDatabase(sSQL)
    If colRS.Count > 0 Then
        sProdGroupKey = colRS.Item(1).Item(gsCAT_TIM_PRODGROUPKEY)
        sGrade = colRS.Item(1).Item(gsCAT_TIM_GRADE)
        If sStage = "WS" Then
            sGrade = "C"
            sProdCode = Left(sIPN, 4) & colRS.Item(1).Item(gsCAT_TIM_MASK_OPTION)
        ElseIf sStage = "FT" Then
            sProdCode = Left(sIPN, 4) & colRS.Item(1).Item(gsCAT_TIM_BE_OPTION)
        End If
    End If
  
    sSQL = "   SELECT A." & gsCAT_PSES_STEP_NAME & ", A." & gsCAT_PSES_PG_NAME & ",A." & gsCAT_PSES_PROBECARD_TYPE & " " & _
              " ,A." & gsCAT_PSES_PG_ID & ",A." & gsCAT_PSES_PG_MODE & " " & _
              " ,A." & gsCAT_PSES_TEMPERATURE & ",A." & gsCAT_PSES_WS_DEVICE_FILE & " " & _
              " ,A." & gsCAT_PSES_SpecifyEq & ",A." & gsCAT_PSES_EqId & " " & _
              " ,A." & gsCAT_PSES_UPH & ",a." & gsCAT_PSES_STOPTICNO & " " & _
              " ,A." & gsCAT_PSES_PROC_TIME_UNIT & ",a." & gsCAT_PSES_PROCESS_TIME & " " & _
              " ,A." & gsCAT_PSES_SITE_DIE & "  " & _
             "     FROM " & gsCAT_TBL_PROD_STEP_EQ_SPEC & " A " & _
              "    WHERE A." & gsCAT_PSES_PROD_GROUP & " = '" & sProdGroup & "'" & _
              "  and A." & gsCAT_PSES_STEP_NO & " = '" & sStepID & "'" & _
              "  and A." & gsCAT_PSES_EQTYPE2 & " = '" & sEqType2 & "'" & _
              "  and A." & gsCAT_PSES_SUB_SYSTEM & " = '" & sSubsystem & "'" & _
              "  and A." & gsCAT_PSES_PATH & " = '" & sPath & "'" & _
              "  and A." & gsCAT_PSES_DELETE_FLAG & " = 'N'" & _
              "  and A." & gsCAT_PSES_DOC_STATUS & " = 'Active' "
  
    Set colRaws = moProRawSql.QueryDatabase(sSQL)
    If colRaws Is Nothing Then
        Call RaiseError(glERR_INVALIDOBJECT, _
                    FormatErrorText(gsETX_INVALIDOBJECT, "Collection"))
    End If
    
    If colRaws.Count > 0 Then
        sStepName = colRaws.Item(1).Item(gsCAT_PSES_STEP_NAME)
        sPgName = colRaws.Item(1).Item(gsCAT_PSES_PG_NAME)
        sPgId = colRaws.Item(1).Item(gsCAT_PSES_PG_ID)
        sPgMode = colRaws.Item(1).Item(gsCAT_PSES_PG_MODE)
        sTemp = colRaws.Item(1).Item(gsCAT_PSES_TEMPERATURE)
        sProbecard = colRaws.Item(1).Item(gsCAT_PSES_PROBECARD_TYPE)
        sWsDeviceFile = colRaws.Item(1).Item(gsCAT_PSES_WS_DEVICE_FILE)
        sSpecify = colRaws.Item(1).Item(gsCAT_PSES_SpecifyEq)
        sSpecifyEqID = colRaws.Item(1).Item(gsCAT_PSES_EqId)
        sStopTicNo = colRaws.Item(1).Item(gsCAT_PSES_STOPTICNO)
        dProcTime = CDbl(Val(colRaws.Item(1).Item(gsCAT_PSES_PROCESS_TIME)))
        sProcUnit = colRaws.Item(1).Item(gsCAT_PSES_PROC_TIME_UNIT)
        sSiteDie = colRaws.Item(1).Item(gsCAT_PSES_SITE_DIE)
        
        Call modTecn.GetTecnPgmRecipeAttr(moAppLog, moProRawSql, "", sLotID, sIPN, _
                                      sPath, sStepID, sStepName, _
                                      sEqType2, sProdGroupKey, sProdCode, sGrade, "Y", sPgId, sPgName, _
                                      sPGMTECNNo, sGetPgm, sGetPgID, sPGMSource, _
                                      sTempTecnNo, sGetTemp, sTempSource, sOverTime, sTecnLevel)
        If sGetPgm <> "" Then
            If sGetPgm <> "" Then
                sPgName = sGetPgm
                sPgId = sGetPgID
            End If
            If sGetTemp <> "" Then
                sTemp = sGetTemp
            End If
        End If
    Else
        sPgName = ""
        sPgId = ""
        sPgMode = ""
        sTemp = ""
        sProbecard = ""
        sWsDeviceFile = ""
        sSpecify = ""
        sSpecifyEqID = ""
        sStopTicNo = ""
        dProcTime = 0
        sProcUnit = ""
        sSiteDie = ""
    End If
            
'----
' Done
'----

ExitHandler:
    ' NOTE 1:
    ' MUST CALL GetErrInfo() here first before another action
    Call GetErrInfo(msMODULE_ID, sProcID, typErrInfo, Erl)
    Call LogProcOut(msMODULE_ID, sProcID, typErrInfo, moAppLog)
    ' <Your cleaning up codes goes here...>
ErrorHandler:
    If typErrInfo.lErrNumber Then
        ' NOTE 2:
        ' If you have custom handling of some Errors, please
        ' UN-REMARED the following Select Case block!
        ' Also, modify if neccessarily!!!
        '---- Start of Select Case Block ----
        Select Case typErrInfo.lErrNumber
            Case glERR_INVALIDOBJECT
                ' Retry code goes here...
            Case Else
                typErrInfo.sUserText = "Fail to execute application, please call IT support!!" & vbCrLf & _
                                        "程式執行失敗, 請洽IT人員處理"
            End Select
        '---- Start of Select Case Block ----
        On Error GoTo ExitHandler:
        Call HandleError(False, typErrInfo, , moAppLog, False)
        Call RestartMain
    End If
End Sub


'================================================================================
' Sub: GetLotRecipe()
'--------------------------------------------------------------------------------
' Description:  <Type your Sub description here...>
'--------------------------------------------------------------------------------
' Author:       Sam Chen, CIT 2020/05/13
'--------------------------------------------------------------------------------
' Parameters:
'................................................................................
' ARGUMENTS
'   oLogCtrl            (I) [Optional] Valid reference to a Object object
'   Argument2           (I) <Description goes here...>
'   Argument3           (O) <Description goes here...>
'
' NON-LOCAL ARGS
'   NonLoc1         (I) <Description goes here...>
'   NonLoc2         (I) <Description goes here...>
'
'--------------------------------------------------------------------------------
' Revision History:
'................................................................................
' [REV 01] <AuthorName>, <CompanyName> <YYYY/MM/DD>
' 1) <Description goes here...>
'    <Line 2...>
'
' [REV 02] <AuthorName>, <CompanyName> <YYYY/MM/DD>
' 1) <Description goes here...>
'    <Line 2...>
'================================================================================
Private Sub GetLotRecipe(ByVal sLotID As String, ByVal sIPN As String, ByVal sStage As String, ByVal sPath As String _
                              , ByVal sTecnLotID As String, ByVal sStepID As String, ByVal sEqType2 As String, ByVal sSubsystem As String _
                              , ByRef sPgName As String, ByRef sPgId As String, ByRef sPgMode As String _
                              , ByRef sTemp As String, ByRef sProbecard As String, ByRef sWsDeviceFile As String _
                              , ByRef sSpecify As String, ByRef sSpecifyEqID As String _
                              , ByRef dProcTime As Double, ByRef sProcUnit As String, ByRef sSiteDie As String)
On Error GoTo ExitHandler:
Dim sProcID As String
Dim typErrInfo As tErrInfo
Dim colRaws As Collection

Dim sSQL As String
Dim colRS As Collection
Dim iIndex As Integer

Dim sProdGroupKey As String
Dim sProdCode As String
 
Dim sGrade As String
Dim sPGMTECNNo As String
Dim sGetPgm As String
Dim sGetPgID As String
Dim sPGMSource As String
Dim sTempTecnNo As String
Dim sGetTemp As String
Dim sTempSource As String
Dim sOverTime As String

Dim sTecnLevel As String
Dim sStepName As String

'----
' Init
'----
    sProcID = "GetLotRecipe"
    Call LogProcIn(msMODULE_ID, sProcID, moAppLog)
'----
' Condition Checking
'----
    ' <Put your condition checking codes here>...
    
'----
' Action
'----
  
    sProdGroupKey = ""
    sProdCode = ""
    sGrade = ""
    sPGMTECNNo = ""
    sGetPgm = ""
    sGetPgID = ""
    sPGMSource = ""
    sTempTecnNo = ""
    sGetTemp = ""
    sTempSource = ""
    sOverTime = ""
    sTecnLevel = ""
    sSQL = "select A." & gsCAT_TIM_PRODGROUPKEY & ", a." & gsCAT_TIM_MASK_OPTION & ", a." & gsCAT_TIM_BE_OPTION & " ,a." & gsCAT_TIM_GRADE & " from " & gsCAT_TBL_IPN_MASTER & " a " & _
          " where a." & gsCAT_TIM_IPN & " = '" & sIPN & "' "
    Set colRS = moProRawSql.QueryDatabase(sSQL)
    If colRS.Count > 0 Then
        sProdGroupKey = colRS.Item(1).Item(gsCAT_TIM_PRODGROUPKEY)
        sGrade = colRS.Item(1).Item(gsCAT_TIM_GRADE)
        If sStage = "WS" Then
            sGrade = "C"
            sProdCode = Left(sIPN, 4) & colRS.Item(1).Item(gsCAT_TIM_MASK_OPTION)
        ElseIf sStage = "FT" Then
            sProdCode = Left(sIPN, 4) & colRS.Item(1).Item(gsCAT_TIM_BE_OPTION)
        End If
    End If
    
    sSQL = "   SELECT A." & gsCAT_TLSPES_PATH & ",A." & gsCAT_TLSPES_STEPNAME & " " & _
              " ,A." & gsCAT_TLSPES_PGNAME & ",A." & gsCAT_TLSPES_PROBECARDTYPE & " " & _
              " ,A." & gsCAT_TLSPES_PGID & ",A." & gsCAT_TLSPES_PGMODE & " " & _
              " ,A." & gsCAT_TLSPES_TEMPERATURE & ",A." & gsCAT_TLSPES_WSDEVICEFILE & " " & _
              " ,A." & gsCAT_TLSPES_SPECIFYEQ & ",A." & gsCAT_TLSPES_EQID & " " & _
              " ,A." & gsCAT_TLSPES_PROCESSTIME & ",A." & gsCAT_TLSPES_PROCTIMEUNIT & " " & _
              " ,A." & gsCAT_TLSPES_SITEDIE & " " & _
            "     FROM " & gsCAT_TBL_LOT_STEP_EQ_SPEC & " A " & _
              "    WHERE '" & sTecnLotID & "'  like   A." & gsCAT_TLSPES_TECNLOTID & "  " & _
              "  and A." & gsCAT_TLSPES_STEPNO & " = '" & sStepID & "'" & _
              "  and A." & gsCAT_TLSPES_EQTYPE2 & " = '" & sEqType2 & "'" & _
              "  and A." & gsCAT_TLSPES_PATH & " = '" & sPath & "'" & _
              "  and A." & gsCAT_TLSPES_SUBSYSTEM & " = '" & sSubsystem & "'" & _
              "  and A." & gsCAT_TLSPES_DELETEFLAG & " = 'N'"
              
    Set colRaws = moProRawSql.QueryDatabase(sSQL)
    If colRaws Is Nothing Then
        Call RaiseError(glERR_INVALIDOBJECT, _
                    FormatErrorText(gsETX_INVALIDOBJECT, "Collection"))
    End If
    
    If colRaws.Count > 0 Then
        sStepName = colRaws.Item(1).Item(gsCAT_TLSPES_STEPNAME)  'Add by Sam on 20171204 for Project TECN 自動化
        sPgName = colRaws.Item(1).Item(gsCAT_PSES_PG_NAME)
        sPgId = colRaws.Item(1).Item(gsCAT_TLSPES_PGID)
        sPgMode = colRaws.Item(1).Item(gsCAT_TLSPES_PGMODE)
        sTemp = colRaws.Item(1).Item(gsCAT_PSES_TEMPERATURE)
        sProbecard = colRaws.Item(1).Item(gsCAT_PSES_PROBECARD_TYPE)
        sWsDeviceFile = colRaws.Item(1).Item(gsCAT_PSES_WS_DEVICE_FILE)
        sSpecify = colRaws.Item(1).Item(gsCAT_PSES_SpecifyEq)
        sSpecifyEqID = colRaws.Item(1).Item(gsCAT_PSES_EqId)
        dProcTime = CDbl(Val(colRaws.Item(1).Item(gsCAT_TLSPES_PROCESSTIME)))
        sProcUnit = colRaws.Item(1).Item(gsCAT_TLSPES_PROCTIMEUNIT)
        sSiteDie = colRaws.Item(1).Item(gsCAT_TLSPES_SITEDIE)
                
        Call modTecn.GetTecnPgmRecipeAttr(moAppLog, moProRawSql, "", sLotID, "", _
                                      sPath, sStepID, sStepName, _
                                      sEqType2, "", "", sGrade, "Y", sPgId, sPgName, _
                                      sPGMTECNNo, sGetPgm, sGetPgID, sPGMSource, _
                                      sTempTecnNo, sGetTemp, sTempSource, sOverTime, sTecnLevel)
        If sGetPgm <> "" Then
            If sGetPgm <> "" Then
                sPgName = sGetPgm
                sPgId = sGetPgID
            End If
            If sGetTemp <> "" Then
                sTemp = sGetTemp
            End If
        End If
        
    Else
        sPgName = ""
        sPgId = ""
        sPgMode = ""
        sTemp = ""
        sProbecard = ""
        sWsDeviceFile = ""
        sSpecify = ""
        sSpecifyEqID = ""
        dProcTime = 0
        sProcUnit = ""
        sSiteDie = ""
    End If
            
'----
' Done
'----

ExitHandler:
    ' NOTE 1:
    ' MUST CALL GetErrInfo() here first before another action
    Call GetErrInfo(msMODULE_ID, sProcID, typErrInfo, Erl)
    Call LogProcOut(msMODULE_ID, sProcID, typErrInfo, moAppLog)
    ' <Your cleaning up codes goes here...>
ErrorHandler:
    If typErrInfo.lErrNumber Then
        ' NOTE 2:
        ' If you have custom handling of some Errors, please
        ' UN-REMARED the following Select Case block!
        ' Also, modify if neccessarily!!!
        '---- Start of Select Case Block ----
        Select Case typErrInfo.lErrNumber
            Case glERR_INVALIDOBJECT
                ' Retry code goes here...
            Case Else
                typErrInfo.sUserText = "Fail to execute application, please call IT support!!" & vbCrLf & _
                                        "程式執行失敗, 請洽IT人員處理"
            End Select
        '---- Start of Select Case Block ----
        On Error GoTo ExitHandler:
        Call HandleError(False, typErrInfo, , moAppLog, False)
        Call RestartMain
    End If
End Sub


'================================================================================
' Function: CheckLotRecipe()
'--------------------------------------------------------------------------------
' Description:  <Type your function description here...>
'--------------------------------------------------------------------------------
' Author:       Sam Chen, CIT 2020/05/13
'--------------------------------------------------------------------------------
' Parameters:
'................................................................................
' ARGUMENTS
'   oLogCtrl            (I) [Optional] Valid reference to a clsLogTraceMsg object
'   Argument2           (I) <Description goes here...>
'   Argument3           (O) <Description goes here...>
'
' NON-LOCAL ARGS
'   NonLoc1         (I) <Description goes here...>
'   NonLoc2         (I) <Description goes here...>
'
' RETURN TYPE
'   String          (R) True/False
'
'--------------------------------------------------------------------------------
' Revision History:
'................................................................................
' [REV 01] < Tony >, < MXIC > < 2009/09/01>
' 1) <Description goes here...>
'    1.Modify Sub to Function.
'
' [REV 02] <AuthorName>, <CompanyName> <YYYY/MM/DD>
' 1) <Description goes here...>
'    <Line 2...>
'
'================================================================================
Private Function CheckLotRecipe(ByVal sEqID As String, ByVal sProbecardType As String, ByVal sWsDeviceFile As String, _
                                      ByVal sTemperature As String) As String
On Error GoTo ExitHandler:
Dim sProcID As String
Dim typErrInfo As tErrInfo

'----
' Init
'----
    sProcID = "CheckLotRecipe"
    Call LogProcIn(msMODULE_ID, sProcID, moAppLog) '"Entering Function...", moAppLog, glLOG_PROC, msMODULE_ID, sProcID)
    
    CheckLotRecipe = ""
'----
' Condition Checking
'----
    ' <Put your condition checking codes here>...
    
'----
' Action
'----
    ' <Put your Action codes here>...
    Dim sSQL                As String
    Dim colRS               As Collection
    Dim vLotID              As Variant
    Dim sCurTemperature     As String
    Dim sCurProbeCardType   As String
    Dim sCurWsDeviceFile    As String
    Dim sMsg                As String
    Dim sLength             As Integer
    Dim moEquipment         As FwEquipment
        
    
        sSQL = "Select a.VALDATA  as EqCurTemp From FWEQPCURRENTSTATE_PN2M a, FWEQPCURRENTSTATE b where "
        sSQL = sSQL & "b.EQUIPMENTNAME='" & sEqID & "' and b.SYSid=a.FROMID and  a.KEYDATA='CurTemperature'"
        
        Set colRS = moProRawSql.QueryDatabase(sSQL)
        If colRS.Count > 0 Then
            sCurTemperature = colRS.Item(1).Item("EqCurTemp")
        Else
            sCurTemperature = ""
        End If
        
        sSQL = "Select ACCNAME as PROBECARDTYPE From TBL_ACC_BASIC where testerid='" & sEqID & "'"
        Set colRS = moProRawSql.QueryDatabase(sSQL)
        If colRS.Count > 0 Then
            sCurProbeCardType = colRS.Item(1).Item("ProbeCardType")
        Else
            sCurProbeCardType = ""
        End If
        
        sSQL = "select WsDeviceFile from tbl_eq_info where eqid='" & sEqID & "'"
        Set colRS = moProRawSql.QueryDatabase(sSQL)
        If colRS.Count > 0 Then
            sCurWsDeviceFile = colRS.Item(1).Item("WsDeviceFile")
        Else
            sCurWsDeviceFile = ""
        End If
        
        If sCurTemperature <> sTemperature Or sCurProbeCardType <> sProbecardType Or sCurWsDeviceFile <> sWsDeviceFile Or sCurProbeCardType = "" Then
            sMsg = "此派工產品Recipe與現行機台不符，請重新執行架機。" & vbCrLf & _
                    "The Recipe of dispatch lot was defferent with current EQ, Pls resetup." & vbCrLf
            
            sMsg = sMsg & "==========  Current EQ Recipe" & "             " & "Dispatch Recipe" & vbCrLf
            
            If sCurTemperature <> sTemperature Then
                sLength = Len(sCurTemperature)
                sMsg = sMsg & "TEMP        " & sCurTemperature & Space(IIf(30 - sLength > 1, 30 - sLength, 1)) & sTemperature & vbCrLf 'Modified by Samson fix Error 5 20261216
            End If
            
            If sCurProbeCardType <> sProbecardType Or sCurProbeCardType = "" Then
                sLength = Len(sCurProbeCardType)
                sMsg = sMsg & "PCD         " & sCurProbeCardType & Space(IIf(30 - sLength > 1, 30 - sLength, 1)) & sProbecardType & vbCrLf 'Modified by Samson fix Error 5 20261216
            End If
            
            If sCurWsDeviceFile <> sWsDeviceFile Then
                sLength = Len(sCurWsDeviceFile)
                sMsg = sMsg & "DeviceFile  " & sCurWsDeviceFile & Space(IIf(30 - sLength > 1, 30 - sLength, 1)) & sWsDeviceFile & vbCrLf 'Modified by Samson fix Error 5 20261216
            End If
        End If
        
        CheckLotRecipe = sMsg
'----
' Done
'----

ExitHandler:
    ' NOTE 1:
    ' MUST CALL GetErrInfo() here first before another action
    Call GetErrInfo(msMODULE_ID, sProcID, typErrInfo, Erl)
    Call LogProcOut(msMODULE_ID, sProcID, typErrInfo, moAppLog)
    ' <Your cleaning up codes goes here...>
ErrorHandler:
    If typErrInfo.lErrNumber Then
        ' NOTE 2:
        ' If you have custom handling of some Errors, please
        ' UN-REMARED the following Select Case block!
        ' Also, modify if neccessarily!!!
        '---- Start of Select Case Block ----
        Select Case typErrInfo.lErrNumber
            Case glERR_INVALIDOBJECT
                ' Retry code goes here...
            Case Else
                typErrInfo.sUserText = "Fail to execute application, please call IT support!!" & vbCrLf & _
                                        "程式執行失敗, 請洽IT人員處理"
            End Select
        '---- Start of Select Case Block ----
        On Error GoTo ExitHandler:
        Call HandleError(False, typErrInfo, , moAppLog, False)
        CheckLotRecipe = True
        Call RestartMain
    End If
End Function


'================================================================================
' Function: CheckStopTest()
'--------------------------------------------------------------------------------
' Description:  <Type your Sub description here...>
'--------------------------------------------------------------------------------
' Author:       Sam Chen , CIT 2017/06/19
'--------------------------------------------------------------------------------
' Parameters:
'................................................................................
' ARGUMENTS
'   oLogCtrl            (I) [Optional] Valid reference to a Object object
'   Argument2           (I) <Description goes here...>
'   Argument3           (O) <Description goes here...>
'
' NON-LOCAL ARGS
'   NonLoc1         (I) <Description goes here...>
'   NonLoc2         (I) <Description goes here...>
'
'--------------------------------------------------------------------------------
' Revision History:
'................................................................................
' [REV 01]
' 1)
'
'================================================================================
Public Function CheckStopTest(ByVal sLotID As String, ByVal sEqID As String) As String
On Error GoTo ExitHandler:
Dim sProcID         As String
Dim typErrInfo      As tErrInfo
Dim sSQL            As String
Dim colRS    As Collection
    
Dim oLot As FwLot
Dim oEqp As FwEquipment
Dim sEqType2 As String
Dim sStage As String
Dim sIPN As String

Dim sAssignProbecardType As String
Dim sAssignSubSystem As String
Dim sTecnLotID As String
Dim sPath As String
Dim sStepID As String
Dim sStepName As String
Dim sProdGroup As String
Dim sStopTicNo As String
Dim sStopTestNoList As String

Dim sSpecifyEQ As String
Dim sSpecifyEqIds As String

Dim sCheckPGID As String
Dim sCheckPGName As String
Dim sCheckPgMode As String
Dim sCheckProbeCardType As String
Dim sCheckTemperature As String
Dim sCheckWsDeviceFile As String

Dim dProcTime As Double
Dim sProcUnit As String
Dim dUph As Double
Dim sSiteDie As String

Dim sSpecialLotID As String
Dim sErunTicNO As String
Dim sFollowProd As String

'----
' Init
'----
    sProcID = "CheckStopTest"
    Call LogProcIn(msMODULE_ID, sProcID, moAppLog)
         
    Set oEqp = FwuRetrieveEqp(moFwMDL, sEqID)
    sEqType2 = oEqp.CustomAttributes(gsEQP_CUSTOMATTR_EQ_TYPE2)
    
    'msLotID->sLotID, Modify by Weilun on 20201222 for ReqNo. BE#202000478
    sSQL = "select a." & gsCAT_TLATT_IPN & " ,a." & gsCAT_TLATT_STAGE & " , b." & gsCAT_TLI_ERUNTICNO & " " & _
           " ,a." & gsCAT_TLATT_STEPID & " , a." & gsCAT_TLATT_STEPNAME & " , a." & gsCAT_TLATT_ROUTE & " " & _
           " ,b." & gsCAT_TLI_ASSIGNPROBECARD & " , b." & gsCAT_TLI_ASSIGNSUBSYSTEM & " " & _
           " ,b." & gsCAT_TLI_TECN_LOT_ID & " , a." & gsCAT_TLATT_PRODGROUP & "  " & _
           " from " & gsCAT_TBL_LOT_ATTRIBUTE & " a , " & gsCAT_TBL_LOT_INFO & " b " & _
           " where a." & gsCAT_TLATT_LOTID & " = b." & gsCAT_TLI_LOT_ID & " " & _
           " and a." & gsCAT_TLATT_LOTID & " = '" & sLotID & "' "
    Set colRS = moProRawSql.QueryDatabase(sSQL)
    If colRS.Count > 0 Then
        sIPN = colRS.Item(1).Item(gsCAT_TLATT_IPN)
        sStage = colRS.Item(1).Item(gsCAT_TLATT_STAGE)
        sStepID = colRS.Item(1).Item(gsCAT_TLATT_STEPID)
        sStepName = colRS.Item(1).Item(gsCAT_TLATT_STEPNAME)
        sProdGroup = colRS.Item(1).Item(gsCAT_TLATT_PRODGROUP)
        sPath = colRS.Item(1).Item(gsCAT_TLATT_ROUTE)
        sErunTicNO = colRS.Item(1).Item(gsCAT_TLI_ERUNTICNO)
        sTecnLotID = colRS.Item(1).Item(gsCAT_TLI_TECN_LOT_ID)
        sAssignProbecardType = colRS.Item(1).Item(gsCAT_TLI_ASSIGNPROBECARD)
        sAssignSubSystem = colRS.Item(1).Item(gsCAT_TLI_ASSIGNSUBSYSTEM)
    End If
    
    'msLotID->sLotID, Modify by Weilun on 20201222 for ReqNo. BE#202000478
    sSQL = "select a." & gsCAT_TER_FOLLOW_PRODUCT & " " & _
           " from " & gsCAT_TBL_ERUN_REQ & " a " & _
           " where a." & gsCAT_TER_TICKET_NO & " = '" & sErunTicNO & "' " & _
           " and a." & gsCAT_TER_LOT_ID & " = '" & sLotID & "' " & _
           " and a." & gsCAT_TER_DELETE_FLAG & " = 'N' " & _
           " and a." & gsCAT_TER_STAGE & " = '" & sStage & "' "
    Set colRS = moProRawSql.QueryDatabase(sSQL)
    If colRS.Count > 0 Then
        sFollowProd = colRS.Item(1).Item(gsCAT_TER_FOLLOW_PRODUCT)
    End If
    
    If sFollowProd = "N" Then
        Call GetErunRecipe(sErunTicNO, sStepID, sEqType2 _
                           , sCheckPGName, sCheckPGID, sCheckPgMode, sCheckTemperature _
                           , sCheckProbeCardType, sCheckWsDeviceFile, dProcTime, sProcUnit, sSpecialLotID, sAssignSubSystem)
        
    ElseIf sTecnLotID <> "" Then
        Call GetLotRecipe(sLotID, sIPN, sStage, sPath, sTecnLotID, sStepID, sEqType2, sAssignSubSystem _
                           , sCheckPGName, sCheckPGID, sCheckPgMode _
                           , sCheckTemperature, sCheckProbeCardType, sCheckWsDeviceFile _
                           , sSpecifyEQ, sSpecifyEqIds, dProcTime, sProcUnit, sSiteDie)
    
    Else
        Call GetProdSpecRecipe(sLotID, sIPN, sStage, sPath, sProdGroup, sStepID, sEqType2, sAssignSubSystem _
                           , sCheckPGName, sCheckPGID, sCheckPgMode _
                           , sCheckTemperature, sCheckProbeCardType, sCheckWsDeviceFile _
                           , sSpecifyEQ, sSpecifyEqIds, sStopTicNo, dProcTime, sProcUnit, sSiteDie)
    End If
                                    
'----
' Condition Checking
'----
    ' <Put your condition checking codes here>...

'----
' Action
'----
 
    CheckStopTest = ""
    
    If NotStopTest(sLotID, sIPN, sProdGroup, gsCAT_STOP_TEST_ALL, True, _
                    sStepName, sEqID, sEqType2, sCheckProbeCardType, sStopTicNo, _
                    sSpecifyEQ, sSpecifyEqIds, sErunTicNO, sCheckPGID, sCheckPGName, sCheckPgMode, _
                    sCheckTemperature, moFwWIP, moAppLog, moProRawSql, sStopTestNoList, _
                    sAssignSubSystem, sCheckWsDeviceFile) = False Then
        If sStopTestNoList <> "" Then
            CheckStopTest = "停測中，停測單號：" & sStopTestNoList & vbNewLine & "Stop Test !!，TicNo: " & sStopTestNoList
        Else
            CheckStopTest = "停測中，請確認Prod Spec / Lot Spec." & vbNewLine & "Stop Test !!，Please Check Prod Spec / Lot Spec."
        End If
    End If
 
                    
'----
' Done
'----

ExitHandler:
    ' NOTE 1:
    ' MUST CALL GetErrInfo() here first before another action
    Call GetErrInfo(msMODULE_ID, sProcID, typErrInfo, Erl)
    Call LogProcOut(msMODULE_ID, sProcID, typErrInfo, moAppLog)
    ' <Your cleaning up codes goes here...>
ErrorHandler:
    If typErrInfo.lErrNumber Then
        ' NOTE 2:
        ' If you have custom handling of some Errors, please
        ' UN-REMARED the following Select Case block!
        ' Also, modify if neccessarily!!!
        '---- Start of Select Case Block ----
        Select Case typErrInfo.lErrNumber
            Case glERR_INVALIDOBJECT
                ' Retry code goes here...
            Case Else
                typErrInfo.sUserText = "Fail to execute application, please call IT support!!" & vbCrLf & _
                                        "程式執行失敗, 請洽IT人員處理"
            End Select
        '---- Start of Select Case Block ----
        On Error GoTo ExitHandler:
        Call HandleError(False, typErrInfo, , moAppLog, False)
        Call RestartMain
    End If

End Function


'================================================================================
' Function: GetRecipeInfo()
'--------------------------------------------------------------------------------
' Description:  <Type your function description here...>
'--------------------------------------------------------------------------------
' Author:       Tony , 2009-08-31
'--------------------------------------------------------------------------------
' Parameters:
'================================================================================
Private Sub GetRecipeInfo(ByVal sLotID As String, ByVal sErunTickNo As String, ByVal sIPN As String, _
                          ByRef sCheckSum As String, ByRef sPkgType As String, ByRef sSpeed As String, ByRef sCode As String, ByRef sProdGroup As String, _
                          Optional ByRef sBizType As String)
On Error GoTo ExitHandler:
Dim sProcID         As String
Dim typErrInfo      As tErrInfo
Dim sSQL            As String
Dim sTable          As String
Dim sColumn         As String
Dim sWhere          As String
Dim colRaws         As Collection
Dim oRaws           As FwStrings
'Added by Jack on 2016/08/30 for JC201600173 <Start>
Dim sCriteiraString   As String
Dim sCriteiraData     As String
'Added by Jack on 2016/08/30 for JC201600173 <End>

'----
' Init
'----
    sProcID = "GetRecipeInfo"
    Call LogProcIn(msMODULE_ID, sProcID, moAppLog)
'----
' Condition Checking
'----
    ' <Put your condition checking codes here>...
    
    
'----
' Action
'----
    
    '*****
    'Get Recipe data.
    '*****
    sTable = modConstCAT.gsCAT_TBL_ERUN_REQ
            
    sColumn = modConstCAT.gsCAT_TER_SPEED & "," & modConstCAT.gsCAT_TER_CODE & "," & modConstCAT.gsCAT_TER_CHECKSUM
    
    sWhere = modConstCAT.gsCAT_TER_LOT_ID & "='" & Trim$(sLotID) & "' and " & _
             modConstCAT.gsCAT_TER_TICKET_NO & "='" & Trim$(sErunTickNo) & "' and " & _
             modConstCAT.gsCAT_TER_DELETE_FLAG & "='N'"
                        
    Set colRaws = SelectRawSqlTxn(moAppLog, moFwWIP, moFwWF, moCwMbx, "CAT", sTable, sColumn, sWhere)
    
    If colRaws Is Nothing Then GoTo ExitHandler
    
    If colRaws.Count <> 0 Then
        For Each oRaws In colRaws
            sCheckSum = oRaws.Item(modConstCAT.gsCAT_TER_CHECKSUM)
            sCode = oRaws.Item(modConstCAT.gsCAT_TER_CODE)
            sSpeed = oRaws.Item(modConstCAT.gsCAT_TER_SPEED)
        Next oRaws
    End If
    
    '*****
    'Get IPN data.
    '*****
    sTable = modConstCAT.gsCAT_TBL_IPN_MASTER & " a, " & gsCAT_TBL_PROD_BODY & " b "
    
    sColumn = modConstCAT.gsCAT_TIM_PACKAGE_NAME & "," & _
              modConstCAT.gsCAT_TIM_PROD_GROUP & "," & _
              modConstCAT.gsCAT_TIM_BIZTYPE & "," & _
              "a." & modConstCAT.gsCAT_TIM_PRODBODY & "," & _
              modConstCAT.gsCAT_TIM_PACKAGE_CODE & "," & _
              gsCAT_TPB_SBU_LINE
    
    sWhere = modConstCAT.gsCAT_TIM_IPN & "='" & Trim$(sIPN) & "' and " & _
             "a." & modConstCAT.gsCAT_TIM_DELETE_FLAG & "='N'" & " and " & _
             "a." & modConstCAT.gsCAT_TIM_PRODBODY & "=" & "b." & modConstCAT.gsCAT_TPB_PROD_BODY & "(+)"
                        
    Set colRaws = SelectRawSqlTxn(moAppLog, moFwWIP, moFwWF, moCwMbx, "CAT", sTable, sColumn, sWhere)
    
    If colRaws Is Nothing Then GoTo ExitHandler

    If colRaws.Count <> 0 Then
        For Each oRaws In colRaws
             sPkgType = Trim$(CStr(oRaws.Item(modConstCAT.gsCAT_TIM_PACKAGE_NAME)))
             sProdGroup = Trim$(CStr(oRaws.Item(modConstCAT.gsCAT_TIM_PROD_GROUP)))
            sCriteiraString = "" '此處只有列印, 不需傳入.
            sBizType = GetProdType(Trim(sIPN), sCriteiraString, sCriteiraData, moAppLog, moProRawSql)
        Next oRaws
    End If
    
'----
' Done
'----

ExitHandler:
    ' NOTE 1:
    ' MUST CALL GetErrInfo() here first before another action
    Call GetErrInfo(msMODULE_ID, sProcID, typErrInfo, Erl)
    Call LogProcOut(msMODULE_ID, sProcID, typErrInfo, moAppLog)
    ' <Your cleaning up codes goes here...>
ErrorHandler:
    If typErrInfo.lErrNumber Then
        ' NOTE 2:
        ' If you have custom handling of some Errors, please
        ' UN-REMARED the following Select Case block!
        ' Also, modify if neccessarily!!!
        '---- Start of Select Case Block ----
        Select Case typErrInfo.lErrNumber
            Case glERR_INVALIDOBJECT
                ' Retry code goes here...
            Case Else
                typErrInfo.sUserText = "Fail to execute application, please call IT support!!" & vbCrLf & _
                                        "程式執行失敗, 請洽IT人員處理"
            End Select
        '---- Start of Select Case Block ----
        On Error GoTo ExitHandler:
        Call HandleError(False, typErrInfo, , moAppLog, False)
        Call RestartMain
    End If
    
End Sub


'================================================================================
' sub: GetIPNInfo()
'--------------------------------------------------------------------------------
' Description:  <Type your sub description here...>
'--------------------------------------------------------------------------------
' Author:       Ivan, CIT 2002-03-20
'--------------------------------------------------------------------------------
' Parameters:
'................................................................................
' ARGUMENTS
'   moapplog            (I) [Optional] Valid reference to a Object object
'   Argument2           (I) <Description goes here...>
'   Argument3           (O) <Description goes here...>
'
' NON-LOCAL ARGS
'   NonLoc1         (I) <Description goes here...>
'   NonLoc2         (I) <Description goes here...>
'
'--------------------------------------------------------------------------------
' Revision History:
'................................................................................
' [REV 01] <AuthorName>, <CompanyName> <YYYY/MM/DD>
' 1) <Description goes here...>
'    <Line 2...>
'
' [REV 02] <AuthorName>, <CompanyName> <YYYY/MM/DD>
' 1) <Description goes here...>
'    <Line 2...>
'================================================================================
Private Sub GetIPNInfo(ByVal sIPN As String, ByRef sCheckSum As String, _
                        ByRef sPkgType As String, ByRef sSpeed As String, _
                        ByRef sCode As String, ByRef sProdGroup As String, _
                        Optional ByRef sBizType As String)
On Error GoTo ExitHandler:
Dim sProcID As String
Dim typErrInfo As tErrInfo
Dim colRaws As Collection
Dim oRaws As FwStrings
Dim sTable As String
Dim sColumn As String
Dim sWhere As String
Dim sCriteiraString   As String
Dim sCriteiraData     As String

'----
' Init
'----
    sProcID = "GetIPNInfo"
    Call LogProcIn(msMODULE_ID, sProcID, moAppLog)

'----
' Condition Checking
'----
    ' <Put your condition checking codes here>...

'----
' Action
'----
      
    sTable = modConstCAT.gsCAT_TBL_IPN_MASTER & " a, " & gsCAT_TBL_PROD_BODY & " b "
    
    sColumn = modConstCAT.gsCAT_TIM_CHECKSUM & "," & _
              modConstCAT.gsCAT_TIM_PACKAGE_NAME & "," & _
              modConstCAT.gsCAT_TIM_SPEED & "," & _
              modConstCAT.gsCAT_TIM_CODE & "," & _
              modConstCAT.gsCAT_TIM_PROD_GROUP & "," & _
              modConstCAT.gsCAT_TIM_BIZTYPE & "," & _
              "a." & modConstCAT.gsCAT_TIM_PRODBODY & "," & _
              modConstCAT.gsCAT_TIM_PACKAGE_CODE & "," & _
              gsCAT_TPB_SBU_LINE
    
    sWhere = modConstCAT.gsCAT_TIM_IPN & "='" & Trim$(sIPN) & "' and " & _
             "a." & modConstCAT.gsCAT_TIM_DELETE_FLAG & "='N'" & " and " & _
             "a." & modConstCAT.gsCAT_TIM_PRODBODY & "=" & "b." & modConstCAT.gsCAT_TPB_PROD_BODY & "(+)"
                        
    Set colRaws = SelectRawSqlTxn(moAppLog, moFwWIP, moFwWF, moCwMbx, "CAT", sTable, sColumn, sWhere)
    If colRaws Is Nothing Then
        Call RaiseError(glERR_INVALIDOBJECT, _
                    FormatErrorText(gsETX_INVALIDOBJECT, "Collection"))
    End If

    If colRaws.Count <> 0 Then
        For Each oRaws In colRaws
             sCheckSum = Trim$(CStr(oRaws.Item(modConstCAT.gsCAT_TIM_CHECKSUM)))
             sPkgType = Trim$(CStr(oRaws.Item(modConstCAT.gsCAT_TIM_PACKAGE_NAME)))
             sSpeed = Trim$(CStr(oRaws.Item(modConstCAT.gsCAT_TIM_SPEED)))
             sCode = Trim$(CStr(oRaws.Item(modConstCAT.gsCAT_TIM_CODE)))
             sProdGroup = Trim$(CStr(oRaws.Item(modConstCAT.gsCAT_TIM_PROD_GROUP)))
             
            sBizType = ""
            sCriteiraString = "" '此處只有列印, 不需傳入.
            sBizType = GetProdType(Trim(sIPN), sCriteiraString, sCriteiraData, moAppLog, moProRawSql)
        Next oRaws
    End If
    
    
'----
' Done
'----

ExitHandler:
    ' NOTE 1:
    ' MUST CALL GetErrInfo() here first before another action
    Call GetErrInfo(msMODULE_ID, sProcID, typErrInfo, Erl)
    Call LogProcOut(msMODULE_ID, sProcID, typErrInfo, moAppLog)
    ' <Your cleaning up codes goes here...>
ErrorHandler:
    If typErrInfo.lErrNumber Then
        ' NOTE 2:
        ' If you have custom handling of some Errors, please
        ' UN-REMARED the following Select Case block!
        ' Also, modify if neccessarily!!!
        '---- Start of Select Case Block ----
        Select Case typErrInfo.lErrNumber
            Case glERR_INVALIDOBJECT
                ' Retry code goes here...
            Case Else
                typErrInfo.sUserText = "Fail to execute application, please call IT support!!" & vbCrLf & _
                                        "程式執行失敗, 請洽IT人員處理"
            End Select
        '---- Start of Select Case Block ----
        On Error GoTo ExitHandler:
        Call HandleError(False, typErrInfo, , moAppLog, False)
        Call RestartMain
    End If
End Sub

'================================================================================
' Function: GetEqInfoForLoabProgram()
'--------------------------------------------------------------------------------
' Description:  <Type your function description here...>
'--------------------------------------------------------------------------------
' Author:       Jack, MXIC 2009-11-25
'--------------------------------------------------------------------------------
' Parameters:
'................................................................................
' ARGUMENTS
'   oLogCtrl            (I) [Optional] Valid reference to a clsLogTraceMsg object
'   Argument2           (I) <Description goes here...>
'   Argument3           (O) <Description goes here...>
'
' NON-LOCAL ARGS
'   NonLoc1         (I) <Description goes here...>
'   NonLoc2         (I) <Description goes here...>
'
' RETURN TYPE
'   Boolean         (R) True/False
'
'--------------------------------------------------------------------------------
' Revision History:
'................................................................................
' [REV 01] <AuthorName>, <CompanyName> <YYYY/MM/DD>
' 1) <Description goes here...>
'    <Line 2...>
'
' [REV 02] <AuthorName>, <CompanyName> <YYYY/MM/DD>
' 1) <Description goes here...>
'    <Line 2...>
'================================================================================
Private Function GetEqInfoForLoabProgram(ByVal sEqID As String, ByRef sSubsystem As String, _
                                         ByRef sAccessoryNo As String) As Boolean
On Error GoTo ExitHandler:
Dim sProcID As String
Dim typErrInfo As tErrInfo
Dim sSubSys1   As String
Dim sSubSys2   As String
Dim iIndex      As Integer
Dim sAccNo1     As String
Dim sAccNo2     As String
Dim sAccNo      As String
Dim sMsg         As String
Dim lErrCode     As Long
Dim sErrMsg      As String

Dim oEquipment As FwEquipment
Dim oUser      As FwUser
Dim vChk       As Variant
Dim vAccNo     As Variant
Dim lRow       As Long

Dim colRaws As Collection
Dim oRaws As FwStrings
Dim sTable As String
Dim sColumn As String
Dim sWhere As String

'----
' Init
'----
    sProcID = "GetEqInfoForLoabProgram"
    Call LogProcIn(msMODULE_ID, sProcID, moAppLog) '"Entering Function...", moAppLog, glLOG_PROC, msMODULE_ID, sProcID)
    GetEqInfoForLoabProgram = True
    sSubsystem = ""
    sAccessoryNo = ""
'----
' Condition Checking
'----
    ' <Put your condition checking codes here>...

'----
' Action
'----
        '-----
        'Get Equipment Id
        '-----
        If Len(Trim(sEqID)) = 0 Then
            sEqID = Space(1)
        Else
            sEqID = Trim(sEqID)
        End If
        '-----
        
        'Get Equipment
        Set oEquipment = moFwMDL.EquipmentById(sEqID)
        
        If oEquipment Is Nothing Then
            GoTo ExitHandler
        End If
        
        '-----
        'Get Subsystem1
        '-----
        sSubSys1 = oEquipment.CustomAttributes(gsEQP_CUSTOMATTR_SUBSYS1)
        If Len(Trim(sSubSys1)) = 0 Then
            sSubSys1 = Space(1)
        End If
        '-----
        
        '-----
        'Get Subsystem2
        '-----
        sSubSys2 = oEquipment.CustomAttributes(gsEQP_CUSTOMATTR_SUBSYS2)
        If Len(Trim(sSubSys2)) = 0 Then
            sSubSys2 = Space(1)
        End If
        '-----
        
        '-----
        'Get Accessory No
        '-----
         
        sTable = modConstCAT.gsCAT_TBL_EQ_INFO
        
        sColumn = modConstCAT.gsCAT_TEI_PROBECARD_ID
        
        sWhere = modConstCAT.gsCAT_TEI_EQ_ID & "='" & Trim(sEqID) & "' "
                            
        Set colRaws = SelectRawSqlTxn(moAppLog, moFwWIP, moFwWF, moCwMbx, "CAT", sTable, sColumn, sWhere)
        If colRaws Is Nothing Then
            Call RaiseError(glERR_INVALIDOBJECT, _
                        FormatErrorText(gsETX_INVALIDOBJECT, "Collection"))
        End If
        If colRaws.Count <> 0 Then
            For Each oRaws In colRaws
              sAccNo = oRaws.Item(modConstCAT.gsCAT_TEI_PROBECARD_ID)
            Next oRaws
            If Right(sAccNo, 1) = "," Then sAccNo = sAccNo & Space(1)
        Else
            sAccNo = Space(1) & ", "
        End If
      
        '-----
        
        sSubsystem = sSubSys1 & "," & sSubSys2
        sAccessoryNo = sAccNo & "; , ; , ; , ;"
        '因為 WS 只有 ProbeCardID, 沒有LoadBoardType, ContactBoardType, KitType.
        
    '*********
'----
' Done
'----

ExitHandler:
    ' NOTE 1:
    ' MUST CALL GetErrInfo() here first before another action
    Call GetErrInfo(msMODULE_ID, sProcID, typErrInfo, Erl)
    Call LogProcOut(msMODULE_ID, sProcID, typErrInfo, moAppLog)
    ' <Your cleaning up codes goes here...>
ErrorHandler:
    If typErrInfo.lErrNumber Then
        ' NOTE 2:
        ' If you have custom handling of some Errors, please
        ' UN-REMARED the following Select Case block!
        ' Also, modify if neccessarily!!!
        '---- Start of Select Case Block ----
        Select Case typErrInfo.lErrNumber
            Case glERR_INVALIDOBJECT
                ' Retry code goes here...
            Case Else
                typErrInfo.sUserText = "Fail to execute application, please call IT support!!" & vbCrLf & _
                                        "程式執行失敗, 請洽IT人員處理"
            End Select
        '---- Start of Select Case Block ----
        On Error GoTo ExitHandler:
        GetEqInfoForLoabProgram = False
        Call HandleError(False, typErrInfo, , moAppLog, False)
        Call RestartMain
    End If
End Function

'================================================================================
' Sub: ChkTdsTestSum()
'--------------------------------------------------------------------------------
' Description:  <Type your Sub description here...>
'--------------------------------------------------------------------------------
' Author:       Ivan, CIT 2002-03-20
'--------------------------------------------------------------------------------
' Parameters:
'................................................................................
' ARGUMENTS
'   oLogCtrl            (I) [Optional] Valid reference to a Object object
'   Argument2           (I) <Description goes here...>
'   Argument3           (O) <Description goes here...>
'
' NON-LOCAL ARGS
'   NonLoc1         (I) <Description goes here...>
'   NonLoc2         (I) <Description goes here...>
'
'--------------------------------------------------------------------------------
' Revision History:
'................................................................................
' [REV 01] Vencent Wei, CIT 2002/08/09
' 1) if data not found in TDS, display null list for user keyin
' [REV 02] Jack, MXIC 2010/02/11
' 1) sTestWaferNO Added by Jack 2010/02/10 for JC201000028.
' 2) vTemp added by Jack on 2018/06/28 for BE 工業 3.5 Phase 11– MES 生產資訊自動化 - TECN自動化 Enhance.
'================================================================================
Private Sub ChkTdsTestSum(ByVal oLot As FwLot, ByVal sEqID As String, ByVal sPgName As String, ByVal sUserName As String, ByVal sTestWaferNO As String, _
                          ByVal vTemp As String)
On Error GoTo ExitHandler:
Dim sProcID As String
Dim typErrInfo As tErrInfo
Dim colRaws As Collection
Dim oRaws As FwStrings
Dim sTable As String
Dim sColumn As String
Dim sWhere As String
Dim sOther As String
Dim oComp As FwComponent
Dim bIsInsert   As Boolean
Dim sSystime    As String
Dim dteDate     As Date
Dim sTimeheresince As String
Dim sParentLot As String

'Added by Jack on 2017/10/25 for BE 工業 3.5 Phase 12 - CP 抽測、重工、續測自動化 <Start>
Dim bUpdateTdsSummary   As Boolean
'Added by Jack on 2017/10/25 for BE 工業 3.5 Phase 12 - CP 抽測、重工、續測自動化 <End>

'----
' Init
'----
    sProcID = "ChkTdsTestSum"
    Call LogProcIn(msMODULE_ID, sProcID, moAppLog)

'----
' Condition Checking
'----
    ' <Put your condition checking codes here>...

'----
' Action
'----
    If InStr(1, oLot.Id, ".") > 0 Then
        sParentLot = Left(Left(oLot.Id, InStr(1, oLot.Id, ".") - 1), 8)
    Else
        sParentLot = Left(oLot.Id, 8)
    End If

    'Get System Time
    sSystime = GetSystemTime(moAppLog, moFwWIP, moFwWF, moCwMbx)
    
    'Get Time Here Since
    sTimeheresince = ConvertToString(oLot.CurrentStep.Steps.Item(1).TimeHereSince, moAppLog)
    
    'Define table name
    sTable = modConstCAT.gsCAT_TBL_WS_TDS_SUM
    
    'Define column name
    sColumn = modConstCAT.gsCAT_TWTS_WAFER_IDN
    
    'Define where
    sWhere = modConstCAT.gsCAT_TWTS_INSTEPTIME & "='" & sTimeheresince & "' and " & _
            modConstCAT.gsCAT_TWTS_PARENT_LOT_ID & "='" & sParentLot & "' and " & _
            modConstCAT.gsCAT_TWTS_DELETE_FLAG & "='N'"
    
    sOther = "order by " & modConstCAT.gsCAT_TWTS_WAFER_IDN
    
    Set colRaws = SelectRawSqlTxn(moAppLog, moFwWIP, moFwWF, moCwMbx, "CAT", sTable, sColumn, sWhere, sOther)
    If colRaws Is Nothing Then
        Call RaiseError(glERR_INVALIDOBJECT, _
                    FormatErrorText(gsETX_INVALIDOBJECT, "Collection"))
    End If
        
    For Each oComp In oLot.Components
        If oComp.Status <> modConstGlobal.gsCOMP_STATUS_SCRAPPED Then
            bIsInsert = True
            bUpdateTdsSummary = False 'Added by Jack on 2017/10/25 for BE 工業 3.5 Phase 12 - CP 抽測、重工、續測自動化.
            For Each oRaws In colRaws
                'tbl_ws_tds_sum 己有該片資料, 便不再 insert.
                If oComp.Id = oRaws.Item(1) Then
                    bIsInsert = False
                    bUpdateTdsSummary = True 'Added by Jack on 2017/10/25 for BE 工業 3.5 Phase 12 - CP 抽測、重工、續測自動化.
                    Exit For
                End If
            Next oRaws
            'Added by Jack 2010/02/10 for JC201000028. <Start>
            'tbl_ws_tds_sum 尚無該片資料, 但此片未抽測, 便不再 insert.
            If Not InStr(1, sTestWaferNO, oComp.Id) > 0 Then
                bIsInsert = False
            End If
            'Added by Jack 2010/02/10 for JC201000028. <End>
            If bIsInsert Then
                'vTemp added by Jack on 2018/06/28 for BE 工業 3.5 Phase 11– MES 生產資訊自動化 - TECN自動化 Enhance.
                Call InsertWsTdsSum(oLot.Id, sEqID, oLot.CurrentStep.Steps.Item(1).Id, _
                                    oLot.CurrentStep.Steps.Item(1).Description, _
                                    sTimeheresince, _
                                    oComp.Id, sPgName, sUserName, sSystime, vTemp)
            End If
            'Added by Jack on 2017/10/25 for BE 工業 3.5 Phase 12 - CP 抽測、重工、續測自動化 <Start>
            'LotStart時需改為update前面已經Insert的Tbl_Ws_Tds_Sum資料的Tester/MesPgName欄位。
            If bUpdateTdsSummary Then
                'vTemp added by Jack on 2018/06/28 for BE 工業 3.5 Phase 11– MES 生產資訊自動化 - TECN自動化 Enhance.
                Call modCustom_2.UpdateWsTdsSum(moAppLog, moProRawSql, moFwWIP, oComp.Id, sParentLot, _
                                                sTimeheresince, sPgName, sEqID, sUserName, vTemp)
            End If
            'Added by Jack on 2017/10/25 for BE 工業 3.5 Phase 12 - CP 抽測、重工、續測自動化 <End>
        End If
    Next oComp
'----
' Done
'----

ExitHandler:
    ' NOTE 1:
    ' MUST CALL GetErrInfo() here first before another action
    Call GetErrInfo(msMODULE_ID, sProcID, typErrInfo, Erl)
    Call LogProcOut(msMODULE_ID, sProcID, typErrInfo, moAppLog)
    ' <Your cleaning up codes goes here...>
ErrorHandler:
    If typErrInfo.lErrNumber Then
        ' NOTE 2:
        ' If you have custom handling of some Errors, please
        ' UN-REMARED the following Select Case block!
        ' Also, modify if neccessarily!!!
        '---- Start of Select Case Block ----
        Select Case typErrInfo.lErrNumber
            Case glERR_INVALIDOBJECT
                ' Retry code goes here...
            Case Else
                typErrInfo.sUserText = "Fail to execute application, please call IT support!!" & vbCrLf & _
                                        "程式執行失敗, 請洽IT人員處理"
            End Select
        '---- Start of Select Case Block ----
        On Error GoTo ExitHandler:
        Call HandleError(False, typErrInfo, , moAppLog, False)
        Call RestartMain
    End If
End Sub

Private Function CallSikuli(ByVal sLotID As String, ByVal sEqID As String, ByVal sEqType2 As String, ByVal sAccNo As String, _
                            ByVal sUserName As String, ByVal sPasswd As String, ByVal sEqIP As String, ByVal sChangePGM As String, _
                            ByVal sProbeVendor As String) As String
On Error GoTo ExitHandler:
Dim sProcID As String
Dim typErrInfo As tErrInfo

Dim sSikuliInfoPath As String
Dim sFilePath As String
Dim oFileObject As Object

Dim FileNum As Integer

Dim sProbeCardID1 As String
Dim sProbeCardID2 As String

Dim sSpecialPCD As String
Dim oEqp As FwEquipment
Dim sPgName As String
Dim sProbecardType As String
Dim sSQL As String
Dim colRS As Collection

'----
' Init
'----
    sProcID = "CallSikuli"
    Call LogProcIn(msMODULE_ID, sProcID, moAppLog)
    CallSikuli = ""
       
    'sAccNo Ex: PN1545224-2, ; , ; , ; , ;
    If InStr(sAccNo, ";") > 0 Then
        sAccNo = Left(sAccNo, InStr(sAccNo, ";") - 1)
    End If
    
    If InStr(sAccNo, ",") > 0 Then
        sProbeCardID1 = Left(sAccNo, InStr(sAccNo, ",") - 1)
        sProbeCardID2 = Mid(sAccNo, InStr(sAccNo, ",") + 1)
    Else
        sProbeCardID1 = sAccNo
        sProbeCardID2 = " "
    End If
        
    sSQL = "Select a." & gsCAT_TSPCD_PROBECARDID & "  from " & gsCAT_TBL_SPECIAL_PCD & " a " & _
           " where a." & gsCAT_TSPCD_PROBECARDID & " = '" & sProbeCardID1 & "' " & _
           " and a." & gsCAT_TSPCD_DELETEFLAG & "= 'N' "
    Set colRS = moProRawSql.QueryDatabase(sSQL)
    If colRS.Count > 0 Then
        sSpecialPCD = "Y"
    Else
        sSpecialPCD = "N"
    End If
    
    If InStr(sLotID, ".") > 0 Then
        sLotID = Left(sLotID, InStr(sLotID, ".") - 1)
    End If
    
'----
' Condition Checking
'----
        
'----
' Action
'----
    
    CallSikuli = SetXMLTag("LOTID", sLotID) & _
                 SetXMLTag("EQUSER", sUserName) & _
                 SetXMLTag("EQPW", sPasswd) & _
                 SetXMLTag("EQIP", sEqIP) & _
                 SetXMLTag("PROBECARD1", sProbeCardID1) & _
                 SetXMLTag("PROBECARD2", sProbeCardID2) & _
                 SetXMLTag("SPECIALPCD", sSpecialPCD) & _
                 SetXMLTag("CHANGEPGM", sChangePGM) & _
                 SetXMLTag("TESTID", sEqID) & _
                 SetXMLTag("PROBEVENDOR", sProbeVendor)
    
'----
' Done
'----

ExitHandler:
    ' NOTE 1:
    ' MUST CALL GetErrInfo() here first before another action
    Call GetErrInfo(msMODULE_ID, sProcID, typErrInfo, Erl)
    Call LogProcOut(msMODULE_ID, sProcID, typErrInfo, moAppLog)
    ' <Your cleaning up codes goes here...>
ErrorHandler:
    Set oFileObject = Nothing
    If typErrInfo.lErrNumber Then
        ' NOTE 2:
        ' If you have custom handling of some Errors, please
        ' UN-REMARED the following Select Case block!
        ' Also, modify if neccessarily!!!
        '---- Start of Select Case Block ----
        Select Case typErrInfo.lErrNumber
            Case glERR_INVALIDOBJECT, glERR_FAILTOINSERT
                typErrInfo.sUserText = typErrInfo.sErrDescription
            Case Else
                typErrInfo.sUserText = "Fail to execute application, please call IT support!!" & vbCrLf & _
                                        "程式執行失敗, 請洽IT人員處理"
            End Select
        '---- Start of Select Case Block ----
        On Error GoTo ExitHandler:
        Call HandleError(False, typErrInfo, , moAppLog, False)
        Call RestartMain
    End If
End Function


'================================================================================
' Function: InsertWsTdsSum()
'--------------------------------------------------------------------------------
' Description:  <Type your Function description here...>
'--------------------------------------------------------------------------------
' Author:       Ivan, CIT 2002-03-20
'--------------------------------------------------------------------------------
' Parameters:
'................................................................................
' ARGUMENTS
'   oLogCtrl            (I) [Optional] Valid reference to a Object object
'   Argument2           (I) <Description goes here...>
'   Argument3           (O) <Description goes here...>
'
' NON-LOCAL ARGS
'   NonLoc1         (I) <Description goes here...>
'   NonLoc2         (I) <Description goes here...>
'
'--------------------------------------------------------------------------------
' Revision History:
'................................................................................
' [REV 01] <AuthorName>, <CompanyName> <YYYY/MM/DD>
' 1) <Description goes here...>
'    <Line 2...>
'
' [REV 02] <AuthorName>, <CompanyName> <YYYY/MM/DD>
' 1) <Description goes here...>
'    <Line 2...>
' 1) vTemp added by Jack on 2018/06/28 for BE 工業 3.5 Phase 11– MES 生產資訊自動化 - TECN自動化 Enhance.
'================================================================================
Private Function InsertWsTdsSum(ByVal sLotID As String, _
                                ByVal sEqID As String, _
                                ByVal sStepNo As String, _
                                ByVal sStepName As String, _
                                ByVal sTimeheresince As String, _
                                ByVal sWaferID As String, _
                                ByVal sPgName As String, _
                                ByVal sUserName As String, _
                                ByVal sSystime As String, _
                                ByVal vTemp As String) As Boolean
On Error GoTo ExitHandler:
Dim sProcID As String
Dim typErrInfo As tErrInfo
Dim sTable As String
Dim sWhere       As String
Dim sColumn      As String
Dim sValue       As String
Dim sTestMode    As String
Dim sParentLot   As String

'----
' Init
'----
    sProcID = "InsertWsTdsSum"
    Call LogProcIn(msMODULE_ID, sProcID, moAppLog)
    InsertWsTdsSum = True
'----
' Condition Checking
'----


'----
' Action
'----
    If InStr(1, sLotID, ".") > 0 Then
        sParentLot = Left(Left(sLotID, InStr(1, sLotID, ".") - 1), 8)
    Else
        sParentLot = Left(sLotID, 8)
    End If
    
    sTestMode = Replace(UCase(sStepName), "ORT", "")
    
    'define table name
    sTable = gsCAT_TBL_WS_TDS_SUM

    'define column value
    sColumn = gsCAT_TWTS_TESTER_ID & "," & _
            gsCAT_TWTS_INSTEPTIME & "," & _
            gsCAT_TWTS_STEPNO & "," & _
            gsCAT_TWTS_TEST_MODE & "," & _
            gsCAT_TWTS_LOT_ID & "," & _
            gsCAT_TWTS_PARENT_LOT_ID & "," & _
            gsCAT_TWTS_WAFER_IDN & "," & _
            gsCAT_TWTS_INTERFACEFLAG & "," & _
            gsCAT_TWTS_MES_PG_NAME & "," & _
            gsCAT_TWTS_CREATE_USER_ID & "," & _
            gsCAT_TWTS_USER_ID & "," & _
            gsCAT_TWTS_CREATE_TIME & "," & _
            gsCAT_TWTS_DELETE_FLAG & "," & _
            gsCAT_TWTS_MES_TEMPERATURE

    sValue = "'" & sEqID & "'," & _
             "'" & sTimeheresince & "'," & _
             "'" & sStepNo & "'," & _
             "'" & sTestMode & "'," & _
             "'" & sLotID & "'," & _
             "'" & sParentLot & "'," & _
             "'" & sWaferID & "'," & _
             "'N'," & _
             "'" & sPgName & "'," & _
             "'" & sUserName & "'," & _
             "'" & sUserName & "'," & _
             "'" & sSystime & "'," & _
             "'N'" & ",'" & vTemp & "' "
                            
    'insert data to table "Tbl_Ws_Tds_Sum"
    If InsertRawSqlTxn(moAppLog, moFwWIP, moFwWF, moCwMbx, "CAT", sTable, sColumn, sValue) <> 0 Then
        Call RaiseError(glERR_FAILTOINSERT, _
                    FormatErrorText(gsETX_FAILTOINSERT, "data to database!"))
    End If
'----
' Done
'----

ExitHandler:
    ' NOTE 1:
    ' MUST CALL GetErrInfo() here first before another action
    Call GetErrInfo(msMODULE_ID, sProcID, typErrInfo, Erl)
    Call LogProcOut(msMODULE_ID, sProcID, typErrInfo, moAppLog)
    ' <Your cleaning up codes goes here...>
ErrorHandler:
    If typErrInfo.lErrNumber Then
        ' NOTE 2:
        ' If you have custom handling of some Errors, please
        ' UN-REMARED the following Select Case block!
        ' Also, modify if neccessarily!!!
        '---- Start of Select Case Block ----
        Select Case typErrInfo.lErrNumber
            Case glERR_INVALIDOBJECT, glERR_FAILTOINSERT
                typErrInfo.sUserText = typErrInfo.sErrDescription
            Case Else
                typErrInfo.sUserText = "Fail to execute application, please call IT support!!" & vbCrLf & _
                                        "程式執行失敗, 請洽IT人員處理"
            End Select
        '---- Start of Select Case Block ----
        On Error GoTo ExitHandler:
        InsertWsTdsSum = False
        Call HandleError(False, typErrInfo, , moAppLog, True)
        Call RestartMain
    End If
End Function

'================================================================================
' Sub: GetWebDocumentURL()
'--------------------------------------------------------------------------------
' Description:  改編自frmTECN.OpenWebDocument
'--------------------------------------------------------------------------------
' Author:       Weilun, MXIC 2020-12-22
'--------------------------------------------------------------------------------
' Parameters:
'................................................................................
' ARGUMENTS
'   oLogCtrl            (I) [Optional] Valid reference to a Object object
'   Argument2           (I) <Description goes here...>
'   Argument3           (O) <Description goes here...>
'
' NON-LOCAL ARGS
'   NonLoc1         (I) <Description goes here...>
'   NonLoc2         (I) <Description goes here...>
'
'--------------------------------------------------------------------------------
' Revision History:
'................................................................................
' [REV 01] <AuthorName>, <CompanyName> <YYYY/MM/DD>
' 1) <Description goes here...>
'    <Line 2...>
'
' [REV 02] <AuthorName>, <CompanyName> <YYYY/MM/DD>
' 1) <Description goes here...>
'    <Line 2...>
'
'================================================================================
Private Function GetWebDocumentURL(sValue As String) As String
On Error GoTo ExitHandler:
Dim sProcID As String
Dim typErrInfo As tErrInfo

Dim sSQL As String
Dim colRS As Collection

'----
' Init
'----
    sProcID = "GetWebDocumentURL"
    Call LogProcIn(msMODULE_ID, sProcID, moAppLog)
    
    GetWebDocumentURL = ""

'----
' Condition Checking
'----
    ' <Put your condition checking codes here>...

'----
' Action
'----

    If Trim(sValue) <> "" Then
        sSQL = "select a." & gsCAT_TDU_DOCNO & ",a." & gsCAT_TDU_URL & " " & _
                " from " & gsCAT_TBL_DOCUMENT_URL & " a " & _
                " WHERE a." & gsCAT_TDU_DOCNO & "='" & sValue & "' " & _
                " and a." & gsCAT_TDU_DELETEFLAG & "='N' "
        Set colRS = SelectRawSqlTxn1(moAppLog, moFwWIP, moFwWF, moCwMbx, "CAT", sSQL)
        If colRS.Count > 0 Then
            GetWebDocumentURL = colRS.Item(1).Item(gsCAT_TDU_URL)
        Else
            GetWebDocumentURL = "單號:" & sValue & "不存在"
        End If
    End If

   
'----
' Done
'----

ExitHandler:
    ' NOTE 1:
    ' MUST CALL GetErrInfo() here first before another action
    Call GetErrInfo(msMODULE_ID, sProcID, typErrInfo, Erl)
    Call LogProcOut(msMODULE_ID, sProcID, typErrInfo, moAppLog)
    ' <Your cleaning up codes goes here...>
ErrorHandler:
    If typErrInfo.lErrNumber Then
        ' NOTE 2:
        ' If you have custom handling of some Errors, please
        ' UN-REMARED the following Select Case block!
        ' Also, modify if neccessarily!!!
        '---- Start of Select Case Block ----
        Select Case typErrInfo.lErrNumber
            Case glERR_INVALIDOBJECT
                ' Retry code goes here...
            Case Else
                typErrInfo.sUserText = "Fail to execute application, please call IT support!!" & vbCrLf & _
                                        "程式執行失敗, 請洽IT人員處理"
            End Select
        '---- Start of Select Case Block ----
        On Error GoTo ExitHandler:
        Call HandleError(False, typErrInfo, , moAppLog, False)
        Call RestartMain
    End If
End Function

'Add by Weilun on 20201222 for ReqNo.BE#202000478
'Modified by Samson on 20261214 for LogTrace
Private Sub tcpServer_Error(Index As Integer, ByVal Number As Integer, Description As String, ByVal sCode As Long, ByVal Source As String, ByVal HelpFile As String, ByVal HelpContext As Long, CancelDisplay As Boolean)
If mbRestarting Then Exit Sub
On Error GoTo ErrorHandling
Dim sMsg As String
    
    If Number <> 0 Then
        sMsg = "[tcpServer_Error] Index=" & Index & ", Num=" & Number & ", Desc=" & Description
        txtComment = sMsg & vbNewLine & txtComment
        Call LogTrace(sMsg, moAppLog)
        
        tcpServer(Index).Close
        ' 只有主監聽 Socket (Index = 0) 異常才需要重新 Listen
        If Index = 0 Then
            tcpServer.Item(Index).LocalPort = txtPort
            tcpServer.Item(Index).Listen
            sMsg = "[tcpServer_Error] Re-Listen to Port:" & tcpServer(Index).LocalPort
            txtComment = sMsg & vbNewLine & txtComment
            Call LogTrace(sMsg, moAppLog)
        End If
        DoEvents
    End If
            
    Call refreshClientList
            
ErrorHandling:
    If Err.Number <> 0 Then
        sMsg = "[tcpServer_Error Handler] Err=" & Err.Number & ", Desc=" & Err.Description
        On Error GoTo -1
        On Error Resume Next
        txtComment = sMsg & vbNewLine & txtComment
        Call LogTrace(sMsg, moAppLog)
    End If
End Sub

'================================================================================
'Name       : GetTdsTestSum()
'Description: 取得WS_TDS_SUM顆數資料, 修改自CPAutoLotEnd.frmMain.GetTdsTestSum()
'Author     : Weilun Huang, MXIC 2021/03/09
'Parameters :
'================================================================================
Private Function GetTdsTestSum(ByVal sLotID As String, ByVal sTimeheresince As String, ByVal sStepNo As String) As Collection
On Error GoTo ExitHandler:
Dim sProcID                 As String
Dim typErrInfo              As tErrInfo
Dim colRaws                 As Collection
Dim oRaws                   As FwStrings
Dim sTable                  As String
Dim sColumn                 As String
Dim sWhere                  As String
Dim sOther                  As String
Dim oLot                    As FwLot
Dim iIndex                  As Integer
Dim oComp                   As FwComponent

Dim sParentLot              As String

Dim colAllWafer             As Collection
Dim oWafer                  As Collection
Dim iCount                  As Integer
Dim bFoundData              As Boolean
'----
' Init
'----
    sProcID = "GetTdsTestSum"
    Call LogProcIn(msMODULE_ID, sProcID, moAppLog)

'----
' Condition Checking
'----
    ' <Put your condition checking codes here>...

'----
' Action
'----
    If InStr(1, sLotID, ".") > 0 Then
        sParentLot = Left(Left(sLotID, InStr(1, sLotID, ".") - 1), 8)
    Else
        sParentLot = Left(sLotID, 8)
    End If
    
    'Define table name
    sTable = gsCAT_TBL_WS_TDS_SUM
    
    'Define column name
    sColumn = gsCAT_TWTS_WAFER_IDN & "," & _
              gsCAT_TWTS_TDS_GOOD_DIEN & "," & _
              gsCAT_TWTS_REVISE_GOOD_DIEN & "," & _
              gsCAT_TWTS_REASON_CODE & " "

    'Define where
    sWhere = "(" & gsCAT_TWTS_TEST_MODE & "," & gsCAT_TWTS_PARENT_LOT_ID & "," & _
                gsCAT_TWTS_WAFER_IDN & "," & gsCAT_TWTS_STEPNO & "," & gsCAT_TWTS_INSTEPTIME & "," & _
                "nvl(" & gsCAT_TWTS_TIME_STAMP & ",'NULL'))" & _
             " IN" & _
             " (SELECT " & gsCAT_TWTS_TEST_MODE & "," & gsCAT_TWTS_PARENT_LOT_ID & "," & _
                gsCAT_TWTS_WAFER_IDN & "," & gsCAT_TWTS_STEPNO & "," & gsCAT_TWTS_INSTEPTIME & _
                ",NVL(MAX(" & gsCAT_TWTS_TIME_STAMP & "),'NULL')" & _
             " FROM " & gsCAT_TBL_WS_TDS_SUM & _
             " WHERE " & _
            gsCAT_TWTS_INSTEPTIME & "='" & sTimeheresince & "' and " & _
            gsCAT_TWTS_STEPNO & "='" & sStepNo & "' and " & _
            gsCAT_TWTS_PARENT_LOT_ID & "='" & sParentLot & "' and " & _
            gsCAT_TWTS_DELETE_FLAG & "='N'" & _
            " GROUP BY " & gsCAT_TWTS_TEST_MODE & "," & gsCAT_TWTS_PARENT_LOT_ID & "," & gsCAT_TWTS_WAFER_IDN & _
            "," & gsCAT_TWTS_STEPNO & "," & gsCAT_TWTS_INSTEPTIME & ")"
        
    sOther = "order by " & "nvl(" & gsCAT_TWTS_TIME_STAMP & ",' ') desc"
    
    Set colRaws = SelectRawSqlTxn(moAppLog, moFwWIP, moFwWF, moCwMbx, "CAT", sTable, sColumn, sWhere, sOther)
    If colRaws Is Nothing Then
        Call RaiseError(glERR_INVALIDOBJECT, _
                    FormatErrorText(gsETX_INVALIDOBJECT, "Collection"))
    End If
    
    Set oLot = FwuRetrieveLot(moFwWIP, sLotID)
    Set colAllWafer = New Collection
    iCount = 0
    
    For iIndex = 1 To 25
        Set oComp = oLot.Components.Item(Format(iIndex, "00"))
        If Not oComp Is Nothing Then
            If oComp.Status <> modConstGlobal.gsCOMP_STATUS_SCRAPPED Then
                Set oWafer = New Collection
                bFoundData = False
                oWafer.Add oComp.Id, gsCAT_TWTS_WAFER_IDN

                '在搜尋結果裡尋找
                For Each oRaws In colRaws
                    If Trim(CStr(oRaws.Item(gsCAT_TWTS_WAFER_IDN))) = oComp.Id Then
                        bFoundData = True
                        oWafer.Add oRaws.Item(gsCAT_TWTS_TDS_GOOD_DIEN), gsCAT_TWTS_TDS_GOOD_DIEN
                        oWafer.Add oRaws.Item(gsCAT_TWTS_REVISE_GOOD_DIEN), gsCAT_TWTS_REVISE_GOOD_DIEN
                        oWafer.Add oRaws.Item(gsCAT_TWTS_REASON_CODE), gsCAT_TWTS_REASON_CODE
                        Exit For
                    End If
                Next oRaws
                
                '找不到時補齊欄位
                If bFoundData = False Then
                    oWafer.Add "", gsCAT_TWTS_TDS_GOOD_DIEN
                    oWafer.Add "", gsCAT_TWTS_REVISE_GOOD_DIEN
                    oWafer.Add "", gsCAT_TWTS_REASON_CODE
                End If
                
                iCount = iCount + 1
                colAllWafer.Add oWafer, CStr(iCount)
                Set oWafer = Nothing
            End If
        End If
        Set oComp = Nothing
    Next iIndex
    
    Set GetTdsTestSum = colAllWafer
'----
' Done
'----

ExitHandler:
    ' NOTE 1:
    ' MUST CALL GetErrInfo() here first before another action
    Call GetErrInfo(msMODULE_ID, sProcID, typErrInfo, Erl)
    Call LogProcOut(msMODULE_ID, sProcID, typErrInfo, moAppLog)
    ' <Your cleaning up codes goes here...>
ErrorHandler:
    If typErrInfo.lErrNumber Then
        ' NOTE 2:
        ' If you have custom handling of some Errors, please
        ' UN-REMARED the following Select Case block!
        ' Also, modify if neccessarily!!!
        '---- Start of Select Case Block ----
        Select Case typErrInfo.lErrNumber
            Case glERR_INVALIDOBJECT
                ' Retry code goes here...
            Case Else
                typErrInfo.sUserText = typErrInfo.sErrDescription
        End Select
        '---- Start of Select Case Block ----
        On Error GoTo ExitHandler:
        Call HandleError(False, typErrInfo, , moAppLog, False)
    End If
End Function

'================================================================================
' Sub: ChkLotAlreadyTest()
'--------------------------------------------------------------------------------
' Description:  <Type your Sub description here...>
'--------------------------------------------------------------------------------
' Author:       Weilun Huang, MXIC 2021-03-09 for Project.CP Merge Test
'--------------------------------------------------------------------------------
' Parameters:
'................................................................................
' ARGUMENTS
'   oLogCtrl            (I) [Optional] Valid reference to a Object object
'   Argument2           (I) <Description goes here...>
'   Argument3           (O) <Description goes here...>
'
' NON-LOCAL ARGS
'   NonLoc1         (I) <Description goes here...>
'   NonLoc2         (I) <Description goes here...>
'
'--------------------------------------------------------------------------------
' Revision History:
'................................................................................
' [REV 01] <AuthorName>, <CompanyName> <YYYY/MM/DD>
' 1) <Description goes here...>
'    <Line 2...>
'
' [REV 02] <AuthorName>, <CompanyName> <YYYY/MM/DD>
' 1) <Description goes here...>
'    <Line 2...>
'
'================================================================================
Private Function ChkLotAlreadyTest(ByVal sLotID As String) As Boolean
On Error GoTo ExitHandler:
Dim sProcID                 As String
Dim typErrInfo              As tErrInfo

Dim oLot                    As FwLot
Dim colAllWafer             As Collection
Dim oWafer                  As Object
Dim sTimeheresince          As String
'----
' Init
'----
    sProcID = "ChkLotAlreadyTest"
    Call LogProcIn(msMODULE_ID, sProcID, moAppLog)
    
    ChkLotAlreadyTest = False

'----
' Condition Checking
'----
    ' <Put your condition checking codes here>...

'----
' Action
'----
    Set oLot = moFwWIP.LotById(sLotID)
    If oLot Is Nothing Then
        GoTo ExitHandler
    End If

    sTimeheresince = ConvertToString(oLot.CurrentStep.Steps.Item(1).TimeHereSince, moAppLog)
    Set colAllWafer = GetTdsTestSum(oLot.Id, sTimeheresince, oLot.CurrentStep.Steps.Item(1).Id)
    If colAllWafer Is Nothing Then
        GoTo ExitHandler
    End If
    
    For Each oWafer In colAllWafer
    
        If Not (Len(Trim(oWafer.Item(gsCAT_TWTS_TDS_GOOD_DIEN))) <> 0 Or Len(Trim(oWafer.Item(gsCAT_TWTS_REVISE_GOOD_DIEN))) <> 0) Then
            GoTo ExitHandler
        End If
        If Len(Trim(oWafer.Item(gsCAT_TWTS_REVISE_GOOD_DIEN))) <> 0 Then
            If Len(Trim(oWafer.Item(gsCAT_TWTS_REASON_CODE))) = 0 Then
                GoTo ExitHandler
            End If
        End If
    Next oWafer
    
    ChkLotAlreadyTest = True 'Summary資料都到齊
'----
' Done
'----

ExitHandler:
    ' NOTE 1:
    ' MUST CALL GetErrInfo() here first before another action
    Call GetErrInfo(msMODULE_ID, sProcID, typErrInfo, Erl)
    Call LogProcOut(msMODULE_ID, sProcID, typErrInfo, moAppLog)
    ' <Your cleaning up codes goes here...>
ErrorHandler:
    If typErrInfo.lErrNumber Then
        ' NOTE 2:
        ' If you have custom handling of some Errors, please
        ' UN-REMARED the following Select Case block!
        ' Also, modify if neccessarily!!!
        '---- Start of Select Case Block ----
        Select Case typErrInfo.lErrNumber
            Case glERR_INVALIDOBJECT
                ' Retry code goes here...
            Case Else
                typErrInfo.sUserText = typErrInfo.sErrDescription
        End Select
        '---- Start of Select Case Block ----
        On Error GoTo ExitHandler:
        Call HandleError(False, typErrInfo, , moAppLog, False)
    End If
End Function

'================================================================================
' Sub: VirRecipeExtraCheck()
'--------------------------------------------------------------------------------
' Description:  <Type your Sub description here...>
'--------------------------------------------------------------------------------
' Author:       Weilun Huang, MXIC 2021-04-06 for Project.CP Merge Test
'--------------------------------------------------------------------------------
' Parameters:
'................................................................................
' ARGUMENTS
'   oLogCtrl            (I) [Optional] Valid reference to a Object object
'   Argument2           (I) <Description goes here...>
'   Argument3           (O) <Description goes here...>
'
' NON-LOCAL ARGS
'   NonLoc1         (I) <Description goes here...>
'   NonLoc2         (I) <Description goes here...>
'
'--------------------------------------------------------------------------------
' Revision History:
'................................................................................
' [REV 01] <AuthorName>, <CompanyName> <YYYY/MM/DD>
' 1) <Description goes here...>
'    <Line 2...>
'
' [REV 02] <AuthorName>, <CompanyName> <YYYY/MM/DD>
' 1) <Description goes here...>
'    <Line 2...>
'
'================================================================================
Private Function VirRecipeExtraCheck(ByVal colCurLotList As Collection, _
                                     ByVal sSampleLotID As String, _
                                     ByVal sEqType2 As String, _
                                     ByVal ofrmLotStart As frmLotStartInfo, _
                                     ByRef sErrMsg As String) As Boolean
On Error GoTo ExitHandler:
Dim sProcID As String
Dim typErrInfo As tErrInfo

Dim lIndex                  As Long
Dim lRow                    As Long
Dim sSQL                    As String
Dim colRS                   As Collection
Dim oLot                    As FwLot

Dim sLotID                  As String
Dim sIPN                    As String
Dim sErunTicNO              As String
Dim sFollowProd             As String
Dim sStopTicNo              As String
Dim sStage                  As String
Dim sPath                   As String
Dim sTecnLotID              As String
Dim sAssignProbecardType    As String
Dim sAssignSubSystem        As String
Dim sStepID                 As String
Dim sStepName               As String
Dim sProdGroup              As String
Dim sSiteDie                As String
Dim dProcTime               As Double
Dim sProcUnit               As String
Dim sSpecifyEQ              As String
Dim sSpecifyEqIds           As String
Dim sSpecialLotID           As String

Dim sCheckPGID              As String
Dim sCheckPGName            As String
Dim sCheckPgMode            As String
Dim sCheckProbeCardType     As String
Dim sCheckTemperature       As String
Dim sCheckWsDeviceFile      As String

Dim sSampleSubSystem        As String
Dim sSampleProbecardType    As String
Dim sSamplePgName           As String
Dim sSampleTemp             As String

Dim sErrInfo                As String
Dim vProbecardType          As Variant
Dim vSubSystem              As Variant
Dim vPgName                 As Variant
Dim vTemp                   As Variant

'----
' Init
'----
    sProcID = "VirRecipeExtraCheck"
    Call LogProcIn(msMODULE_ID, sProcID, moAppLog)
    
    VirRecipeExtraCheck = False '先設定回傳為空值
    
'----
' Condition Chking
'----
    ' <Put your condition checking codes here>...
  
'----
' Action
'----

    For lIndex = 1 To colCurLotList.Count
        sLotID = colCurLotList.Item(lIndex)
        Set oLot = FwuRetrieveLot(moFwWIP, sLotID, moAppLog)
        If oLot Is Nothing Then
            sErrMsg = "Lot:" & sLotID & " is not Exists!"
            GoTo ExitHandler
        End If

        sIPN = oLot.CustomAttributes(gsLOT_CUSTOMATTR_IPN)
        
        
        sSQL = "select a." & gsCAT_TLATT_STAGE & " , a." & gsCAT_TLATT_ROUTE & " ,b." & gsCAT_TLI_ERUNTICNO & " " & _
               " ,a." & gsCAT_TLATT_PRODGROUP & " , a." & gsCAT_TLATT_STEPID & " " & _
               " ,a." & gsCAT_TLATT_STEPNAME & " , a." & gsCAT_TLATT_ROUTE & " " & _
               " ,b." & gsCAT_TLI_ASSIGNPROBECARD & " , b." & gsCAT_TLI_ASSIGNSUBSYSTEM & " " & _
               " , b." & gsCAT_TLI_TECN_LOT_ID & " " & _
               " from " & gsCAT_TBL_LOT_ATTRIBUTE & " a , " & gsCAT_TBL_LOT_INFO & " b " & _
               " where a." & gsCAT_TLATT_LOTID & " = b." & gsCAT_TLI_LOT_ID & " " & _
               " and a." & gsCAT_TLATT_LOTID & " = '" & sLotID & "' "
        Set colRS = moProRawSql.QueryDatabase(sSQL)
        If colRS.Count > 0 Then
            sPath = colRS.Item(1).Item(gsCAT_TLATT_ROUTE)
            sStage = colRS.Item(1).Item(gsCAT_TLATT_STAGE)
            sProdGroup = colRS.Item(1).Item(gsCAT_TLATT_PRODGROUP)
            sStepID = colRS.Item(1).Item(gsCAT_TLATT_STEPID)
            sStepName = colRS.Item(1).Item(gsCAT_TLATT_STEPNAME)
            sErunTicNO = colRS.Item(1).Item(gsCAT_TLI_ERUNTICNO)
            sAssignProbecardType = colRS.Item(1).Item(gsCAT_TLI_ASSIGNPROBECARD)
            sAssignSubSystem = colRS.Item(1).Item(gsCAT_TLI_ASSIGNSUBSYSTEM)
            sTecnLotID = colRS.Item(1).Item(gsCAT_TLI_TECN_LOT_ID)
        End If
        
        sSQL = "select a." & gsCAT_TER_FOLLOW_PRODUCT & " " & _
               " from " & gsCAT_TBL_ERUN_REQ & " a " & _
               " where a." & gsCAT_TER_TICKET_NO & " = '" & sErunTicNO & "' " & _
               " and a." & gsCAT_TER_LOT_ID & " = '" & sLotID & "' " & _
               " and a." & gsCAT_TER_DELETE_FLAG & " = 'N' " & _
               " and a." & gsCAT_TER_STAGE & " = '" & sStage & "' "
        Set colRS = moProRawSql.QueryDatabase(sSQL)
        If colRS.Count > 0 Then
            sFollowProd = colRS.Item(1).Item(gsCAT_TER_FOLLOW_PRODUCT)
        End If
        
        If sFollowProd = "N" Then
            Call GetErunRecipe(sErunTicNO, sStepID, sEqType2 _
                               , sCheckPGName, sCheckPGID, sCheckPgMode, sCheckTemperature _
                               , sCheckProbeCardType, sCheckWsDeviceFile, dProcTime, sProcUnit, sSpecialLotID, sAssignSubSystem)
            
        ElseIf sTecnLotID <> "" Then
            Call GetLotRecipe(sLotID, sIPN, sStage, sPath, sTecnLotID, sStepID, sEqType2, sAssignSubSystem _
                               , sCheckPGName, sCheckPGID, sCheckPgMode _
                               , sCheckTemperature, sCheckProbeCardType, sCheckWsDeviceFile _
                               , sSpecifyEQ, sSpecifyEqIds, dProcTime, sProcUnit, sSiteDie)
        
        Else
            Call GetProdSpecRecipe(sLotID, sIPN, sStage, sPath, sProdGroup, sStepID, sEqType2, sAssignSubSystem _
                               , sCheckPGName, sCheckPGID, sCheckPgMode _
                               , sCheckTemperature, sCheckProbeCardType, sCheckWsDeviceFile _
                               , sSpecifyEQ, sSpecifyEqIds, sStopTicNo, dProcTime, sProcUnit, sSiteDie)
        End If
        
        With ofrmLotStart.spdTrackInInfo
            .MaxRows = .MaxRows + 1
            Call .SetText(miSPDTRACKININFO_PGNAME, .MaxRows, sCheckPGName)
            Call .SetText(miSPDTRACKININFO_TEMP, .MaxRows, sCheckTemperature)
            Call .SetText(miSPDTRACKININFO_ASSIGNPROBECARD, .MaxRows, sAssignProbecardType)
            Call .SetText(miSPDTRACKININFO_ASSIGNSUBSYSTEM, .MaxRows, sAssignSubSystem)
        End With

        
        If sLotID = sSampleLotID Then
            'Recipe比較用

            sSamplePgName = sCheckPGName
            sSampleTemp = sCheckTemperature
            sSampleProbecardType = sAssignProbecardType
            sSampleSubSystem = sAssignSubSystem
                    
        End If
    Next
    
    '整理一下TrackIn專用
    'Mark by Weilun on 20220314 for Req.為AutoCPLotServer設計資料存取物件, 以取代使用Spread造成的異常
'    Call ofrmLotStart.spdTrackInInfo.SetCellBorder(0, 0, ofrmLotStart.spdTrackInInfo.MaxCols, ofrmLotStart.spdTrackInInfo.MaxRows, 15, -1, CellBorderStyleSolid)
'    Call ResizeSpdColumn(ofrmLotStart.spdTrackInInfo, moAppLog)
    
    With ofrmLotStart.spdTrackInInfo
        For lRow = 1 To .MaxRows
            Call .GetText(miSPDTRACKININFO_ASSIGNPROBECARD, lRow, vProbecardType)
            Call .GetText(miSPDTRACKININFO_ASSIGNSUBSYSTEM, lRow, vSubSystem)
            Call .GetText(miSPDTRACKININFO_PGNAME, lRow, vPgName)
            Call .GetText(miSPDTRACKININFO_TEMP, lRow, vTemp)

            If vPgName <> sSamplePgName Or _
               vTemp <> sSampleTemp Or _
               vSubSystem <> sSampleSubSystem Or _
               vProbecardType <> sSampleProbecardType Then

                sErrInfo = "Recipe異常導致Lot無法勾選或列出"
                sErrMsg = "此為虛擬併批Lot，已不符合虛擬併批測試條件，請先確認虛擬併批測試條件。" & vbNewLine & _
                          "Please confirm the testing conditions of this Virtual Merge lot." & vbNewLine & _
                          "虛擬併批檢核: " & sErrInfo
                GoTo ExitHandler
            End If
        Next
    End With

    VirRecipeExtraCheck = True
'----
' Done
'----

ExitHandler:
    ' NOTE 1:
    ' MUST CALL GetErrInfo() here first before another action
    Call GetErrInfo(msMODULE_ID, sProcID, typErrInfo, Erl)
    Call LogProcOut(msMODULE_ID, sProcID, typErrInfo, moAppLog)
    ' <Your cleaning up codes goes here...>
ErrorHandler:
    If typErrInfo.lErrNumber Then
        ' NOTE 2:
        ' If you have custom handling of some Errors, please
        ' UN-REMARED the following Select Case block!
        ' Also, modify if neccessarily!!!
        '---- Start of Select Case Block ----
        Select Case typErrInfo.lErrNumber
            Case glERR_INVALIDOBJECT
                ' Retry code goes here...
            Case Else
                typErrInfo.sUserText = "Fail to execute application, please call IT support!!" & vbCrLf & _
                                        "程式執行失敗, 請洽IT人員處理"
            End Select
        '---- Start of Select Case Block ----
        On Error GoTo ExitHandler:
        Call HandleError(False, typErrInfo, , moAppLog, False)
        Call RestartMain
    End If
End Function

'Add by Weilun on 20210526 for M5 Server 改善, Copy from AutoPackingServer.frmPackingServer.Timer1_Timer
Private Sub Timer1_Timer()
On Error GoTo ErrorHandling
Dim sMsg As String
Dim dDate As Date
Dim sSystime As String
Dim sEndTime As String

    dDate = Now
    '30分鐘一次
'    If Right(Format(dDate, "hh:mm"), 2) = "00" Or Right(Format(dDate, "hh:mm"), 2) = "30" Then
'        sSystime = GetCurrentTime(moAppLog, moProRawSql)
'        Call InsertMesRunRuleHist(moAppLog, moProRawSql, msRuleName, "Auto", sSystime, "SYS")
'        Sleep (1000)
'        sEndTime = GetCurrentTime(moAppLog, moProRawSql)
'        Call UpdateMesRunRuleHist(moAppLog, moProRawSql, msRuleName, "Auto", sSystime, "SYS", sEndTime)
'
'    End If

ErrorHandling:
    If Err.Number <> 0 Then
        sMsg = "Error:" & Err.Description
        txtComment = sMsg & vbNewLine & txtComment
        Call LogTrace(sMsg, moAppLog)
        Call cmdClose_Click
    End If

End Sub

'================================================================================
' Function: CheckLotInfoSD()
'--------------------------------------------------------------------------------
' Description:  <Type your function description here...>
'--------------------------------------------------------------------------------
' Author:       Weilun Huang, MXIC 2021-07-21 for Project.BE MES Phase 62 RDL outsourcing
'--------------------------------------------------------------------------------
' Parameters:
'................................................................................
' ARGUMENTS
'   oLogCtrl            (I) [Optional] Valid reference to a clsLogTraceMsg object
'   Argument2           (I) <Description goes here...>
'   Argument3           (O) <Description goes here...>
'
' NON-LOCAL ARGS
'   NonLoc1         (I) <Description goes here...>
'   NonLoc2         (I) <Description goes here...>
'
' RETURN TYPE
'   String          (R) True/False
'
'--------------------------------------------------------------------------------
' Revision History:
'................................................................................
' [REV 01] <AuthorName>, <CompanyName> <YYYY/MM/DD>
' 1) <Description goes here...>
'    <Line 2...>
'
' [REV 02] <AuthorName>, <CompanyName> <YYYY/MM/DD>
' 1) <Description goes here...>
'    <Line 2...>
'================================================================================
Private Function CheckLotInfoSD(sLotID As String) As Boolean
On Error GoTo ExitHandler:
Dim sProcID As String
Dim typErrInfo As tErrInfo

Dim sSQL As String
Dim colRS As Collection
'----
' Init
'----
    sProcID = "CheckLotInfoSD"
    Call LogProcIn(msMODULE_ID, sProcID, moAppLog) '"Entering Function...", moAppLog, glLOG_PROC, msMODULE_ID, sProcID)
    
    CheckLotInfoSD = False

'----
' Condition Checking
'----
    ' <Put your condition checking codes here>...
    
'----
' Action
'----
    ' <Put your Action codes here>...
    sSQL = " select " & gsCAT_TLI_SD_PONO & ", " & _
                        gsCAT_TLI_SD_POITEM & " " & _
             " from " & gsCAT_TBL_LOT_INFO & _
            " where " & gsCAT_TLI_LOT_ID & " = '" & sLotID & "' and " & _
                        gsCAT_TLI_DELETE_FLAG & " = 'N'"
                       
    Set colRS = moProRawSql.QueryDatabase(sSQL)
    If colRS.Count > 0 Then
        If Len(Trim(colRS(1).Item(gsCAT_TLI_SD_PONO))) = 0 Or _
           Len(Trim(colRS(1).Item(gsCAT_TLI_SD_POITEM))) = 0 Then
            CheckLotInfoSD = True '都無值, 可以LotStart
        End If
    End If
'----
' Done
'----

ExitHandler:
    ' NOTE 1:
    ' MUST CALL GetErrInfo() here first before another action
    Call GetErrInfo(msMODULE_ID, sProcID, typErrInfo, Erl)
    Call LogProcOut(msMODULE_ID, sProcID, typErrInfo, moAppLog)
    ' <Your cleaning up codes goes here...>
ErrorHandler:
    If typErrInfo.lErrNumber Then
        ' NOTE 2:
        ' If you have custom handling of some Errors, please
        ' UN-REMARED the following Select Case block!
        ' Also, modify if neccessarily!!!
        '---- Start of Select Case Block ----
        Select Case typErrInfo.lErrNumber
            Case glERR_INVALIDOBJECT
                ' Retry code goes here...
            Case Else
                typErrInfo.sUserText = "Fail to execute application, please call IT support!!" & vbCrLf & _
                                        "程式執行失敗, 請洽IT人員處理"
            End Select
        '---- Start of Select Case Block ----
        On Error GoTo ExitHandler:
        Call HandleError(False, typErrInfo, , moAppLog, False)
        Call RestartMain
    End If
End Function


'================================================================================
'Public Function TimeStampChange_M5
'--------------------------------------------------------------------------------
' Description:  Check if lot's timestamp is the same as when it was loading to form
'--------------------------------------------------------------------------------
' Author:       Jeffrey, CIT 2002/08/16
'               (M5 Vsersion)Weilun Huang, MXIC 2021/10/06 for Project.BE 工業 3.5 Phase 36 - CP AGV導入專案
'--------------------------------------------------------------------------------
' Parameters:
'................................................................................
' ARGUMENTS
'   oLogCtrl            (I) [Optional] Valid reference to a object object
'   Argument2           (I) <Description goes here...>
'   Argument3           (O) <Description goes here...>
'
' NON-LOCAL ARGS
'   NonLoc1         (I) <Description goes here...>
'   NonLoc2         (I) <Description goes here...>
'
'--------------------------------------------------------------------------------
' Revision History:
'................................................................................
' [REV 01] <AuthorName>, <CompanyName> <YYYY/MM/DD>
' 1) <Description goes here...>
'    <Line 2...>
'
' [REV 02] <AuthorName>, <CompanyName> <YYYY/MM/DD>
' 1) <Description goes here...>
'    <Line 2...>
'
'================================================================================
Public Function TimeStampChange_M5(sLotID As String, _
        sTimeStamp As String, _
        SpdName As fpSpread, _
        LotIdCol As Integer) As Boolean
    Dim iRow As Integer
    TimeStampChange_M5 = False

    With SpdName
        For iRow = 1 To .MaxRows
            .Col = LotIdCol: .Row = iRow
            If .Text = sLotID Then
                .Col = .MaxCols
                If .Text <> sTimeStamp Then
                    TimeStampChange_M5 = True
                    'UtShowMsgBox gsMSG_TIMESTAMP_CHANGE & " :LotId=" & sLotID, , "Lot TimeStamp Change"
                Else
                    TimeStampChange_M5 = False
                End If
            End If
        Next
    End With
End Function

'================================================================================
' Function: UpdateAccStatus_M5()
'--------------------------------------------------------------------------------
' Description:  <Type your Function description here...>
'--------------------------------------------------------------------------------
' Author:       Ivan, CIT 2002-03-20
'               (M5 Vsersion)Weilun Huang, MXIC 2021/10/06 for Project.BE 工業 3.5 Phase 36 - CP AGV導入專案
'--------------------------------------------------------------------------------
' Parameters:
'................................................................................
' ARGUMENTS
'   oLogCtrl            (I) [Optional] Valid reference to a Object object
'   Argument2           (I) <Description goes here...>
'   Argument3           (O) <Description goes here...>
'
' NON-LOCAL ARGS
'   NonLoc1         (I) <Description goes here...>
'   NonLoc2         (I) <Description goes here...>
'
'--------------------------------------------------------------------------------
' Revision History:
'................................................................................
' [REV 01] Vencent Wei, 2002/12/04
' 1) add ReasonCode and ReasonDesc column
'    <Line 2...>
'
' [REV 02] <AuthorName>, <CompanyName> <YYYY/MM/DD>
' 1) <Description goes here...>
'    <Line 2...>
'
'================================================================================
Public Function UpdateAccStatus_M5(oLogCtrl As Object, oFwWIP As Object, _
                                 oFwWF As Object, oCwMbx As Object, _
                                 sAccNo As String, sEvent As String, _
                                 sTesterId As String, sSubSys1 As String, _
                                 sSubSys2 As String, sUserName As String, _
                                 Optional sReasonCode As String, _
                                 Optional sReasonDesc As String) As Boolean
On Error GoTo ExitHandler:
Dim sProcID         As String
Dim typErrInfo      As tErrInfo
Dim colRaws         As Collection
Dim oRaws           As FwStrings
Dim sTable          As String
Dim sWhere          As String
Dim sColumn         As String
Dim sColumnValue    As String
Dim sNewStatus      As String
Dim sSystime        As String
'----
' Init
'----
    sProcID = "UpdateAccStatus_M5"
    Call LogProcIn(msMODULE_ID, sProcID, oLogCtrl)
    UpdateAccStatus_M5 = True
'----
' Condition Checking
'----


'----
' Action
'----
    'Get System Time
    sSystime = GetSystemTime(oLogCtrl, oFwWIP, oFwWF, oCwMbx)
    
    '***********
    '*  Get Accessory Info
    '***********
    sTable = modConstCAT.gsCAT_TBL_ACC_BASIC & " a," & _
             modConstCAT.gsCAT_TBL_ACC_EVENT & " b"
    
    sColumn = "b." & modConstCAT.gsCAT_TAE_NEXT_STATUS
    
    sWhere = "a." & modConstCAT.gsCAT_TAB_ACC_NO & "='" & sAccNo & "' and " & _
             "b." & modConstCAT.gsCAT_TAE_EVENT_ID & "='" & sEvent & "' and " & _
             "b." & modConstCAT.gsCAT_TAE_LAST_STATUS & "=a." & modConstCAT.gsCAT_TAB_STATUS
    
    Set colRaws = SelectRawSqlTxn(oLogCtrl, oFwWIP, oFwWF, oCwMbx, "CAT", sTable, sColumn, sWhere)
    If colRaws Is Nothing Then
        Call RaiseError(glERR_INVALIDOBJECT, _
                    FormatErrorText(gsETX_INVALIDOBJECT, "Collection"))
    End If
    
    For Each oRaws In colRaws
        sNewStatus = oRaws.Item(1)
    Next oRaws
    '***********
    
    If sNewStatus = "" Then
        LogTrace "Get Acc SQL = " & "SELECT " & sColumn & " FROM " & sTable & " WHERE " & sWhere, oLogCtrl
        Call RaiseError(glERR_FAILTOGET, _
                FormatErrorText(gsETX_FAILTOGET, " New Acc Status"))
    End If
    
    '***********
    '* Update Accessory Status
    '***********
    'define table name
    sTable = modConstCAT.gsCAT_TBL_ACC_BASIC
    
    'define column value
    sColumnValue = modConstCAT.gsCAT_TAB_STATUS & "='" & sNewStatus & "'," & _
                   modConstCAT.gsCAT_TAB_EVENT_ID & "='" & sEvent & "'," & _
                   modConstCAT.gsCAT_TAB_EVENT_TIME & "='" & sSystime & "'," & _
                   modConstCAT.gsCAT_TAB_TESTER_ID & "='" & sTesterId & "'," & _
                   modConstCAT.gsCAT_TAB_SUBSYS1 & "='" & sSubSys1 & "'," & _
                   modConstCAT.gsCAT_TAB_SUBSYS2 & "='" & sSubSys2 & "'," & _
                   modConstCAT.gsCAT_TAB_UPDATE_USER_ID & "='" & sUserName & "'," & _
                   modConstCAT.gsCAT_TAB_UPDATE_TIME & "='" & sSystime & "'"
    
    If sReasonCode <> "" Then
        sColumnValue = sColumnValue & "," & _
                       modConstCAT.gsCAT_TAB_REASONCODE & " = '" & sReasonCode & "'"
    End If
    If sReasonDesc <> "" Then
        sColumnValue = sColumnValue & "," & _
                       modConstCAT.gsCAT_TAB_REASONDESC & " = '" & sReasonDesc & "'"
    End If
    
    'define where
    sWhere = modConstCAT.gsCAT_TAB_ACC_NO & "='" & sAccNo & "' and " & _
             modConstCAT.gsCAT_TAB_DELETE_FLAG & "='N'"
    
    'Update table "Tbl_Acc_Status"
    If UpdateRawSqlTxn(oLogCtrl, oFwWIP, oFwWF, oCwMbx, "CAT", sTable, sColumnValue, sWhere) <> 0 Then
        Call RaiseError(glERR_FAILTOUPDATE, _
                      FormatErrorText(gsETX_FAILTOUPDATE, "data to database!"))
    End If
    '***********
'----
' Done
'----

ExitHandler:
    ' NOTE 1:
    ' MUST CALL GetErrInfo() here first before another action
    Call GetErrInfo(msMODULE_ID, sProcID, typErrInfo, Erl)
    Call LogProcOut(msMODULE_ID, sProcID, typErrInfo, oLogCtrl)
    ' <Your cleaning up codes goes here...>
ErrorHandler:
    If typErrInfo.lErrNumber Then
        ' NOTE 2:
        ' If you have custom handling of some Errors, please
        ' UN-REMARED the following Select Case block!
        ' Also, modify if neccessarily!!!
        '---- Start of Select Case Block ----
        Select Case typErrInfo.lErrNumber
            Case glERR_INVALIDOBJECT, glERR_FAILTOINSERT, glERR_FAILTOUPDATE, glERR_FAILTOGET
                typErrInfo.sUserText = typErrInfo.sErrDescription
            Case Else
                typErrInfo.sUserText = "Fail to execute application, please call IT support!!" & vbCrLf & _
                                        "程式執行失敗, 請洽IT人員處理"
            End Select
        '---- Start of Select Case Block ----
        On Error GoTo ExitHandler:
        UpdateAccStatus_M5 = False
        'Call HandleError(False, typErrInfo, , moAppLog, True)
        Call HandleError(True, typErrInfo, , moAppLog, False) ' 往上丟, 讓其可以回傳, Modify by Weilun on 20211007 for Project.BE 工業 3.5 Phase 36 - CP AGV導入專案
        Call RestartMain
    End If
End Function

'================================================================================
' Function:  SendToCPMonitor
'--------------------------------------------------------------------------------
' Description:  Get Message to CP Monitor Core
'--------------------------------------------------------------------------------
' Author:       Weilun Huang, MXIC 2021-12-016 for Project.BE 工業 3.5 Phase 39 - CP AGV導入專案 - 建立 AGV 派工 & Status 監控系統
'--------------------------------------------------------------------------------
' Parameters:
'................................................................................
' ARGUMENTS
'   oLogCtrl            (I) [Optional] Valid reference to a Object object
'   Argument2           (I) <Description goes here...>
'   Argument3           (O) <Description goes here...>
'
' NON-LOCAL ARGS
'   NonLoc1         (I) <Description goes here...>
'   NonLoc2         (I) <Description goes here...>
'
'--------------------------------------------------------------------------------
' Revision History:
'................................................................................
' [REV 01] <AuthorName>, <CompanyName> <YYYY/MM/DD>
' 1) <Description goes here...>
'    <Line 2...>
'
' [REV 02] <AuthorName>, <CompanyName> <YYYY/MM/DD>
' 1) <Description goes here...>
'    <Line 2...>
'
'================================================================================
Private Sub SendToCPMonitor(ByVal sEventType As String, _
                            ByVal sLotID As String, _
                            ByVal sEqID As String, _
                            ByVal sMsg As String, _
                            Optional sSQL As String = "")
On Error GoTo ExitHandler:
Dim sProcID        As String
Dim typErrInfo     As tErrInfo

Dim sSendMsg       As String
Dim sMailBox       As String
Dim lErrCode       As Long
Dim sErrorMsg      As String
Dim sLogContent    As String

'----
' Init
'----
    sProcID = "SendToCPMonitor"
    Call LogProcIn(msMODULE_ID, sProcID, moAppLog)
    
'----
' Action
'----
    If Len(sMsg) > 1024 Then
        sLogContent = "[sMsg > 1024, Log sSQL] " & sSQL
    Else
        sLogContent = sMsg
    End If

    Call LogTrace(DateTime.Now & ": [Send MBX_CP_MONITOR_EVENT] " & sLogContent, moAppLog, , msMODULE_ID, sProcID)
    
    sMsg = Left(SqlString(sMsg), 1024) '最終會寫入資料庫, 到tbl_cpetest_monitor_receive.monitoritemcontdesc (varchar2 1024)
    
    '送到轉帳: CP_ETEST_MonitorCore.CwMailbox1處理
    sMailBox = "MBX_CP_MONITOR_EVENT"
    sSendMsg = sEventType & "/" & _
               sLotID & "/" & _
               sEqID & "/" & _
               "Msg::" & sMsg 'Msg::為識別標簽
    Debug.Print sSendMsg
    If Not moCwMbx.Send(sMailBox, sSendMsg) Then
        Call moCwMbx.GetError(lErrCode, sErrorMsg)
        Call RaiseError(lErrCode, sErrorMsg, sSQL)
    End If


'----
' Done
'----

ExitHandler:
    ' NOTE 1:
    ' MUST CALL GetErrInfo() here first before another action
    Call GetErrInfo(msMODULE_ID, sProcID, typErrInfo, Erl)
    Call LogProcOut(msMODULE_ID, sProcID, typErrInfo, moAppLog)
    ' <Your cleaning up codes goes here...>
ErrorHandler:
    If typErrInfo.lErrNumber Then
        typErrInfo.sUserText = "Fail to execute application, please call IT support!!" & vbCrLf & _
                                "程式執行失敗, 請洽IT人員處理"
        On Error GoTo ExitHandler:
        'Modified by Samson on 20241127 shorten log
        Call HandleError(False, typErrInfo, , moAppLog, False, sSQL)
        Call RestartMain
    End If
End Sub

Private Sub Timer2_Timer()
    If cmdStart.Enabled = True Then
        Call cmdStart_Click
    End If
    Timer2.Enabled = False
End Sub

'Modified by Samson 20261214 for LogTrace
Private Sub Timer3_Timer()
On Error GoTo ExitHandler:
    Dim sProcID     As String
    Dim typErrInfo  As tErrInfo
    Dim sSQL        As String
    Dim colRaws     As Collection

    sProcID = "Timer3_Timer"
    ' 移除 LogProcIn / LogProcOut，避免每 5 秒寫入大量雜訊 Log

    mlTimer = mlTimer + 1

    ' 若 Interval = 5000 (5秒)，改為 Mod 60 才是真正的 5 分鐘執行一次
    If mlTimer >= 60 Then
        sSQL = "SELECT * FROM TBL_MBX_INFO WHERE MBX_NO = 'MBX038'"
        Set colRaws = moProRawSql.QueryDatabase(sSQL) '檢查連線狀況
        mlTimer = 0
    End If
    Exit Sub

ExitHandler:
    Call GetErrInfo(msMODULE_ID, sProcID, typErrInfo, Erl)
ErrorHandler:
    If typErrInfo.lErrNumber Then
        typErrInfo.sUserText = typErrInfo.sErrDescription
        On Error GoTo ExitHandler:
        Call LogTrace(DateTime.Now & " MES Connection was lost, AutoReconnection Start. Err=" & typErrInfo.sErrDescription, moAppLog)
        Call HandleError(False, typErrInfo, , moAppLog, False)
        Call RestartMain
    End If
End Sub
'================================================================================
'Name       : RestartMain()
'Description: Close Form and RestartMain
'Author     : Rubio Huang, MES 2024/09/04
'Parameters : N/A
'PCR(M)_New #193625 自動轉帳-建立自動重啟及自動重啟的Re-try機制- AutoCPLotStartServer
'================================================================================
Private Sub RestartMain()
    'ADD by Rubio on 20241113 For AutoReconnection
    'Modified by Samson on 20261216 fix Error 91 on auto-restart
    If Val(msAutoConnection) = "1" Then
        If mbRestarting Then Exit Sub ' 避免重複觸發
        mbRestarting = True
        Timer3.Enabled = False
        ' 務必在 Form_Unload 清掉 moAppLog 之前寫入 Log
        If Not moAppLog Is Nothing Then
            Call LogTrace(DateTime.Now & " [RestartMain] CP LotStart Server Error, triggering auto-restart.", moAppLog)
        End If
        Call Form_Unload(0) '清設定
        Call cmdClose_Click
    End If
End Sub
