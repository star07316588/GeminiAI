Option Explicit

Private Const msMODULE_ID As String = "frmFviCfgValue"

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
Private moAppLog    As Object
Private moColRaws   As Collection
Private moProRawSql As Object

Private miQueryRow  As Integer
Private bIsUpdate   As Boolean

Private Const msEQTYPE_WTESTER                  As String = "WTESTER"
Private Const msEQTYPE_FTESTER                  As String = "FTESTER"


'**********
' Constant Declaration
'**********
Private Const msSPDCFGVALUE_CONFI_NAME          As String = "ConfiName"
Private Const msSPDCFGVALUE_CONFI_VALUE         As String = "ConfiValue"
Private Const msSPDCFGVALUE_UPDATE_USER         As String = "UpdateUser"
Private Const msSPDCFGVALUE_UPDATE_TIME         As String = "UpdateTime"
Private Const msSPDCFGVALUE_ORIGINAL_VALUE      As String = "Original_Value" 'Add by Sam on 20110214 for ReqNo:JC201100040


Private Const miSPDCFGVALUE_CONFI_NAME          As Integer = 1
Private Const miSPDCFGVALUE_CONFI_VALUE         As Integer = 2
Private Const miSPDCFGVALUE_UPDATE_USER         As Integer = 3
Private Const miSPDCFGVALUE_UPDATE_TIME         As Integer = 4
Private Const miSPDCFGVALUE_ORIGINAL_VALUE      As Integer = 5 'Add by Sam on 20110214 for ReqNo:JC201100040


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
Public Property Set MainTraceLog(oLogCtrl As Object)
    On Error Resume Next
    Set moAppLog = oLogCtrl
End Property
Public Property Set ProRawSql(oProRawSQL As Object)
    On Error Resume Next
    Set moProRawSql = oProRawSQL
End Property
'================================================================================
' function: GetEqType2()
'--------------------------------------------------------------------------------
' Description:  <Type your function description here...>
'--------------------------------------------------------------------------------
' Author:       Tony ， MXIC 2008/08/26
'================================================================================
Private Function GetEqType2(sStage As String) As Boolean
On Error GoTo ExitHandler:
Dim sProcID         As String
Dim typErrInfo      As tErrInfo
Dim colRaws         As Collection
Dim oRaws           As FwStrings
Dim sSQL            As String

'----
' Init
'----
    sProcID = "GetEqType2"
    Call LogProcIn(msMODULE_ID, sProcID, moAppLog)
    GetEqType2 = True
    Me.cboEqType2.Clear
    Screen.MousePointer = vbHourglass
    
'----
' Condition Checking
'----
    ' <Put your condition checking codes here>...

'----
' Action
'----
     sSQL = "SELECT FEPM.VALDATA " & _
           " FROM FWSITEMODEL   FSM," & _
           " FWFLATSITEMODELNODE    FFSM1," & _
           " FWFLATSITEMODELNODE    FFSM2," & _
           " FWFLATSITEMODELNODE    FFSM3," & _
           " FWFLATSITEMODELNODE    FFSM4," & _
           " FWFLATSITEMODELNODE    FFSM5," & _
           " FWEQPEQUIPMENT         FE," & _
           " FWEQPCURRENTSTATE_PN2M FEPM," & _
           " FWEQPGROUP_N2M         FEGN," & _
           " FWEQPGROUP FEG" & _
           " WHERE FSM.REVSTATE = 'Active'" & _
           " AND FSM.SYSID = FFSM1.SITEMODELID" & _
           " AND FSM.SYSID = FFSM2.SITEMODELID" & _
           " AND FSM.SYSID = FFSM3.SITEMODELID" & _
           " AND FSM.SYSID = FFSM4.SITEMODELID" & _
           " AND FSM.SYSID = FFSM5.SITEMODELID" & _
           " AND FFSM1.CHILDNAME = FFSM2.PARENTNAME(+)" & _
           " AND FFSM2.CHILDNAME = FFSM3.PARENTNAME(+) " & _
           " AND FFSM3.CHILDNAME = FFSM4.PARENTNAME(+)" & _
           " AND FFSM4.CHILDNAME = FFSM5.PARENTNAME(+)" & _
           " AND FFSM5.CHILDNAME = FE.NAME(+)" & _
           " AND FE.CURRENTSTATE = FEPM.FROMID" & _
           " AND FEPM.KEYDATA = 'EqType2'"
           
    sSQL = sSQL + "AND FE.SYSID = FEGN.TOID(+)" & _
           "AND FEGN.LINKNAME(+) = 'equipments'" & _
           "AND FEGN.FROMID = FEG.SYSID(+)" & _
           "AND FFSM2.CHILDNAME = '" & sStage & "'" & _
           "AND FFSM5.EQPTYPE NOT LIKE '%HANDLER%'" & _
           "AND FFSM5.EQPTYPE NOT LIKE '%TESTER%'" & _
           "AND FFSM5.EQPTYPE NOT LIKE '%PROBER%'" & _
           "GROUP BY FEPM.VALDATA, FFSM2.CHILDNAME"
   
            
    Set colRaws = SelectRawSqlTxn1(moAppLog, moFwWIP, moFwWF, moCwMbx, "CAT", sSQL)
    If colRaws Is Nothing Then
        Call RaiseError(glERR_INVALIDOBJECT, _
                    FormatErrorText(gsETX_INVALIDOBJECT, "Collection"))
    End If

    'Put Eqtype2 to cboEqType2
    With Me.cboEqType2
        For Each oRaws In colRaws
            .AddItem oRaws.Item(1)
        Next oRaws
    End With
'----
' Done
'----

ExitHandler:
    ' NOTE 1:
    ' MUST CALL GetErrInfo() here first before another action
    Screen.MousePointer = vbDefault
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
        GetEqType2 = False
        Call HandleError(False, typErrInfo, , moAppLog, True)
    End If
End Function
'================================================================================
' Function: Init()
'--------------------------------------------------------------------------------
' Description:  <Type your function description here...>
'--------------------------------------------------------------------------------
' Author:       Tony ， MXIC 2008/08/26
'================================================================================
Public Function Init() As Boolean
On Error GoTo ExitHandler:
Dim sProcID As String
Dim typErrInfo As tErrInfo
Dim colStage As Collection
Dim vStage As Variant
'----
' Init
'----
    sProcID = "Init"
    Init = True
    Call LogProcIn(msMODULE_ID, sProcID, moAppLog) '"Entering Function...", oLogCtrl, glLOG_PROC, msMODULE_ID, sProcID)
    Me.cmdOK.Enabled = False
    
'----
' Condition Checking
'----
    ' <Put your condition checking codes here>...

'----
' Action
'----
    Call InitspdCfgValue
    Me.cboStage.AddItem modConstGlobal.gsSTAGE_WS
    Me.cboStage.AddItem modConstGlobal.gsSTAGE_FT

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
        Call HandleError(True, typErrInfo, , moAppLog)
    End If
End Function
'================================================================================
' Function: GetCfgList()
'--------------------------------------------------------------------------------
' Description:  1.至Tbl_Fvi_Confi_Link取得CfgName
'               2.如CfgName不存在於Tbl_Fvi_Confi_Value，則insert之。
'                 待user insert value
'--------------------------------------------------------------------------------
' Author:       Tony ， MXIC 2008/08/26
'================================================================================
Private Function GetCfgList() As Boolean
On Error GoTo ExitHandler:
Dim sProcID As String
Dim typErrInfo As tErrInfo
Dim colRaws As Collection
Dim oRaws As FwStrings
Dim sTable As String
Dim sColumn As String
Dim sWhere As String
'----
' Init
'----
    sProcID = "GetCfgList"
    Call LogProcIn(msMODULE_ID, sProcID, moAppLog)
    GetCfgList = True
'----
' Condition Checking
'----


'----
' Action
'----
    sTable = gsCAT_TBL_FVI_CONFI_LINK & " c"
    
    sColumn = "c." & gsCAT_TFCLK_CONFI_NAME
    
    sWhere = "c." & gsCAT_TFCLK_STAGE & "='" & Trim$(Me.cboStage.Text) & "' and " & _
            "c." & gsCAT_TFCLK_EQTYPE2 & "='" & Trim$(Me.cboEqType2.Text) & "' and " & _
            "c." & gsCAT_TFCLK_DELETEFLAG & "='N'" & _
    " MINUS " & _
    " (SELECT " & "a." & gsCAT_TFCV_CONFINAME & _
    " FROM " & gsCAT_TBL_FVI_CONFI_VALUE & " a," & _
                 gsCAT_TBL_FVI_CONFI_LINK & " b" & _
    " WHERE " & "a." & gsCAT_TFCV_STAGE & "='" & Trim$(Me.cboStage.Text) & "' and " & _
            "a." & gsCAT_TFCV_EQTYPE2 & "='" & Trim$(Me.cboEqType2.Text) & "' and " & _
            "a." & gsCAT_TFCV_EQID & "='" & Trim$(Me.cboEqId.Text) & "' and " & _
            "a." & gsCAT_TFCV_DELETEFLAG & "='N' and " & _
            "b." & gsCAT_TFCLK_STAGE & "=a." & gsCAT_TCV_STAGE & " and " & _
            "b." & gsCAT_TFCLK_EQTYPE2 & "=a." & gsCAT_TCV_EQ_TYPE2 & " and " & _
            "b." & gsCAT_TFCLK_CONFI_NAME & "=a." & gsCAT_TCV_CONFI_NAME & " and " & _
            "b." & gsCAT_TFCLK_DELETEFLAG & "='N')"

    Set colRaws = SelectRawSqlTxn(moAppLog, moFwWIP, moFwWF, moCwMbx, "CAT", sTable, sColumn, sWhere)
    If colRaws Is Nothing Then
        Call RaiseError(glERR_INVALIDOBJECT, _
                    FormatErrorText(gsETX_INVALIDOBJECT, "Collection"))
    End If
    
    For Each oRaws In colRaws
        Call InsertCfgName(oRaws.Item(1))
    Next oRaws

    Call ResizeSpdColumn(Me.spdCfgValue, moAppLog)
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
        GetCfgList = False
        Call HandleError(False, typErrInfo, , moAppLog, True)
    End If
End Function
'================================================================================
' Function: DisableCell()
'--------------------------------------------------------------------------------
' Description:  <Type your function description here...>
'--------------------------------------------------------------------------------
' Author:       Tony ，MXIC 2008/08/29
'================================================================================
Private Function DisableCell(spd As fpSpread, lCol As Long, lRow As Long) As Boolean
On Error GoTo ExitHandler:
Dim sProcID As String
Dim typErrInfo As tErrInfo
'----
' Init
'----
    sProcID = "DisableCell"
    Call LogProcIn(msMODULE_ID, sProcID, moAppLog) '"Entering Function...", moAppLog, glLOG_PROC, msMODULE_ID, sProcID)

'----
' Condition Checking
'----
    ' <Put your condition checking codes here>...

'----
' Action
'----
    With spd
        .Col = lCol
        .Row = lRow
        .BackColor = &HC0C0C0
        .Lock = True
    End With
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
        Call HandleError(False, typErrInfo, , moAppLog, True)
    End If
End Function
'================================================================================
' Sub: Insert()
'--------------------------------------------------------------------------------
' Description:  <Type your Sub description here...>
'--------------------------------------------------------------------------------
' Author:       Tony ，MXIC 2008/08/29
'================================================================================
Private Sub Insert()
On Error GoTo ExitHandler:
Dim sProcID As String
Dim typErrInfo As tErrInfo
Dim sTable As String
Dim sColumn As String
Dim sValue As String
Dim sSysTime  As String
Dim lRow As Long
Dim vCfgName  As Variant
Dim vCfgValue As Variant
Dim vCrtUser  As Variant
Dim vCrtTime  As Variant
Dim lCount    As Long
'----
' Init
'----
    sProcID = "Insert"
    Call LogProcIn(msMODULE_ID, sProcID, moAppLog)
'----
' Condition Checking
'----
    If Me.spdCfgValue.MaxRows = 0 Then
        GoTo ExitHandler
    End If
    If Len(Trim(Me.cboStage.Text)) = 0 Then
        Call UtShowMsgBox("Please select stage!!")
        GoTo ExitHandler
    End If
    If Len(Trim(Me.cboEqType2.Text)) = 0 Then
        Call UtShowMsgBox("Please select EqType2!!")
        GoTo ExitHandler
    End If
    If Len(Trim(Me.cboEqType2.Text)) = 0 Then
        Call UtShowMsgBox("Please select EqIds!!")
        GoTo ExitHandler
    End If
    With Me.spdCfgValue
        For lRow = 1 To .DataRowCnt
            Call .GetText(miSPDCFGVALUE_CONFI_VALUE, lRow, vCfgValue)
            If Len(Trim$(CStr(vCfgValue))) = 0 Then
                Call UtShowMsgBox("Please input config value!!")
                GoTo ExitHandler
            End If
        Next lRow
    End With
'----
' Action
'----
    sTable = gsCAT_TBL_FVI_CONFI_VALUE

    sColumn = gsCAT_TFCV_STAGE & "," & _
              gsCAT_TFCV_EQTYPE2 & "," & _
              gsCAT_TFCV_EQID & "," & _
              gsCAT_TFCV_CONFINAME & "," & _
              gsCAT_TFCV_CONFIVALUE & "," & _
              gsCAT_TFCV_CREATEUSERID & "," & _
              gsCAT_TFCV_CREATETIME & "," & _
              gsCAT_TFCV_DELETEFLAG
    
    With Me.spdCfgValue
        For lRow = 1 To .DataRowCnt
            Call .GetText(miSPDCFGVALUE_CONFI_NAME, lRow, vCfgName)
            Call .GetText(miSPDCFGVALUE_CONFI_VALUE, lRow, vCfgValue)
            Call .GetText(miSPDCFGVALUE_UPDATE_USER, lRow, vCrtUser)
            Call .GetText(miSPDCFGVALUE_UPDATE_TIME, lRow, vCrtTime)
        
            sValue = "'" & Trim$(Me.cboStage.Text) & "'," & _
                    "'" & Trim$(Me.cboEqType2.Text) & "'," & _
                    "'" & Trim$(Me.cboEqId.Text) & "'," & _
                    "'" & vCfgName & "'," & _
                    "'" & vCfgValue & "'," & _
                    "'" & vCrtUser & "'," & _
                    "'" & vCrtTime & "'," & _
                    "'N'"
        
            'Insert data to database
            If InsertRawSqlTxn(moAppLog, moFwWIP, moFwWF, moCwMbx, "CAT", sTable, sColumn, sValue) <> 0 Then
                Call RaiseError(glERR_FAILTOINSERT, _
                            FormatErrorText(gsETX_FAILTOINSERT, "data to database!"))
            End If
        
            lCount = lCount + 1
        Next lRow
            
        
    End With

    Call cboEqId_Click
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
        Call HandleError(False, typErrInfo, , moAppLog, True)
    End If
End Sub
'================================================================================
' function: GetEqIds()
'--------------------------------------------------------------------------------
' Description:  <Type your function description here...>
'--------------------------------------------------------------------------------
' Author:       Tony ，MXIC 2008/08/29
'================================================================================
Private Function GetEqIds() As Boolean
On Error GoTo ExitHandler:
Dim sProcID As String
Dim typErrInfo As tErrInfo
Dim colRaws As Collection
Dim oRaws As FwStrings
'20220516, CIT-Vincent, update sql for 2.8
'Dim sTable As String
'Dim sColumn As String
'Dim sWhere As String
Dim sSQL As String

'----
' Init
'----
    sProcID = "GetEqIds"
    Call LogProcIn(msMODULE_ID, sProcID, moAppLog)
    GetEqIds = True
    Me.cboEqId.Clear
'----
' Condition Checking
'----
    ' <Put your condition checking codes here>...

'----
' Action
'----
    '20220516, CIT-Vincent, update sql for 2.8
'    sTable = "fweqpequipment a," & _
'             "fweqpequipment_n2m b," & _
'             "fweqpequipmentversion c," & _
'             "fweqpequipmentversion_n2m d," & _
'             "fweqpattributeinstance e"
'
'    sColumn = "distinct a.name"
'
'    sWhere = "a.sysid = b.fromid and " & _
'             "b.toid = c.sysid and " & _
'             "c.revstate='Active' and " & _
'             "c.sysid = d.fromid and " & _
'             "d.toid = e.sysid and " & _
'             "d.keydata = 'EqType2' and " & _
'             "e.magnitude ='" & Trim$(Me.cboEqType2.Text) & "'"
'
'    Set colRaws = SelectRawSqlTxn(moAppLog, moFwWIP, moFwWF, moCwMbx, "CAT", sTable, sColumn, sWhere)
    
    '20220516, CIT-Vincent, update sql for 2.8
    sSQL = " select distinct a.EQUIPMENTNAME" & _
        " from FWEQPCURRENTSTATE A, FWEQPCURRENTSTATE_PN2M B" & _
        " where A.SYSID = B.FROMID and A.ACTIVEVERSION >=0 and B.KEYDATA = 'EqType2' and B.LINKNAME = 'attributes'" & _
             " and B.VALDATA = '" & Trim$(Me.cboEqType2.Text) & "'" & _
             " order by a.EQUIPMENTNAME"
    Set colRaws = SelectRawSqlTxn1(moAppLog, moFwWIP, moFwWF, moCwMbx, "CAT", sSQL)
    
    If colRaws Is Nothing Then
        Call RaiseError(glERR_INVALIDOBJECT, _
                    FormatErrorText(gsETX_INVALIDOBJECT, "Collection"))
    End If

    'Put EqIds to cboEqId
    With Me.cboEqId
        For Each oRaws In colRaws
            .AddItem oRaws.Item(1)
        Next oRaws
    End With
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
        GetEqIds = False
        Call HandleError(False, typErrInfo, , moAppLog, True)
    End If
End Function
Private Sub cboEqId_Click()
    Call GetCfgList
    Call GetCfgValue
    With Me.spdCfgValue
        If .MaxRows <> 0 Then
            Me.cmdOK.Enabled = True
        Else
            Me.cmdOK.Enabled = False
        End If
    End With
End Sub

Private Sub cboEqId_KeyPress(KeyAscii As Integer)
Dim iIndex As Integer
Dim bIsValid As Boolean
    
    If KeyAscii = 13 Then
        bIsValid = False
        For iIndex = 0 To Me.cboEqId.ListCount - 1
            If Trim(Me.cboEqId.Text) = Trim(Me.cboEqId.List(iIndex)) Then
                bIsValid = True
                Exit For
            End If
        Next
        
        If Not bIsValid Then
            Call UtShowMsgBox("Invalid Value for Equipment Id!" & vbCrLf & _
                              "不正確的機台號碼!")
            Me.cboEqId.Text = ""
            Me.spdCfgValue.MaxRows = 0
            Exit Sub
        End If
    
        Call GetCfgList
        Call GetCfgValue
    End If

End Sub

Private Sub cboEqType2_Click()
    Me.spdCfgValue.MaxRows = 0
    Call GetEqIds
    With Me.spdCfgValue
        If .MaxRows <> 0 Then
            Me.cmdOK.Enabled = True
        Else
            Me.cmdOK.Enabled = False
        End If
    End With
End Sub

Private Sub cboEqType2_KeyPress(KeyAscii As Integer)
Dim iIndex As Integer
Dim bIsValid As Boolean
    
    If KeyAscii = 13 Then
        bIsValid = False
        For iIndex = 0 To Me.cboEqType2.ListCount - 1
            If Trim(Me.cboEqType2.Text) = Trim(Me.cboEqType2.List(iIndex)) Then
                bIsValid = True
                Exit For
            End If
        Next
        
        If Not bIsValid Then
            Call UtShowMsgBox("Invalid Value for Equipment Type!" & vbCrLf & _
                              "不正確的機台型號!")
            Me.cboEqType2.Text = ""
            Me.cboEqId.Text = ""
            Me.spdCfgValue.MaxRows = 0
            Exit Sub
        End If
    
        Call GetEqIds
    End If
End Sub

Private Sub cboStage_Click()
    Me.spdCfgValue.MaxRows = 0
    Me.cboEqType2.Text = ""
    Me.cboEqId.Text = ""
    If Trim$(Me.cboStage.Text) = modConstGlobal.gsSTAGE_WS Then
        Call GetEqType2(gsSTAGE_WS)
    End If
    If Trim$(Me.cboStage.Text) = modConstGlobal.gsSTAGE_FT Then
        Call GetEqType2(gsSTAGE_FT)
    End If
    With Me.spdCfgValue
        If .MaxRows <> 0 Then
            Me.cmdOK.Enabled = True
        Else
            Me.cmdOK.Enabled = False
        End If
    End With
End Sub

Private Sub cboStage_KeyPress(KeyAscii As Integer)
Dim iIndex As Integer
Dim bIsValid As Boolean
    
    If KeyAscii = 13 Then
        bIsValid = False
        For iIndex = 0 To Me.cboStage.ListCount - 1
            If Trim(Me.cboStage.Text) = Trim(Me.cboStage.List(iIndex)) Then
                bIsValid = True
                Exit For
            End If
        Next
        
        If Not bIsValid Then
            Call UtShowMsgBox("Invalid Value for Stage!" & vbCrLf & _
                              "不正確的Stage!")
            Me.cboStage.Text = ""
            Me.cboEqType2.Text = ""
            Me.cboEqId.Text = ""
            Me.spdCfgValue.MaxRows = 0
            Exit Sub
        End If
    
        If Trim$(Me.cboStage.Text) = modConstGlobal.gsSTAGE_WS Then
            Call GetEqType2(gsSTAGE_WS)
        End If
        If Trim$(Me.cboStage.Text) = modConstGlobal.gsSTAGE_FT Then
            Call GetEqType2(gsSTAGE_FT)
        End If
    End If
End Sub

Private Sub cmdCancel_Click()
    Me.Hide
End Sub

Private Sub cmdOK_Click()
    
    Call UpdateTblFviConfiValue
    
End Sub

'================================================================================
' Function: GetCfgValue()
'--------------------------------------------------------------------------------
' Description:  <Type your Function description here...>
'--------------------------------------------------------------------------------
' Author:       Tony ，MXIC 2008/08/29
'================================================================================
Private Function GetCfgValue() As Boolean
On Error GoTo ExitHandler:
Dim sProcID As String
Dim typErrInfo As tErrInfo
Dim colRaws As Collection
Dim oRaws As FwStrings
Dim sTable As String
Dim sColumn As String
Dim sWhere As String
Dim iIndex As Integer
'----
' Init
'----
    sProcID = "GetCfgValue"
    Call LogProcIn(msMODULE_ID, sProcID, moAppLog)
    GetCfgValue = True
'----
' Condition Checking
'----
    With Me.spdCfgValue
        .MaxRows = 0
    End With
'----
' Action
'----
    sTable = gsCAT_TBL_FVI_CONFI_VALUE & " a," & _
             gsCAT_TBL_FVI_CONFI_LINK & " b"
                    
    sColumn = "a." & gsCAT_TFCV_CONFINAME & "," & _
              "a." & gsCAT_TFCV_CONFIVALUE & "," & _
              "a." & gsCAT_TFCV_UPDATEUSERID & "," & _
              "a." & gsCAT_TFCV_UPDATETIME & "," & _
              "a." & gsCAT_TFCV_CREATEUSERID & "," & _
              "a." & gsCAT_TFCV_CREATETIME

    sWhere = "a." & gsCAT_TFCV_STAGE & "='" & Trim$(Me.cboStage.Text) & "' and " & _
            "a." & gsCAT_TFCV_EQTYPE2 & "='" & Trim$(Me.cboEqType2.Text) & "' and " & _
            "a." & gsCAT_TFCV_EQID & "='" & Trim$(Me.cboEqId.Text) & "' and " & _
            "a." & gsCAT_TFCV_DELETEFLAG & "='N' and " & _
            "b." & gsCAT_TFCLK_STAGE & "=a." & gsCAT_TFCV_STAGE & " and " & _
            "b." & gsCAT_TFCLK_EQTYPE2 & "=a." & gsCAT_TFCV_EQTYPE2 & " and " & _
            "b." & gsCAT_TFCLK_CONFI_NAME & "=a." & gsCAT_TFCV_CONFINAME & " and " & _
            "b." & gsCAT_TFCLK_DELETEFLAG & "='N'"
    
    Set colRaws = SelectRawSqlTxn(moAppLog, moFwWIP, moFwWF, moCwMbx, "CAT", sTable, sColumn, sWhere)
    If colRaws Is Nothing Then
        Call RaiseError(glERR_INVALIDOBJECT, _
                    FormatErrorText(gsETX_INVALIDOBJECT, "Collection"))
    End If
    
    If colRaws.Count <> 0 Then
        With Me.spdCfgValue
            For Each oRaws In colRaws
                .MaxRows = .MaxRows + 1
                Call .SetText(miSPDCFGVALUE_CONFI_NAME, .MaxRows, oRaws.Item(1))
                Call .SetText(miSPDCFGVALUE_CONFI_VALUE, .MaxRows, oRaws.Item(2))
                If Len(Trim(oRaws.Item(3))) <> 0 Then
                    Call .SetText(miSPDCFGVALUE_UPDATE_USER, .MaxRows, oRaws.Item(3))
                Else
                    Call .SetText(miSPDCFGVALUE_UPDATE_USER, .MaxRows, oRaws.Item(5))
                End If
                If Len(Trim(oRaws.Item(4))) <> 0 Then
                    Call .SetText(miSPDCFGVALUE_UPDATE_TIME, .MaxRows, oRaws.Item(4))
                Else
                    Call .SetText(miSPDCFGVALUE_UPDATE_TIME, .MaxRows, oRaws.Item(6))
                End If
                
                'Add by Sam start on 20110214 for ReqNo:JC201100040
                 Call .SetText(miSPDCFGVALUE_ORIGINAL_VALUE, .MaxRows, oRaws.Item(2))
                 Call DisableCell(Me.spdCfgValue, miSPDCFGVALUE_ORIGINAL_VALUE, .MaxRows)
                'Add by Sam end on 20110214 for ReqNo:JC201100040
                
                Call DisableCell(Me.spdCfgValue, miSPDCFGVALUE_CONFI_NAME, .MaxRows)
                Call DisableCell(Me.spdCfgValue, miSPDCFGVALUE_UPDATE_USER, .MaxRows)
                Call DisableCell(Me.spdCfgValue, miSPDCFGVALUE_UPDATE_TIME, .MaxRows)
            Next oRaws
        End With
    End If

    Call ResizeSpdColumn(Me.spdCfgValue, moAppLog)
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
        GetCfgValue = False
        Call HandleError(False, typErrInfo, , moAppLog, True)
    End If
End Function
'================================================================================
' Sub: InsertCfgName()
'--------------------------------------------------------------------------------
' Description:  <Type your Sub description here...>
'--------------------------------------------------------------------------------
' Author:       Tony ， MXIC 2008/08/26
'================================================================================
Private Sub InsertCfgName(sCfgName As String)
On Error GoTo ExitHandler:
Dim sProcID As String
Dim typErrInfo As tErrInfo
Dim sTable As String
Dim sColumn As String
Dim sValue As String
Dim sSysTime  As String
Dim lRow As Long
Dim vCfgName  As Variant

'----
' Init
'----
    sProcID = "InsertCfgName"
    Call LogProcIn(msMODULE_ID, sProcID, moAppLog)
'----
' Condition Checking
'----
    If Len(Trim(Me.cboStage.Text)) = 0 Then
        Call UtShowMsgBox("Please select stage!!")
        GoTo ExitHandler
    End If
    If Len(Trim(Me.cboEqType2.Text)) = 0 Then
        Call UtShowMsgBox("Please select EqType2!!")
        GoTo ExitHandler
    End If
    If Len(Trim(Me.cboEqId.Text)) = 0 Then
        Call UtShowMsgBox("Please select EqIds!!")
        GoTo ExitHandler
    End If
'----
' Action
'----
    'Get System Time
    sSysTime = GetSystemTime(moAppLog, moFwWIP, moFwWF, moCwMbx)
    
    sTable = gsCAT_TBL_FVI_CONFI_VALUE

    sColumn = gsCAT_TFCV_STAGE & "," & _
              gsCAT_TFCV_EQTYPE2 & "," & _
              gsCAT_TFCV_EQID & "," & _
              gsCAT_TFCV_CONFINAME & "," & _
              gsCAT_TFCV_CREATETIME & "," & _
              gsCAT_TFCV_CREATEUSERID & "," & _
              gsCAT_TFCV_DELETEFLAG
    
    sValue = "'" & Trim$(Me.cboStage.Text) & "'," & _
            "'" & Trim$(Me.cboEqType2.Text) & "'," & _
            "'" & Trim$(Me.cboEqId.Text) & "'," & _
            "'" & sCfgName & "'," & _
            "'" & sSysTime & "'," & _
            "'" & frmMain.UserName & "'," & _
            "'N'"

    'Insert data to database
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
            Case glERR_INVALIDOBJECT
                ' Retry code goes here...
            Case glERR_FAILTOINSERT
                typErrInfo.sUserText = typErrInfo.sErrDescription
            Case Else
                typErrInfo.sUserText = "Fail to execute application, please call IT support!!" & vbCrLf & _
                                        "程式執行失敗, 請洽IT人員處理"
            End Select
        '---- Start of Select Case Block ----
        On Error GoTo ExitHandler:
        Call HandleError(False, typErrInfo, , moAppLog, True)
    End If
End Sub
'================================================================================
' Sub: UpdateTblFviConfiValue()
'--------------------------------------------------------------------------------
' Description:  <Type your Sub description here...>
'--------------------------------------------------------------------------------
' Author:       Tony ， MXIC 2008/08/26
'================================================================================
Private Sub UpdateTblFviConfiValue()
On Error GoTo ExitHandler:
Dim sProcID As String
Dim typErrInfo As tErrInfo
Dim sTable As String
Dim sColumnValue As String
Dim sWhere  As String
Dim iIndex As Integer
Dim vCfgName    As Variant
Dim vCfgValue   As Variant
Dim vOrigValue As Variant  'Add by Sam on 20110214 for ReqNo:JC201100040

'----
' Init
'----
    sProcID = "UpdateTblFviConfiValue"
    Call LogProcIn(msMODULE_ID, sProcID, moAppLog)
    MousePointer = vbHourglass
'----
' Condition Checking
'----
    sTable = gsCAT_TBL_FVI_CONFI_VALUE
            
    With Me.spdCfgValue
        For iIndex = 1 To .DataRowCnt
            .Col = 1
            .Row = iIndex
            Call .GetText(miSPDCFGVALUE_CONFI_NAME, iIndex, vCfgName)
            Call .GetText(miSPDCFGVALUE_CONFI_VALUE, iIndex, vCfgValue)
 
              'Add by Sam start on 20110214 for ReqNo:JC201100040
            Call .GetText(miSPDCFGVALUE_ORIGINAL_VALUE, iIndex, vOrigValue)
            If vOrigValue <> vCfgValue Then
            'Add by Sam End on 20110214 for ReqNo:JC201100040
    
                sColumnValue = gsCAT_TFCV_CONFIVALUE & "='" & vCfgValue & "'"
                            
                'Add by Sam start on 20110214 for ReqNo:JC201100040,增加updatetime updateuser
                sColumnValue = sColumnValue & "," & _
                                gsCAT_TFCV_UPDATETIME & "= to_char(sysdate, 'YYYYMMDD HH24MISS')||'000' ," & _
                                gsCAT_TFCV_UPDATEUSERID & "='" & frmMain.UserName & "' "
                'Add by Sam End on 20110214 for ReqNo:JC201100040
                            
                            
                sWhere = gsCAT_TFCV_STAGE & "='" & Trim$(Me.cboStage.Text) & "' and " & _
                        gsCAT_TFCV_EQTYPE2 & "='" & Trim$(Me.cboEqType2.Text) & "' and " & _
                        gsCAT_TFCV_EQID & "='" & Trim$(Me.cboEqId.Text) & "' and " & _
                        gsCAT_TFCV_CONFINAME & "='" & vCfgName & "'"
                
                If UpdateRawSqlTxn(moAppLog, moFwWIP, moFwWF, moCwMbx, "CAT", sTable, sColumnValue, sWhere) <> 0 Then
                        Call RaiseError(glERR_FAILTOUPDATE, _
                                    FormatErrorText(gsETX_FAILTOUPDATE, "data to database!"))
                End If
                
            End If
        Next iIndex
    End With

    Call cboEqId_Click
'----
' Done
'----

ExitHandler:
    ' NOTE 1:
    ' MUST CALL GetErrInfo() here first before another action
    MousePointer = vbDefault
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
            Case glERR_FAILTOUPDATE
                typErrInfo.sUserText = typErrInfo.sErrDescription
            Case Else
                typErrInfo.sUserText = "Fail to execute application, please call IT support!!" & vbCrLf & _
                                        "程式執行失敗, 請洽IT人員處理"
            End Select
        '---- Start of Select Case Block ----
        On Error GoTo ExitHandler:
        Call HandleError(False, typErrInfo, , moAppLog, True)
    End If
End Sub
Private Sub spdCfgValue_EditChange(ByVal Col As Long, ByVal Row As Long)
    If Col = miSPDCFGVALUE_CONFI_VALUE Then
        With Me.spdCfgValue
            .Col = Col
            .Row = Row
            .Text = UCase(.Text)
        End With
    End If
End Sub
'================================================================================
' Sub: InitspdCfgValue()
'--------------------------------------------------------------------------------
' Description:  <Type your Sub description here...>
'--------------------------------------------------------------------------------
' Author:       Tony ，MXIC 2008/08/29
'================================================================================
Private Sub InitspdCfgValue()
On Error GoTo ExitHandler:
Dim sProcID As String
Dim typErrInfo As tErrInfo
'----
' Init
'----
    sProcID = "InitspdCfgValue"
    Call LogProcIn(msMODULE_ID, sProcID, moAppLog)

'----
' Condition Checking
'----
    ' <Put your condition checking codes here>...

'----
' Action
'----
    With Me.spdCfgValue
        .MaxRows = 0
        .MaxCols = 5 'Modify by Sam on 20110214 for ReqNo:JC201100040,4 -> 5
    
        Call .SetText(miSPDCFGVALUE_CONFI_NAME, 0, msSPDCFGVALUE_CONFI_NAME)
        Call .SetText(miSPDCFGVALUE_CONFI_VALUE, 0, msSPDCFGVALUE_CONFI_VALUE)
        Call .SetText(miSPDCFGVALUE_UPDATE_USER, 0, msSPDCFGVALUE_UPDATE_USER)
        Call .SetText(miSPDCFGVALUE_UPDATE_TIME, 0, msSPDCFGVALUE_UPDATE_TIME)
               
        'Add by Sam start on 20110214 for ReqNo:JC201100040
        Call .SetText(miSPDCFGVALUE_ORIGINAL_VALUE, 0, msSPDCFGVALUE_ORIGINAL_VALUE)
        .Col = miSPDCFGVALUE_ORIGINAL_VALUE
        .colHidden = True
        'Add by Sam End on 20110214 for ReqNo:JC201100040
               
        Call DisableColumn(Me.spdCfgValue, miSPDCFGVALUE_CONFI_NAME)
        Call DisableColumn(Me.spdCfgValue, miSPDCFGVALUE_UPDATE_USER)
        Call DisableColumn(Me.spdCfgValue, miSPDCFGVALUE_UPDATE_TIME)
        Call DisableColumn(Me.spdCfgValue, miSPDCFGVALUE_ORIGINAL_VALUE) 'Add by Sam on 20110214 for ReqNo:JC201100040
        
    End With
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
        Call HandleError(False, typErrInfo, , moAppLog, True)
    End If
End Sub
'================================================================================
' Function: DisableColumn()
'--------------------------------------------------------------------------------
' Description:  <Type your function description here...>
'--------------------------------------------------------------------------------
' Author:       Tony ，MXIC 2008/08/29
'================================================================================
Private Function DisableColumn(spd As fpSpread, lCol As Long) As Boolean
On Error GoTo ExitHandler:
Dim sProcID As String
Dim typErrInfo As tErrInfo
'----
' Init
'----
    sProcID = "DisableColumn"
    Call LogProcIn(msMODULE_ID, sProcID, moAppLog) '"Entering Function...", moAppLog, glLOG_PROC, msMODULE_ID, sProcID)

'----
' Condition Checking
'----
    ' <Put your condition checking codes here>...

'----
' Action
'----
    With spd
        .Col = lCol
        .BackColor = &HC0C0C0
        .Lock = True
    End With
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
    End If
End Function

