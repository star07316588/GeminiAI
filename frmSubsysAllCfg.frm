Option Explicit

Private Const msMODULE_ID As String = "frmSubsysAllCfg"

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
Private moProRawSql As Object
Private miQueryRow  As Integer

'**********
' Constant Declaration
'**********
Private Const msSPDALLCFG_CONFI_NAME          As String = "ConfiName"
Private Const msSPDALLCFG_CONFI_DESC          As String = "ConfiDesc"
Private Const msSPDALLCFG_CREATE_USER         As String = "CreateUser"
Private Const msSPDALLCFG_CREATE_TIME         As String = "CreateTime"

Private Const miSPDALLCFG_CONFI_NAME          As Integer = 2
Private Const miSPDALLCFG_CONFI_DESC          As Integer = 3
Private Const miSPDALLCFG_CREATE_USER         As Integer = 4
Private Const miSPDALLCFG_CREATE_TIME         As Integer = 5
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
' Function: GetCfgList()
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
'
'================================================================================
Private Function GetCfgList() As Boolean
On Error GoTo ExitHandler:
Dim sProcID As String
Dim typErrInfo As tErrInfo
Dim colRaws As Collection
Dim oRaws As Object
Dim sTable As String
Dim sColumn As String
Dim sWhere As String
Dim sValue As String
Dim sSQL As String
'----
' Init
'----
    sProcID = "GetCfgList"
    Call LogProcIn(msMODULE_ID, sProcID, moAppLog)
    GetCfgList = True
'----
' Condition Checking
'----
    With Me.spdAllCfg
        .MaxRows = 0
    End With
'----
' Action
'----
    sTable = gsCAT_TBL_SUBSYS_CONFI_LIST
    sColumn = "UPPER(" & gsCAT_TSCT_CONFI_NAME & ")," & _
              gsCAT_TSCT_CONFI_DESC & "," & _
              gsCAT_TSCT_CREATE_USERID & "," & _
              gsCAT_TSCT_CREATE_TIME
    sWhere = gsCAT_TSCT_STAGE & "='" & Trim$(Me.cboStage.Text) & "' and " & _
             gsCAT_TSCT_DELETE_FLAG & "='N'"
    
    sSQL = "select " & sColumn & " from " & sTable & " where " & sWhere
    sSQL = sSQL & " order by " & gsCAT_TSCT_CREATE_TIME
    Set colRaws = moProRawSql.QueryDatabase(sSQL)
    If colRaws Is Nothing Then
        Call RaiseError(glERR_INVALIDOBJECT, _
                    FormatErrorText(gsETX_INVALIDOBJECT, "Collection"))
    End If
    
    If colRaws.Count <> 0 Then
        With Me.spdAllCfg
            For Each oRaws In colRaws
                .MaxRows = .MaxRows + 1

                Call .SetText(1, .MaxRows, 0)
                Call .SetText(miSPDALLCFG_CONFI_NAME, .MaxRows, oRaws.Item(1))
                
                sValue = oRaws.Item(2)
                If InStr(1, sValue, "功\") > 0 Then sValue = Replace(sValue, "功\", "功")
                If InStr(1, sValue, "\\") > 0 Then sValue = Replace(sValue, "\\", "\")
                Call .SetText(miSPDALLCFG_CONFI_DESC, .MaxRows, sValue)
                
                Call .SetText(miSPDALLCFG_CREATE_USER, .MaxRows, oRaws.Item(3))
                Call .SetText(miSPDALLCFG_CREATE_TIME, .MaxRows, oRaws.Item(4))
                Call DisableCell(Me.spdAllCfg, miSPDALLCFG_CONFI_NAME, .MaxRows)
                Call DisableCell(Me.spdAllCfg, miSPDALLCFG_CONFI_DESC, .MaxRows)
            Next oRaws
            
            Call .SetCellBorder(0, 0, .MaxCols, .MaxRows, 15, -1, CellBorderStyleSolid)
        End With
        miQueryRow = colRaws.Count
    Else
        miQueryRow = 0
    End If

    Call ResizeSpdColumn(Me.spdAllCfg, moAppLog)

    Me.cmdRemove.Enabled = False
    Me.cmdSave.Enabled = False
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
Dim colStage As Collection
Dim vStage   As Variant
'----
' Init
'----
    sProcID = "Init"
    Init = True
    Call LogProcIn(msMODULE_ID, sProcID, moAppLog) '"Entering Function...", oLogCtrl, glLOG_PROC, msMODULE_ID, sProcID)

'----
' Condition Checking
'----
    ' <Put your condition checking codes here>...

'----
' Action
'----
    Call InitspdAllCfg
    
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
        Call HandleError(True, typErrInfo, , moAppLog)
    End If
End Function
'================================================================================
' Sub: InitspdAllCfg()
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
' [REV 01] <AuthorName>, <CompanyName> <YYYY/MM/DD>
' 1) <Description goes here...>
'    <Line 2...>
'
' [REV 02] <AuthorName>, <CompanyName> <YYYY/MM/DD>
' 1) <Description goes here...>
'    <Line 2...>
'
'================================================================================
Private Sub InitspdAllCfg()
On Error GoTo ExitHandler:
Dim sProcID As String
Dim typErrInfo As tErrInfo
Dim lCol As Long
Dim sSysTime As String
'----
' Init
'----
    sProcID = "InitspdAllCfg"
    Call LogProcIn(msMODULE_ID, sProcID, moAppLog)

'----
' Condition Checking
'----
    ' <Put your condition checking codes here>...

'----
' Action
'----
    'Get System Time
    sSysTime = GetSystemTime(moAppLog, moFwWIP, moFwWF, moCwMbx)
    
    With Me.spdAllCfg
        .MaxRows = 1
        .MaxCols = 5
    
        Call .SetText(miSPDALLCFG_CONFI_NAME, 0, msSPDALLCFG_CONFI_NAME)
        Call .SetText(miSPDALLCFG_CONFI_DESC, 0, msSPDALLCFG_CONFI_DESC)
        Call .SetText(miSPDALLCFG_CREATE_USER, 0, msSPDALLCFG_CREATE_USER)
        Call .SetText(miSPDALLCFG_CREATE_TIME, 0, msSPDALLCFG_CREATE_TIME)
               
        Call DisableColumn(Me.spdAllCfg, miSPDALLCFG_CREATE_USER)
        Call DisableColumn(Me.spdAllCfg, miSPDALLCFG_CREATE_TIME)
        
        .Col = 1
        .CellType = CellTypeCheckBox
        .ColHeaderDisplay = DispBlank
        .TypeCheckCenter = True
        .Value = 1
        
        .Col = miSPDALLCFG_CREATE_USER
        .Value = frmMain.UserName
        
        .Col = miSPDALLCFG_CREATE_TIME
        .Value = sSysTime
        
        .ProcessTab = True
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
' Author:       Ivan, CIT 2002-04-08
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
'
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
' Function: DisableCell()
'--------------------------------------------------------------------------------
' Description:  <Type your function description here...>
'--------------------------------------------------------------------------------
' Author:       Ivan, CIT 2002-04-08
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
'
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



Private Sub cboStage_Click()
    Call GetCfgList
End Sub


Private Sub cmdCancel_Click()
    Me.Hide
End Sub

Private Sub cmdRemove_Click()
    Call DeleteTblsubsysConfiList
End Sub

Private Sub cmdSave_Click()
    MousePointer = vbHourglass
    Call InsertTblsubsysConfiList
    MousePointer = vbDefault
End Sub

'================================================================================
' Sub: InsertTblsubsysConfiList()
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
' [REV 01] <AuthorName>, <CompanyName> <YYYY/MM/DD>
' 1) <Description goes here...>
'    <Line 2...>
'
' [REV 02] <AuthorName>, <CompanyName> <YYYY/MM/DD>
' 1) <Description goes here...>
'    <Line 2...>
'
'================================================================================
Private Sub InsertTblsubsysConfiList()
On Error GoTo ExitHandler:
Dim sProcID As String
Dim typErrInfo As tErrInfo
Dim sTable As String
Dim sColumn As String
Dim sValue As String
Dim sSysTime  As String
Dim lRow As Long
Dim vCfgName As Variant
Dim vCfgDesc As Variant
Dim vCrtUser As Variant
Dim vCrtTime As Variant
Dim vChk     As Variant
Dim sErrRow As String
Dim sSQL As String
'----
' Init
'----
    sProcID = "InsertTblsubsysConfiList"
    Call LogProcIn(msMODULE_ID, sProcID, moAppLog)
'----
' Condition Checking
'----
    If Len(Trim(Me.cboStage.Text)) = 0 Then
        Call UtShowMsgBox("Please select stage!!")
        GoTo ExitHandler
    End If

    With Me.spdAllCfg
        vChk = 0
        For lRow = 1 To .DataRowCnt
            .Col = 1
            .Row = lRow
            If .Text = "1" Then
                Call .GetText(miSPDALLCFG_CONFI_NAME, lRow, vCfgName)
                If Len(Trim$(CStr(vCfgName))) = 0 Then
                    Call UtShowMsgBox("Please input config name!!")
                    GoTo ExitHandler
                End If
                vChk = 1
            End If
        Next lRow
        If vChk = 0 Then
            Call UtShowMsgBox("Please check up the CheckBox!")
            GoTo ExitHandler
        End If
    End With
'----
' Action
'----
    sTable = gsCAT_TBL_SUBSYS_CONFI_LIST

    sColumn = gsCAT_TSCT_STAGE & "," & _
              gsCAT_TSCT_CONFI_NAME & "," & _
              gsCAT_TSCT_CONFI_DESC & "," & _
              gsCAT_TSCT_CREATE_USERID & "," & _
              gsCAT_TSCT_CREATE_TIME & "," & _
              gsCAT_TSCT_DELETE_FLAG
        
    With Me.spdAllCfg
        If miQueryRow < .DataRowCnt Then
'            For lRow = miQueryRow + 1 To .DataRowCnt
'                Call .GetText(1, lRow, vChk)
'                If vChk <> 1 Then
'                    Call UtShowMsgBox("Please check up the CheckBox!")
'                    GoTo ExitHandler
'                End If
'            Next lRow
            
            For lRow = miQueryRow + 1 To .DataRowCnt
                Call .GetText(1, lRow, vChk)
                If vChk = 1 Then
                    Call .GetText(miSPDALLCFG_CONFI_NAME, lRow, vCfgName)
                    Call .GetText(miSPDALLCFG_CONFI_DESC, lRow, vCfgDesc)
                    Call .GetText(miSPDALLCFG_CREATE_USER, lRow, vCrtUser)
                    Call .GetText(miSPDALLCFG_CREATE_TIME, lRow, vCrtTime)
                    '取代 ', ", \, 功
                    If InStr(1, vCfgDesc, Chr(39)) > 0 Then vCfgDesc = Replace(vCfgDesc, Chr(39), "'||chr(39)||'")
                    If InStr(1, vCfgDesc, Chr(34)) > 0 Then vCfgDesc = Replace(vCfgDesc, Chr(34), "'||chr(34)||'")
                    If InStr(1, vCfgDesc, Chr(92)) > 0 Then vCfgDesc = Replace(vCfgDesc, Chr(92), "'||chr(92)||'")
                    If InStr(1, vCfgDesc, Chr(42332)) > 0 Then vCfgDesc = Replace(vCfgDesc, Chr(42332), "'||chr(42332)||'")

                    sValue = "'" & Trim$(Me.cboStage.Text) & "'," & _
                            "'" & vCfgName & "'," & _
                            "'" & vCfgDesc & "'," & _
                            "'" & vCrtUser & "'," & _
                            "'" & vCrtTime & "'," & _
                            "'N'"

                    'Insert data to database
                    sSQL = "INSERT INTO " & sTable & " ( " & sColumn & " ) VALUES ( " & sValue & " ) "
                    On Error Resume Next
                    Call moProRawSql.QueryDatabase(sSQL)
                    If Err.Number <> 0 Then
                        sErrRow = sErrRow & CStr(lRow) & ","
                        Err.Clear
                    Else
                        .SetText 1, lRow, "0"
                        Call DisableCell(Me.spdAllCfg, miSPDALLCFG_CONFI_NAME, lRow)
                        Call DisableCell(Me.spdAllCfg, miSPDALLCFG_CONFI_DESC, lRow)
                    End If
                    On Error GoTo ExitHandler
                    
                End If
            Next lRow
        End If
    End With
    If sErrRow <> "" Then
        UtShowMsgBox FormatErrorText(gsETX_FAILTOINSERT, "data to database!") & vbNewLine & "ROW:" & Left(sErrRow, Len(sErrRow) - 1)
    Else
        Call cboStage_Click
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
' Sub: DeleteTblsubsysConfiList()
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
' [REV 01] <AuthorName>, <CompanyName> <YYYY/MM/DD>
' 1) <Description goes here...>
'    <Line 2...>
'
' [REV 02] <AuthorName>, <CompanyName> <YYYY/MM/DD>
' 1) <Description goes here...>
'    <Line 2...>
'
'================================================================================
Private Sub DeleteTblsubsysConfiList()
On Error GoTo ExitHandler:
Dim sProcID As String
Dim typErrInfo As tErrInfo
Dim sTable As String
Dim sSysTime  As String
Dim lRow As Long
Dim vCfgName As Variant
Dim vCfgDesc As Variant
Dim vCrtUser As Variant
Dim vCrtTime As Variant
Dim vChk     As Variant
Dim sColumnValue  As String
Dim sWhere   As String
'----
' Init
'----
    sProcID = "DeleteTblsubsysConfiList"
    Call LogProcIn(msMODULE_ID, sProcID, moAppLog)
'----
' Condition Checking
'----
    If Len(Trim(Me.cboStage.Text)) = 0 Then
        Call UtShowMsgBox("Please select stage!!")
        GoTo ExitHandler
    End If
'----
' Action
'----
    sTable = gsCAT_TBL_SUBSYS_CONFI_LIST
        
    With Me.spdAllCfg
        For lRow = 1 To miQueryRow
            Call .GetText(1, lRow, vChk)
            If vChk = 1 Then
                Call .GetText(miSPDALLCFG_CONFI_NAME, lRow, vCfgName)
                Call .GetText(miSPDALLCFG_CONFI_DESC, lRow, vCfgDesc)
                Call .GetText(miSPDALLCFG_CREATE_USER, lRow, vCrtUser)
                Call .GetText(miSPDALLCFG_CREATE_TIME, lRow, vCrtTime)
            
                sColumnValue = gsCAT_TSCT_DELETE_FLAG & "='Y'"
                                    
                sWhere = gsCAT_TSCT_STAGE & "='" & Trim$(Me.cboStage.Text) & "' and " & _
                        "UPPER(" & gsCAT_TSCT_CONFI_NAME & ")='" & vCfgName & "' and " & _
                        gsCAT_TSCT_CREATE_USERID & "='" & vCrtUser & "' and " & _
                        gsCAT_TSCT_CREATE_TIME & "='" & vCrtTime & "' and " & _
                        gsCAT_TSCT_DELETE_FLAG & "='N'"

                'Modify data
                Call moProRawSql.QueryDatabase("update " & sTable & " set " & sColumnValue & " where " & sWhere)
            
                sWhere = Replace(sWhere, gsCAT_TSCT_DELETE_FLAG & "='N'", gsCAT_TSCT_DELETE_FLAG & "='Y'")
            
                'Delete data to database
                Call moProRawSql.QueryDatabase("delete from " & sTable & " where " & sWhere)
                
            End If
        Next lRow
    End With

    Call cboStage_Click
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
            Case glERR_INVALIDOBJECT, glERR_FAILTOUPDATE, glERR_FAILTODELETE
                typErrInfo.sUserText = typErrInfo.sErrDescription
            Case glERR_FAILTODELETE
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
' Sub: spdAllCfg_ButtonClicked()
'--------------------------------------------------------------------------------
' Description:  <Type your Sub description here...>
'--------------------------------------------------------------------------------
' Author:       Ivan, CIT 2002/10/30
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
Private Sub spdAllCfg_ButtonClicked(ByVal Col As Long, ByVal Row As Long, ByVal ButtonDown As Integer)
On Error GoTo ExitHandler:
Dim sProcID As String
Dim typErrInfo As tErrInfo
Dim bIsEnableSave   As Boolean
Dim bIsEnableDelete As Boolean
Dim lRow            As Long
'----
' Init
'----
    sProcID = "spdAllCfg_ButtonClicked"
    Call LogProcIn(msMODULE_ID, sProcID, moAppLog)
    bIsEnableSave = False
    bIsEnableDelete = False
'----
' Condition Checking
'----
    If Not (Col = 1 And Row <> 0) Then
        GoTo ExitHandler
    End If
'----
' Action
'----
    With Me.spdAllCfg
        If miQueryRow < .DataRowCnt Then
            For lRow = miQueryRow + 1 To .DataRowCnt
                .Col = 1
                .Row = lRow
                If .Value = 1 Then
                    bIsEnableSave = True
                    Exit For
                End If
            Next lRow
        End If
        If bIsEnableSave Then
            Me.cmdSave.Enabled = True
        Else
            Me.cmdSave.Enabled = False
        End If
        For lRow = 1 To miQueryRow
            .Col = 1
            .Row = lRow
            If .Value = 1 Then
                bIsEnableDelete = True
                Exit For
            End If
        Next lRow
        If bIsEnableDelete Then
            Me.cmdRemove.Enabled = True
        Else
            Me.cmdRemove.Enabled = False
        End If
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

Private Sub spdAllCfg_EditChange(ByVal Col As Long, ByVal Row As Long)
    If Col = miSPDALLCFG_CONFI_NAME Then
        With Me.spdAllCfg
            .Col = Col
            .Row = Row
            .Text = UCase(.Text)
        End With
    End If
End Sub

Private Sub spdAllCfg_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        With Me.spdAllCfg
            .MaxRows = .DataRowCnt + 1
            Call .SetCellBorder(0, 0, .MaxCols, .MaxRows, 15, -1, CellBorderStyleSolid)
            Call .SetText(1, .MaxRows, 1)
        End With
        Call ResizeSpdColumn(Me.spdAllCfg, moAppLog)
    End If
End Sub


