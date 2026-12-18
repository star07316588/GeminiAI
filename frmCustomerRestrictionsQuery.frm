Option Explicit
Private Const msMODULE_ID As String = "frmCustomerRestrictionsQuery"

'**********
' Variable Declaration
'**********
Private moCwMbx     As Object
Private moFwCAT     As Object
Private moFwWF      As Object
Private moFwWIP     As Object
Private moAppLog    As Object
Private moProRawSql As Object

Private moRawSql        As clsRawSql

Private msUserID As String
Private miResult    As String
Private msRuleName  As String
Private msMTTable As String

Private msRawSqlMailBox As String

'**********
' Constant Declaration;
'**********

Private Const msSpdList_IPN                             As String = "IPN"
Private Const msSpdList_Restrictions                As String = "客戶生產限制說明"
Private Const msSpdList_CustomLimit               As String = "有客戶生產限制"
Private Const msSpdList_SetResource             As String = "設定來源"
Private Const msSpdList_MTLocation             As String = "參數維護位置"
Private Const msSpdList_Parameter_Table              As String = "參數設定表格"
Private Const msSpdList_Process                As String = "限制生產流程"
Private Const msSpdList_Owner                As String = "Owner"
Private Const msSpdList_EDIT                As String = "修改"
Private Const msSpdList_Query                As String = "查詢"

Private Const miSpdList_IPN                            As Integer = 1
Private Const miSpdList_Restrictions               As Integer = 2
Private Const miSpdList_CustomLimit             As Integer = 3
Private Const miSpdList_SetResource             As Integer = 4
Private Const miSpdList_MTLocation             As Integer = 5
Private Const miSpdList_Parameter_Table     As Integer = 6
Private Const miSpdList_Process                     As Integer = 7
Private Const miSpdList_Owner                       As Integer = 8
Private Const miSpdList_EDIT                          As Integer = 9
Private Const miSpdList_Query                       As Integer = 10

Private Const miSpdList_MAXCOLS                 As Integer = 10

Public Property Set FwCATControl(oFwCAT As Object)
    On Error Resume Next
    Set moFwCAT = oFwCAT
End Property
Public Property Set FwWFControl(oFwWF As Object)
    On Error Resume Next
    Set moFwWF = oFwWF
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
Public Property Let RawSqlMailBox(sRawSqlMailBox As String)
    msRawSqlMailBox = sRawSqlMailBox
End Property

Public Property Let UserID(sUserID As String)
    msUserID = sUserID
End Property
Public Property Let RuleName(sRuleName As String)
    On Error Resume Next
    msRuleName = sRuleName
End Property
Public Property Get NodeKey() As String
    NodeKey = msMTTable
End Property

Public Property Get Result() As Integer
    Result = miResult
End Property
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
Dim lIdx As Long

Dim sSQL As String
Dim colRS As Collection

'----
' Init
'----
    sProcID = "Init"
    Init = True
    Call LogProcIn(msMODULE_ID, sProcID, moAppLog) '"Entering Function...", oLogCtrl, glLOG_PROC, msMODULE_ID, sProcID)
    msMTTable = ""
'----
' Condition Checking
'----

'----
' Action
'----
    With spdCriteria
        .MaxRows = 1
        .MaxCols = 3
        Call InitSpdCriteria(.MaxRows)
    End With
    
    With Me.spdList
        .MaxRows = 0
        .MaxCols = miSpdList_MAXCOLS
        
        .SetText miSpdList_IPN, 0, msSpdList_IPN
        .SetText miSpdList_Restrictions, 0, msSpdList_Restrictions
        .SetText miSpdList_CustomLimit, 0, msSpdList_CustomLimit
        .SetText miSpdList_SetResource, 0, msSpdList_SetResource
        .SetText miSpdList_MTLocation, 0, msSpdList_MTLocation
        .SetText miSpdList_Parameter_Table, 0, msSpdList_Parameter_Table
        .SetText miSpdList_Process, 0, msSpdList_Process
         .SetText miSpdList_Owner, 0, msSpdList_Owner
         .SetText miSpdList_EDIT, 0, msSpdList_EDIT
         .SetText miSpdList_Query, 0, msSpdList_Query
       
        .Col = -1
        .Row = -1
        .CellType = CellTypeStaticText
        .BackColor = &HC0C0C0
        
        For lIdx = 1 To .MaxCols
            .ColUserSortIndicator(lIdx) = ColUserSortIndicatorAscending
            .UserColAction = UserColActionSort
        Next lIdx
        
    End With
    
    Set moRawSql = New clsRawSql
    Set moRawSql.CwMbx = moCwMbx
    Set moRawSql.AppLog = moAppLog
    moRawSql.RawSqlMailBox = msRawSqlMailBox & ".RawSql_Reply"
    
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
        Call HandleError(True, typErrInfo, , moAppLog)
    End If
End Function


Private Sub cmdCancel_Click()
    miResult = 0
    Me.Hide
End Sub

Private Sub InitSpdCriteria(ByVal lRows As Long)
On Error GoTo ExitHandler:
Dim sProcID As String
Dim typErrInfo As tErrInfo

Dim sList As String
Dim lIdx As Long
Dim sSQL As String
Dim colRS As Collection

'----
' Init
'----
    sProcID = "InitSpdCriteria"
    Call LogProcIn(msMODULE_ID, sProcID, moAppLog) '"Entering Function...", oLogCtrl, glLOG_PROC, msMODULE_ID, sProcID)
    
    If lRows <= 0 Then GoTo ExitHandler
    
'----
' Condition Checking
'----

'----
' Action
'----
    With spdCriteria
        .Row = lRows
        .SetText 1, 0, "IPN"
        .SetText 2, 0, "客戶生產限制說明"
        .SetText 3, 0, "設定來源"
        
        .Col = 1
        .CellType = CellTypeEdit
        .Lock = False
        .ColWidth(1) = 30

        .Col = 2
        .CellType = CellTypeComboBox
        .TypeComboBoxEditable = False
        sList = "ALL"
        sSQL = "select distinct " & gsCAT_TCURS_RESTRICTIONS_DESC & " from " & gsCAT_TBL_CUSTOMER_RESTRICTIONS_SUM & " a " & _
                     " where a." & gsCAT_TCURS_DELETEFLAG & " = 'N' "
        Set colRS = moProRawSql.QueryDatabase(sSQL)
        For lIdx = 1 To colRS.Count
            sList = sList & Chr(9) & colRS.Item(lIdx).Item(gsCAT_TCURS_RESTRICTIONS_DESC)
        Next
        .TypeComboBoxList = sList
        .ColWidth(2) = 40
        .Col = 3
        .CellType = CellTypeComboBox
        .TypeComboBoxEditable = False
        sList = "ALL"
        sSQL = "select distinct " & gsCAT_TCURS_SETUP_RESOUCE & " from " & gsCAT_TBL_CUSTOMER_RESTRICTIONS_SUM & " a " & _
                     " where a." & gsCAT_TCURS_DELETEFLAG & " = 'N' "
        Set colRS = moProRawSql.QueryDatabase(sSQL)
        For lIdx = 1 To colRS.Count
            sList = sList & Chr(9) & colRS.Item(lIdx).Item(gsCAT_TCURS_SETUP_RESOUCE)
        Next
        .TypeComboBoxList = sList
        .ColWidth(3) = 20
        Call .SetCellBorder(0, 0, .MaxCols, .MaxRows, 15, -1, CellBorderStyleSolid)
'        Call ResizeSpdColumn(spdCriteria, moAppLog)
        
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
        Call HandleError(True, typErrInfo, , moAppLog)
    End If
End Sub

Private Sub cmdQuery_Click()
On Error GoTo ExitHandler:
    Dim sProcID As String
    Dim typErrInfo As tErrInfo
    
    Dim sSQL As String
    Dim colRS As Collection
    
    Dim lIndex As Long
    Dim lIdx As Long
        
    Dim vIPN As Variant
    Dim vRest As Variant
    Dim vResource As Variant
    Dim sCompare As String
    
    Dim colIPN As Collection
    Dim lCount As Long
    
    Dim vArray As Variant
    Dim iCnt As Integer
    Dim sArrayValue As String
    
    Dim sTable As String
    Dim sColumn As String
    Dim sValue As String
    Dim sColumn_2 As String
    Dim sValue_2 As String
    Dim colTemp As Collection
    
    Dim colProd As Collection
    Dim lProdCnt As Long
    Dim sSqlTemp As String
'----
' Init
'----
    sProcID = "cmdQuery_Click"
    Call LogProcIn(msMODULE_ID, sProcID, moAppLog) '"Entering Function...", oLogCtrl, glLOG_PROC, msMODULE_ID, sProcID)
    Screen.MousePointer = vbHourglass
    
    
    Me.spdList.MaxRows = 0
'----
' Condition Checking
'----

    
'----
' Action
'----
    With spdCriteria
        For lIndex = 1 To .MaxRows
            .GetText 1, lIndex, vIPN
            .GetText 2, lIndex, vRest
            .GetText 3, lIndex, vResource
            If vRest <> "" Or vResource <> "" Then
                sSQL = "select  distinct a." & gsCAT_TCURS_RESTRICTIONS_DESC & ",a." & gsCAT_TCURS_SETUP_RESOUCE & "  " & _
                             " , a." & gsCAT_TCURS_PARAMETER_MAINTAIN_LOCATION & ",a." & gsCAT_TCURS_PARAMETER_SETUP_TABLE & "  " & _
                             " , a." & gsCAT_TCURS_RESTRICTIONS_PROCESS & ",a." & gsCAT_TCURS_OWNER & "  " & _
                             " from " & gsCAT_TBL_CUSTOMER_RESTRICTIONS_SUM & " a " & _
                             " , " & gsCAT_TBL_CUSTOMER_RESTRICTIONS & " b " & _
                             " where a." & gsCAT_TCURS_DELETEFLAG & " = 'N' " & _
                             "  and  upper(a." & gsCAT_TCURS_PARAMETER_SETUP_TABLE & ")  = upper(b." & gsCAT_TCUR_TABLE_NAME & "(+))  "
                If vRest <> "" Then
                    sSQL = sSQL & " and a." & gsCAT_TCURS_RESTRICTIONS_DESC & " = decode('" & vRest & "','ALL',a." & gsCAT_TCURS_RESTRICTIONS_DESC & " ,'" & vRest & "' )  "
                End If
                If vResource <> "" Then
                    sSQL = sSQL & " and a." & gsCAT_TCURS_SETUP_RESOUCE & " = decode('" & vResource & "','ALL',a." & gsCAT_TCURS_SETUP_RESOUCE & " ,'" & vResource & "' )  "
                End If
                                
                Set colRS = moProRawSql.QueryDatabase(sSQL)
                If Trim(vIPN) = "" Then
                    With spdList
                        For lIdx = 1 To colRS.Count
                            .MaxRows = .MaxRows + 1
                            .SetText miSpdList_IPN, .MaxRows, "*"
                            .SetText miSpdList_Restrictions, .MaxRows, colRS.Item(lIdx).Item(gsCAT_TCURS_RESTRICTIONS_DESC)
                            .SetText miSpdList_CustomLimit, .MaxRows, "" 'colRS.Item(lIdx).Item(gsCAT_TCUR_IS_CUSTOMER_LIMIT)
                            .SetText miSpdList_SetResource, .MaxRows, colRS.Item(lIdx).Item(gsCAT_TCURS_SETUP_RESOUCE)
                            .SetText miSpdList_MTLocation, .MaxRows, colRS.Item(lIdx).Item(gsCAT_TCURS_PARAMETER_MAINTAIN_LOCATION)
                            .SetText miSpdList_Parameter_Table, .MaxRows, colRS.Item(lIdx).Item(gsCAT_TCURS_PARAMETER_SETUP_TABLE)
                            .SetText miSpdList_Process, .MaxRows, colRS.Item(lIdx).Item(gsCAT_TCURS_RESTRICTIONS_PROCESS)
                            .SetText miSpdList_Owner, .MaxRows, colRS.Item(lIdx).Item(gsCAT_TCURS_OWNER)
                            If colRS.Item(lIdx).Item(gsCAT_TCURS_PARAMETER_SETUP_TABLE) <> "" Then
                                .Col = miSpdList_EDIT
                                .Row = .MaxRows
                                .CellType = CellTypeButton
                                .TypeButtonText = "修改"
                                .Lock = False
                            End If
                        Next
                        Call .SetCellBorder(0, 0, .MaxCols, .MaxRows, 15, -1, CellBorderStyleSolid)
                        Call ResizeSpdColumn(spdList, moAppLog)
                    End With
                Else
                    sSQL = "SELECT COUNT(*) FROM " & gsCAT_TBL_IPN_MASTER & " a " & _
                                 " where  a." & gsCAT_TIM_DELETE_FLAG & "  = 'N'  " & _
                                 " AND a." & gsCAT_TIM_IPN & " like '" & Replace(vIPN, "*", "%") & "' "
                    Set colIPN = moProRawSql.QueryDatabase(sSQL)
                    If colIPN.Count > 0 Then
                        If Val(colIPN.Item(1).Item(1)) > 1000 Then
                            UtShowMsgBox "IPN:" & vIPN & " 資料超過1000個IPN,請增加過濾條件!"
                            GoTo nextsum
                        End If
                    End If
                    sSQL = "SELECT * FROM " & gsCAT_TBL_IPN_MASTER & " a " & _
                                 " where  a." & gsCAT_TIM_DELETE_FLAG & "  = 'N'  " & _
                                 " AND a." & gsCAT_TIM_IPN & " like '" & Replace(vIPN, "*", "%") & "' "
                    Set colIPN = moProRawSql.QueryDatabase(sSQL)
                    
                    sSQL = "select  distinct a." & gsCAT_TCURS_RESTRICTIONS_DESC & ",a." & gsCAT_TCURS_SETUP_RESOUCE & "  " & _
                                 " , a." & gsCAT_TCURS_PARAMETER_MAINTAIN_LOCATION & ",a." & gsCAT_TCURS_PARAMETER_SETUP_TABLE & "  " & _
                                 " , a." & gsCAT_TCURS_RESTRICTIONS_PROCESS & ",a." & gsCAT_TCURS_OWNER & "  " & _
                                 " , c." & gsCAT_TPRM_MAPPING_TABLE & " " & _
                                 " from " & gsCAT_TBL_CUSTOMER_RESTRICTIONS_SUM & " a " & _
                                 " , " & gsCAT_TBL_CUSTOMER_RESTRICTIONS & " b " & _
                                  " , " & gsCAT_TBL_PROD_RESTRICTIONS_MAPPING & " c " & _
                                " where a." & gsCAT_TCURS_DELETEFLAG & " = 'N' " & _
                                 "  and  upper(a." & gsCAT_TCURS_PARAMETER_SETUP_TABLE & ")  = upper(b." & gsCAT_TCUR_TABLE_NAME & "(+))  " & _
                                 "  and  upper(a." & gsCAT_TCURS_RESTRICTIONS_DESC & ")  = upper(c." & gsCAT_TPRM_RESTRICTIONS_DESC & "(+))  " & _
                                 "  and  upper(a." & gsCAT_TCURS_PARAMETER_SETUP_TABLE & ")  = upper(c." & gsCAT_TPRM_PARAMETER_SETUP_TABLE & "(+))  "
                                 
                    If vRest <> "" Then
                        sSQL = sSQL & " and a." & gsCAT_TCURS_RESTRICTIONS_DESC & " = decode('" & vRest & "','ALL',a." & gsCAT_TCURS_RESTRICTIONS_DESC & " ,'" & vRest & "' )  "
                    End If
                    If vResource <> "" Then
                        sSQL = sSQL & " and a." & gsCAT_TCURS_SETUP_RESOUCE & " = decode('" & vResource & "','ALL',a." & gsCAT_TCURS_SETUP_RESOUCE & " ,'" & vResource & "' )  "
                    End If
                    Set colRS = moProRawSql.QueryDatabase(sSQL)
                    
                    For lIdx = 1 To colRS.Count
                        If UCase(colRS.Item(lIdx).Item(gsCAT_TPRM_MAPPING_TABLE)) = UCase(gsCAT_TBL_IPN_MASTER) Then
                            sTable = colRS.Item(lIdx).Item(gsCAT_TCURS_PARAMETER_SETUP_TABLE)
'                            sColumn = colRS.Item(lIdx).Item(gsCAT_TPRM_PARAMETER_SETUP_COL_1_NAME)
'                            sValue = colRS.Item(lIdx).Item(gsCAT_TPRM_PARAMETER_SETUP_COL_1_VAULE)
'                            sColumn_2 = colRS.Item(lIdx).Item(gsCAT_TPRM_PARAMETER_SETUP_COL_2_NAME)
'                            sValue_2 = colRS.Item(lIdx).Item(gsCAT_TPRM_PARAMETER_SETUP_COL_2_VAULE)
'                            sCompare = colRS.Item(lIdx).Item(gsCAT_TPRM_COMPARE_CRITERIA)
                            
                            On Error Resume Next
                            For lCount = 1 To colIPN.Count
                                sSQL = "select  a." & gsCAT_TPRM_PARAMETER_SETUP_COL_1_NAME & ",a." & gsCAT_TPRM_PARAMETER_SETUP_COL_1_VAULE & "   " & _
                                            " , a." & gsCAT_TPRM_PARAMETER_SETUP_COL_2_NAME & ",a." & gsCAT_TPRM_PARAMETER_SETUP_COL_2_VAULE & "   " & _
                                            " ,a." & gsCAT_TPRM_MAPPING_COLUMN & "  ,a." & gsCAT_TPRM_COMPARE_CRITERIA & " " & _
                                            " from " & gsCAT_TBL_PROD_RESTRICTIONS_MAPPING & "  a " & _
                                            "  where  a." & gsCAT_TPRM_DELETEFLAG & " = 'N'  " & _
                                            "  and  upper(a." & gsCAT_TPRM_RESTRICTIONS_DESC & ") = upper('" & colRS.Item(lIdx).Item(gsCAT_TCURS_RESTRICTIONS_DESC) & "') " & _
                                            "  and upper(a." & gsCAT_TPRM_PARAMETER_SETUP_TABLE & ") = upper('" & colRS.Item(lIdx).Item(gsCAT_TCURS_PARAMETER_SETUP_TABLE) & "') " & _
                                            "  and upper(a." & gsCAT_TPRM_MAPPING_TABLE & ") = upper('" & colRS.Item(lIdx).Item(gsCAT_TPRM_MAPPING_TABLE) & "') "
                                Set colProd = moProRawSql.QueryDatabase(sSQL)
                                sSqlTemp = ""
                                For lProdCnt = 1 To colProd.Count
                                    sArrayValue = ""
                                    sColumn = colProd.Item(lProdCnt).Item(gsCAT_TPRM_PARAMETER_SETUP_COL_1_NAME)
                                    sValue = colProd.Item(lProdCnt).Item(gsCAT_TPRM_PARAMETER_SETUP_COL_1_VAULE)
                                    sColumn_2 = colProd.Item(lProdCnt).Item(gsCAT_TPRM_PARAMETER_SETUP_COL_2_NAME)
                                    sValue_2 = colProd.Item(lProdCnt).Item(gsCAT_TPRM_PARAMETER_SETUP_COL_2_VAULE)
                                    
                                    vArray = Split(Replace(colProd.Item(lProdCnt).Item(gsCAT_TPRM_MAPPING_COLUMN), "&", "+"), "+")
                                    For iCnt = LBound(vArray) To UBound(vArray)
                                        If Trim(vArray(iCnt)) <> "" Then
                                            sArrayValue = sArrayValue & colIPN.Item(lCount).Item(vArray(iCnt))
                                        End If
                                    Next
                                    If UCase(Trim(colProd.Item(lProdCnt).Item(gsCAT_TPRM_COMPARE_CRITERIA))) = UCase("like") Then
                                        sSqlTemp = sSqlTemp & " and decode('" & sValue & "','*','" & sArrayValue & "','" & sValue & "' )  like replace(" & sColumn & ",'*','%')   "
                                        If Replace(sColumn_2, "*", "") <> "" Then
                                            sSqlTemp = sSqlTemp & " and decode('" & sValue_2 & "','*','" & sArrayValue & "','" & sValue_2 & "' )  like replace(" & sColumn_2 & ",'*','%')   "
                                        End If
                                    Else
                                        sSqlTemp = sSqlTemp & " and " & sColumn & " = decode('" & sValue & "','*','" & sArrayValue & "','" & sValue & "' )  "
                                        If Replace(sColumn_2, "*", "") <> "" Then
                                            sSqlTemp = sSqlTemp & " and " & sColumn_2 & " = decode('" & sValue_2 & "','*','" & sArrayValue & "','" & sValue_2 & "' )  "
                                        End If
                                    End If
                                Next
                                
'                                sArrayValue = ""
'                                vArray = Split(Replace(colRS.Item(lIdx).Item(gsCAT_TPRM_MAPPING_COLUMN), "&", "+"), "+")
'                                For iCnt = LBound(vArray) To UBound(vArray)
'                                    If Trim(vArray(iCnt)) <> "" Then
'                                        sArrayValue = sArrayValue & colIPN.Item(lCount).Item(vArray(iCnt))
'                                    End If
'                                Next
                                If Err.Number = 0 Then
                                    sSQL = "select count(*) from " & sTable & " where  deleteflag  = 'N'  "
'                                    If UCase(Trim(sCompare)) = UCase("like") Then
'                                        sSQL = sSQL & " and decode('" & sValue & "','*','" & sArrayValue & "','" & sValue & "' )  like replace(" & sColumn & ",'*','%')   "
'                                        If Replace(sColumn_2, "*", "") <> "" Then
'                                            sSQL = sSQL & " and decode('" & sValue_2 & "','*','" & sArrayValue & "','" & sValue_2 & "' )  like replace(" & sColumn_2 & ",'*','%')   "
'                                        End If
'                                    Else
'                                        sSQL = sSQL & " and " & sColumn & " = decode('" & sValue & "','*','" & sArrayValue & "','" & sValue & "' )  "
'                                        If Replace(sColumn_2, "*", "") <> "" Then
'                                            sSQL = sSQL & " and " & sColumn_2 & " = decode('" & sValue_2 & "','*','" & sArrayValue & "','" & sValue_2 & "' )  "
'                                        End If
'                                    End If
                                    
                                    Set colTemp = moProRawSql.QueryDatabase(sSQL & " " & sSqlTemp)
                                    If Err.Number = 0 Then
                                        If colTemp.Count > 0 Then
                                            If Val(colTemp.Item(1).Item(1)) > 0 Then
                                                With spdList
                                                    .MaxRows = .MaxRows + 1
                                                    .SetText miSpdList_IPN, .MaxRows, colIPN.Item(lCount).Item(gsCAT_TIM_IPN)
                                                    .SetText miSpdList_Restrictions, .MaxRows, colRS.Item(lIdx).Item(gsCAT_TCURS_RESTRICTIONS_DESC)
                                                    .SetText miSpdList_CustomLimit, .MaxRows, "Y" 'colRS.Item(lIdx).Item(gsCAT_TCUR_IS_CUSTOMER_LIMIT)
                                                    .SetText miSpdList_SetResource, .MaxRows, colRS.Item(lIdx).Item(gsCAT_TCURS_SETUP_RESOUCE)
                                                    .SetText miSpdList_MTLocation, .MaxRows, colRS.Item(lIdx).Item(gsCAT_TCURS_PARAMETER_MAINTAIN_LOCATION)
                                                    .SetText miSpdList_Parameter_Table, .MaxRows, colRS.Item(lIdx).Item(gsCAT_TCURS_PARAMETER_SETUP_TABLE)
                                                    .SetText miSpdList_Process, .MaxRows, colRS.Item(lIdx).Item(gsCAT_TCURS_RESTRICTIONS_PROCESS)
                                                     .SetText miSpdList_Owner, .MaxRows, colRS.Item(lIdx).Item(gsCAT_TCURS_OWNER)
                                                    If colRS.Item(lIdx).Item(gsCAT_TCURS_PARAMETER_SETUP_TABLE) <> "" Then
                                                        .Col = miSpdList_EDIT
                                                        .Row = .MaxRows
                                                        .CellType = CellTypeButton
                                                        .TypeButtonText = "修改"
                                                        .Lock = False
                                                        .Col = miSpdList_Query
                                                        .Row = .MaxRows
                                                        .CellType = CellTypeButton
                                                        .TypeButtonText = "查詢"
                                                        .Lock = False
                                                    End If
                                                     
                                                End With
                                            Else
                                                With spdList
                                                    .MaxRows = .MaxRows + 1
                                                    .SetText miSpdList_IPN, .MaxRows, colIPN.Item(lCount).Item(gsCAT_TIM_IPN)
                                                    .SetText miSpdList_Restrictions, .MaxRows, colRS.Item(lIdx).Item(gsCAT_TCURS_RESTRICTIONS_DESC)
                                                    .SetText miSpdList_CustomLimit, .MaxRows, "N" 'colRS.Item(lIdx).Item(gsCAT_TCUR_IS_CUSTOMER_LIMIT)
                                                    .SetText miSpdList_SetResource, .MaxRows, colRS.Item(lIdx).Item(gsCAT_TCURS_SETUP_RESOUCE)
                                                    .SetText miSpdList_MTLocation, .MaxRows, colRS.Item(lIdx).Item(gsCAT_TCURS_PARAMETER_MAINTAIN_LOCATION)
                                                    .SetText miSpdList_Parameter_Table, .MaxRows, colRS.Item(lIdx).Item(gsCAT_TCURS_PARAMETER_SETUP_TABLE)
                                                    .SetText miSpdList_Process, .MaxRows, colRS.Item(lIdx).Item(gsCAT_TCURS_RESTRICTIONS_PROCESS)
                                                     .SetText miSpdList_Owner, .MaxRows, colRS.Item(lIdx).Item(gsCAT_TCURS_OWNER)
                                                    If colRS.Item(lIdx).Item(gsCAT_TCURS_PARAMETER_SETUP_TABLE) <> "" Then
                                                        .Col = miSpdList_EDIT
                                                        .Row = .MaxRows
                                                        .CellType = CellTypeButton
                                                        .TypeButtonText = "修改"
                                                        .Lock = False
                                                    End If
                                                     
                                                End With
                                            End If
                                        End If
                                    End If
                                End If
                                Err.Clear
                            Next
                            On Error GoTo ExitHandler:
                        End If
                    Next
                End If
                
            End If
nextsum:
        Next
    End With
    
    Call spdList.SetCellBorder(0, 0, spdList.MaxCols, spdList.MaxRows, 15, -1, CellBorderStyleSolid)
    Call ResizeSpdColumn(spdList, moAppLog)
    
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
    Screen.MousePointer = vbDefault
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
        Call HandleError(True, typErrInfo, , moAppLog)
    End If

End Sub

Private Sub cmdSelClear_Click()
'    On Error Resume Next
'    With Me.spdList
'        .Row = 1
'        Do While .Row <= .MaxRows
'            .Col = miSpdList_CHECK
'            .Text = ""
'            .Row = .Row + 1
'        Loop
'        .SetActiveCell 1, 1
'    End With

End Sub

Private Sub cmdSelectAll_Click()
'    On Error Resume Next
'    With Me.spdList
'        .Row = 1
'        Do While .Row <= .MaxRows
'            .Col = miSpdList_CHECK
'            If .Lock = False And .Text <> "1" Then .Text = "1"
'            .Row = .Row + 1
'        Loop
'    End With
End Sub

Private Sub spdCriteria_Advance(ByVal AdvanceNext As Boolean)
    With spdCriteria
        If AdvanceNext Then
            .MaxRows = .MaxRows + 1
            Call .SetCellBorder(0, 0, .MaxCols, .MaxRows, 15, -1, CellBorderStyleSolid)
            Call InitSpdCriteria(.MaxRows)
        Else
            If .MaxRows > 1 Then
                .MaxRows = .MaxRows - 1
                Call .SetCellBorder(0, 0, .MaxCols, .MaxRows, 15, -1, CellBorderStyleSolid)
            End If
        End If
    End With
End Sub

Private Sub spdList_ButtonClicked(ByVal Col As Long, ByVal Row As Long, ByVal ButtonDown As Integer)
On Error GoTo ExitHandler:
    Dim sProcID As String
    Dim typErrInfo As tErrInfo

Dim vMTTable As Variant
Dim vIPN As Variant
Dim vDesc As Variant

Dim sSQL As String
Dim colRS As Collection
Dim colTemp As Collection

    Dim sTable As String
    Dim sColumn As String
    Dim sValue As String
    Dim sColumn_2 As String
    Dim sValue_2 As String
    Dim sCompare As String
    Dim sMapColumn As String
    Dim sMapTable As String
     Dim sIPNValue As String
     Dim oFrm As Object
     Dim lIdx As Long
     Dim sSqlTemp As String
'----
' Init
'----
    sProcID = "spdList_ButtonClicked"
    Call LogProcIn(msMODULE_ID, sProcID, moAppLog) '"Entering Function...", oLogCtrl, glLOG_PROC, msMODULE_ID, sProcID)
    Screen.MousePointer = vbHourglass
        
'----
' Condition Checking
'----

    
'----
' Action
'----

    If Col = miSpdList_EDIT Then
        With spdList
            .GetText miSpdList_Parameter_Table, Row, vMTTable
            If vMTTable <> "" Then
                msMTTable = CStr(vMTTable)
                Call cmdCancel_Click
            End If
        End With
    ElseIf Col = miSpdList_Query Then
        With spdList
            .GetText miSpdList_IPN, Row, vIPN
            .GetText miSpdList_Restrictions, Row, vDesc
            .GetText miSpdList_Parameter_Table, Row, vMTTable
            
            sSQL = "select a." & gsCAT_TPRM_PARAMETER_SETUP_TABLE & ", a." & gsCAT_TPRM_PARAMETER_SETUP_COL_1_NAME & ",a." & gsCAT_TPRM_PARAMETER_SETUP_COL_1_VAULE & " " & _
                        ", a." & gsCAT_TPRM_PARAMETER_SETUP_COL_2_NAME & " ,a." & gsCAT_TPRM_PARAMETER_SETUP_COL_2_VAULE & " " & _
                        ", a." & gsCAT_TPRM_MAPPING_TABLE & " ,a." & gsCAT_TPRM_MAPPING_COLUMN & ",a." & gsCAT_TPRM_COMPARE_CRITERIA & " " & _
                        " from " & gsCAT_TBL_PROD_RESTRICTIONS_MAPPING & " a " & _
                        " where a." & gsCAT_TPRM_DELETEFLAG & " = 'N' " & _
                        " and UPPER(a." & gsCAT_TPRM_RESTRICTIONS_DESC & ") = UPPER('" & CStr(vDesc) & "') " & _
                        " and UPPER(a." & gsCAT_TPRM_PARAMETER_SETUP_TABLE & ") = UPPER('" & CStr(vMTTable) & "') "
                        
            Set colRS = moProRawSql.QueryDatabase(sSQL)
            If colRS.Count > 0 Then
                sSqlTemp = ""
                For lIdx = 1 To colRS.Count
                    sTable = colRS.Item(lIdx).Item(gsCAT_TPRM_PARAMETER_SETUP_TABLE)
                    sColumn = colRS.Item(lIdx).Item(gsCAT_TPRM_PARAMETER_SETUP_COL_1_NAME)
                    sValue = colRS.Item(lIdx).Item(gsCAT_TPRM_PARAMETER_SETUP_COL_1_VAULE)
                    sColumn_2 = colRS.Item(lIdx).Item(gsCAT_TPRM_PARAMETER_SETUP_COL_2_NAME)
                    sValue_2 = colRS.Item(lIdx).Item(gsCAT_TPRM_PARAMETER_SETUP_COL_2_VAULE)
                    sCompare = colRS.Item(lIdx).Item(gsCAT_TPRM_COMPARE_CRITERIA)
                    sMapColumn = colRS.Item(lIdx).Item(gsCAT_TPRM_MAPPING_COLUMN)
                    sMapTable = colRS.Item(lIdx).Item(gsCAT_TPRM_MAPPING_TABLE)
                    
                    If UCase(sMapTable) = UCase(gsCAT_TBL_IPN_MASTER) Then
                        sIPNValue = ""
                        sSQL = "select  " & Replace(Replace(sMapColumn, "&", "+"), "+", "||") & "   from " & gsCAT_TBL_IPN_MASTER & " " & _
                                    " where  " & gsCAT_TIM_DELETE_FLAG & " ='N' " & _
                                    " and " & gsCAT_TIM_IPN & " ='" & CStr(vIPN) & "'  "
                        Set colTemp = moProRawSql.QueryDatabase(sSQL)
                        If colTemp.Count > 0 Then
                            sIPNValue = colTemp.Item(1).Item(1)
                        End If
                        
                        sSQL = "select * from " & sTable & " where  deleteflag  = 'N'  "
                        If UCase(Trim(sCompare)) = UCase("like") Then
                            sSqlTemp = sSqlTemp & " and decode('" & sValue & "','*','" & sIPNValue & "','" & sValue & "' )  like replace(" & sColumn & ",'*','%')   "
                            If Replace(sColumn_2, "*", "") <> "" Then
                                sSqlTemp = sSqlTemp & " and decode('" & sValue_2 & "','*','" & sIPNValue & "','" & sValue_2 & "' )  like replace(" & sColumn_2 & ",'*','%')   "
                            End If
                        Else
                            sSqlTemp = sSqlTemp & " and " & sColumn & " = decode('" & sValue & "','*','" & sIPNValue & "','" & sValue & "' )  "
                            If Replace(sColumn_2, "*", "") <> "" Then
                                sSqlTemp = sSqlTemp & " and " & sColumn_2 & " = decode('" & sValue_2 & "','*','" & sIPNValue & "','" & sValue_2 & "' )  "
                            End If
                        End If
                    End If
                Next
                
                If sSqlTemp <> "" Then
                    Set colTemp = moProRawSql.QueryDatabase(sSQL & " " & sSqlTemp)
                    
                    Set oFrm = New frmConfirmList
                    With oFrm
                        Set .CwMbxControl = moCwMbx
                        Set .FwCATControl = moFwCAT
                        Set .MainTraceLog = moAppLog
                        Set .FwWIPControl = moFwWIP
                        Set .FwWFControl = moFwWF
                        Set .ProRawSql = moProRawSql
                        
                        .sSourceTable = sTable
                        Set .DataCollection = colTemp
                        .RuleName = "CustomerRestrictionsQuery"
                        
                        .Init
                        .Show vbModal
                        
                    End With
                End If
            End If
        End With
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
    Screen.MousePointer = vbDefault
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
        Call HandleError(True, typErrInfo, , moAppLog)
    End If
End Sub
