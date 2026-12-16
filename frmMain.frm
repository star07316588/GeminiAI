Option Explicit

Private moAppLog As clsLogTraceMsg
Private Const msMODULE_ID As String = "frmMain"

'Ini File
Private Const msMainIniPath             As String = "\AutoCPLotStartServer.ini"
Const MAX_PATH = 260
Const TH32CS_SNAPPROCESS = 2&
Private Type PROCESSENTRY32
    lSize            As Long
    lUsage           As Long
    lProcessId       As Long
    lDefaultHeapId   As Long
    lModuleId        As Long
    lThreads         As Long
    lParentProcessId As Long
    lPriClassBase    As Long
    lFlags           As Long
    sExeFile         As String * MAX_PATH
End Type

Private Declare Function CreateToolhelpSnapshot Lib "kernel32" _
    Alias "CreateToolhelp32Snapshot" (ByVal lFlags As Long, _
    ByVal lProcessId As Long) As Long
    
Private Declare Function ProcessFirst Lib "kernel32" _
    Alias "Process32First" (ByVal hSnapshot As Long, _
    uProcess As PROCESSENTRY32) As Long
    
Private Declare Function ProcessNext Lib "kernel32" _
    Alias "Process32Next" (ByVal hSnapshot As Long, _
    uProcess As PROCESSENTRY32) As Long

Private Sub cmdConnect_Click()
On Error GoTo ExitHandler:
 Dim sProcID As String
 sProcID = "Connect"
 Dim typErrInfo As tErrInfo
 Dim oLogCtrl As clsLogTraceMsg
 
    Me.StatusBar1.SimpleText = "Connect CwMbx"
    With Me.CwMbx1
        .HostName = Trim(Me.txtHostName.Text)
        .MbxName = Trim(Me.txtMBXName.Text)
        .ServerName = Trim(Me.txtPCMBXSrvName.Text)
        .Connect
    End With
    
    Me.StatusBar1.SimpleText = "Initialize FwOPR"
    Me.FwOPR1.Initialize Trim(Me.txtHostName.Text), Trim(Me.txtMBXName.Text), Trim(Me.txtPCMBXSrvName.Text)
'    Me.FwOPR1.Login Me.txtUserName, Me.txtPassword
    If chkFwWF.Value = 1 Then
        Me.StatusBar1.SimpleText = "Initialize FwWF"
        Me.FwWF1.Initialize Trim(Me.txtHostName.Text), Trim(Me.txtMBXName.Text), Trim(Me.txtPCMBXSrvName.Text)
    Else
        Me.FwWF1.ClientID = "test123"
        If Me.chkFwMDL.Value = 1 Then
            Me.StatusBar1.SimpleText = "Initialize FwMDL"
            Me.FwMDL1.Initialize Trim(Me.txtHostName.Text), Trim(Me.txtMBXName.Text), Trim(Me.txtPCMBXSrvName.Text)
        End If
        If Me.chkFwPRP.Value = 1 Then
            Me.StatusBar1.SimpleText = "Initialize FwPRP"
            Me.FwPRP1.Initialize Trim(Me.txtHostName.Text), Trim(Me.txtMBXName.Text), Trim(Me.txtPCMBXSrvName.Text)
        End If
        If Me.chkFwWIP.Value = 1 Then
            Me.StatusBar1.SimpleText = "Initialize FwWIP"
            Me.FwWIP1.Initialize Trim(Me.txtHostName.Text), Trim(Me.txtMBXName.Text), Trim(Me.txtPCMBXSrvName.Text)
        End If
    End If

    Me.StatusBar1.SimpleText = "Initialize Log Control"
    Set moAppLog = New clsLogTraceMsg
    moAppLog.ClientID = FwWF1.ClientID '"AutoCPLotStartServer" & "_"
    Dim sLogDir As String
    'sLogDir = "C:\FwClient"
    sLogDir = ".\"
   
    Call moAppLog.Init(sLogPath:=sLogDir, sLogModule:="AutoCPLotStartServer", lAutoWrapBorder:=115)
    
    moAppLog.LogLevel = 4
    Me.cmdConnect.Enabled = False
    
    Call ProRawSQL1.Initialize(Me.CwMbx1, _
            Me.FwWF1.ClientID & ".ProRawSql_Reply", _
            "C:\Rawsql.ini", _
            300)
    
    Me.cmdRun(0).Enabled = True
    Me.cmdRun(1).Enabled = True
    
    If Me.chkFwWIP.Value = 1 Or Me.chkFwWF.Value = 1 Then
        Me.cmdRun(2).Enabled = True
    End If
    
    'Me.cmdRun(3).Enabled = True
    
    Me.cmdWsTrackLot.Enabled = True
    
    cmdRun(0).Enabled = True
    cmdRun(0).Visible = True
    Me.StatusBar1.SimpleText = "Connected"
     
    'ADD BY RUBIO ON 20240927 #193625 自動轉帳-建立自動重啟及自動重啟的Re-try機制- AutoCPLotStartServer，自動SERVER 登入
    If cmdRun(0).Enabled = True Then
        Timer2.Enabled = True
        Timer2.Interval = 10000
    End If
    
ExitHandler:
    Call GetErrInfo(msMODULE_ID, sProcID, typErrInfo, Erl)
    Call LogProcOut(msMODULE_ID, sProcID, typErrInfo, oLogCtrl)
ErrorHandler:
    If typErrInfo.lErrNumber Then
        On Error GoTo ExitHandler:
        'ADD BY RUBIO ON 20240927 #193625 自動轉帳-建立自動重啟及自動重啟的Re-try機制- AutoCPLotStartServer
        Call Restart
    End If
End Sub

Private Sub cmdRun_Click(Index As Integer)
On Error GoTo ExitHandler:

    Dim mfrmMain As Form
    Dim sRuleName As String
    Dim sProcID  As String
    sRuleName = "AutoCPLotStart"
    sProcID = "Run"
    Dim typErrInfo As tErrInfo
    Dim oLogCtrl As clsLogTraceMsg
    
    If Index = 0 Then
        Set mfrmMain = New frmCPLotStartServer
'    ElseIf Index = 1 Then
'        Set mfrmMain = New frmFTScheduleAlarm
'    ElseIf Index = 2 Then
'        Set mfrmMain = New frmLotHisQuery
'    ElseIf Index = 3 Then
'        Set mfrmMain = New frmWSDailySkd
'    ElseIf Index = 4 Then
'        Set mfrmMain = New frmUpdateTestSum
'        sRuleName = "UpdateWsTestSum"
    End If
    
    Load mfrmMain
    With mfrmMain
       Set .FwMDLControl = Me.FwMDL1
       Set .FwWIPControl = Me.FwWIP1
       Set .FwOPRControl = Me.FwOPR1
       Set .FwPRPControl = Me.FwPRP1
       Set .FwWFControl = Me.FwWF1
       'Set .FwCATControl = moFwCAT
       Set .MainTraceLog = moAppLog
       Set .CwMbxControl = Me.CwMbx1
       Set .ProRawSqlControl = Me.ProRawSQL1
'           .RuleName = "FTS"
           .RuleName = sRuleName
           .AutoConnection = Val(Me.chkAutoReconnection.Value)
           '.LotID = msLotId
           .Init
    End With
    mfrmMain.Show vbModal
    Unload mfrmMain
    'ADD BY RUBIO ON 20240927 #193625 自動轉帳-建立自動重啟及自動重啟的Re-try機制- AutoCPLotStartServer
    Unload Me
    
ExitHandler:
    Call GetErrInfo(msMODULE_ID, sProcID, typErrInfo, Erl)
    Call LogProcOut(msMODULE_ID, sProcID, typErrInfo, oLogCtrl)
ErrorHandler:
    If typErrInfo.lErrNumber Then
        On Error GoTo ExitHandler:
        'ADD BY RUBIO ON 20240927 #193625 自動轉帳-建立自動重啟及自動重啟的Re-try機制- AutoCPLotStartServer
        
    End If
    Call Restart
End Sub


Private Sub Command1_Click()
    Call ApIniWriteItem(App.Path & msMainIniPath, "Config", "AutoReconnection", Me.chkAutoReconnection.Value, moAppLog)
    Call ApIniWriteItem(App.Path & msMainIniPath, "Option", "Option1", Me.Option1.Value)
    Call ApIniWriteItem(App.Path & msMainIniPath, "Option", "Option2", Me.Option2.Value)
    
End Sub

Private Sub Form_Load()
    Dim iIndex As Integer
    Dim sAutoReconnection As String
    Dim sHostName As String
    Dim sMbxName As String
    Dim sPCMBXSrv As String
    Dim sOption1 As String
    Dim sOption2 As String
    
    For iIndex = cmdRun.LBound To cmdRun.UBound
        cmdRun(iIndex).Visible = False
    Next
    cmdWsTrackLot.Visible = False
    
    Call ApIniGetItem(App.Path & msMainIniPath, "Config", "AutoReconnection", sAutoReconnection)
    Me.chkAutoReconnection.Value = Val(sAutoReconnection)
    
    Call ApIniGetItem(App.Path & msMainIniPath, "Option", "Option1", sOption1)
    Call ApIniGetItem(App.Path & msMainIniPath, "Option", "Option2", sOption2)
    Me.Option1.Value = sOption1
    Me.Option2.Value = sOption2
    
    If Me.Option2 = True Then
        Call ApIniGetItem(App.Path & msMainIniPath, "Prod", "HostName", sHostName)
        Call ApIniGetItem(App.Path & msMainIniPath, "Prod", "MbxName", sMbxName)
        Call ApIniGetItem(App.Path & msMainIniPath, "Prod", "PCMBXSrv", sPCMBXSrv)
    Else
        Call ApIniGetItem(App.Path & msMainIniPath, "Dummy", "HostName", sHostName)
        Call ApIniGetItem(App.Path & msMainIniPath, "Dummy", "MbxName", sMbxName)
        Call ApIniGetItem(App.Path & msMainIniPath, "Dummy", "PCMBXSrv", sPCMBXSrv)
    End If
    Me.txtHostName = sHostName
    Me.txtMBXName = sMbxName
    Me.txtPCMBXSrvName = sPCMBXSrv
    
    'ADD BY RUBIO ON 20240927 #193625 自動轉帳-建立自動重啟及自動重啟的Re-try機制- AutoCPLotStartServer，自動連線DB
    If Me.cmdConnect.Enabled = True Then
        Timer1.Enabled = True
        Timer1.Interval = 5000
    End If
    
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Dim iIndex As Integer
    
    Set moAppLog = Nothing
    If Me.CwMbx1.Status = Connected Then Call Me.CwMbx1.Disconnect
    
End Sub

Private Sub Option1_Click()
    Dim sAutoReconnection As String
    Dim sHostName As String
    Dim sMbxName As String
    Dim sPCMBXSrv As String
    Call ApIniGetItem(App.Path & msMainIniPath, "Dummy", "HostName", sHostName)
    Call ApIniGetItem(App.Path & msMainIniPath, "Dummy", "MbxName", sMbxName)
    Call ApIniGetItem(App.Path & msMainIniPath, "Dummy", "PCMBXSrv", sPCMBXSrv)
    Me.txtHostName = sHostName
    Me.txtMBXName = sMbxName
    Me.txtPCMBXSrvName = sPCMBXSrv
End Sub

Private Sub Option2_Click()
    Dim sAutoReconnection As String
    Dim sHostName As String
    Dim sMbxName As String
    Dim sPCMBXSrv As String
    Call ApIniGetItem(App.Path & msMainIniPath, "Prod", "HostName", sHostName)
    Call ApIniGetItem(App.Path & msMainIniPath, "Prod", "MbxName", sMbxName)
    Call ApIniGetItem(App.Path & msMainIniPath, "Prod", "PCMBXSrv", sPCMBXSrv)
    Me.txtHostName = sHostName
    Me.txtMBXName = sMbxName
    Me.txtPCMBXSrvName = sPCMBXSrv
End Sub
'ADD BY RUBIO ON 20240927 #193625 自動轉帳-建立自動重啟及自動重啟的Re-try機制- AutoCPLotStartServer
Private Sub Timer1_Timer()
    Call cmdConnect_Click
    Timer1.Enabled = False
End Sub
'ADD BY RUBIO ON 20240927 #193625 自動轉帳-建立自動重啟及自動重啟的Re-try機制- AutoCPLotStartServer
Private Sub Timer2_Timer()
    Call cmdRun_Click(0)
    Timer2.Enabled = False
End Sub
'================================================================================
'Name       : Restart()
'Description: Close Form and Restart
'Author     : Rubio Huang, MES 2024/09/04
'Parameters : N/A
'PCR(M)_New #193625 自動轉帳-建立自動重啟及自動重啟的Re-try機制- AutoCPLotStartServer
'================================================================================
Private Sub Restart()
    
    Dim pid As Long
    Dim hProcess As Long

    Dim lSnapShot  As Long
    Dim r          As Long
    Dim uProcess   As PROCESSENTRY32
    Dim sExeName As String
    Dim bFound As Boolean

    
    If Val(Me.chkAutoReconnection.Value) = "1" Then
        
        Call LogTrace(DateTime.Now & "AutoCPLotStartServer is Close,AutoCPLotStartServer AutoReconnection", moAppLog)
        Call Shell("C:\Windows\SysWOW64\FwClient\Exe\AutoCPLotStartServer.exe")

    End If
    
    bFound = False
    '解決背景程式殘留
    lSnapShot = CreateToolhelpSnapshot(TH32CS_SNAPPROCESS, 0&)
    If lSnapShot <> 0 Then
    uProcess.lSize = Len(uProcess)
    r = ProcessFirst(lSnapShot, uProcess)

    Do While r
        sExeName = Left(uProcess.sExeFile, InStr(1, uProcess.sExeFile, vbNullChar) - 1)
        pid = uProcess.lProcessId
        
        If UCase(sExeName) Like UCase("AutoCPLotStartServer*") Then
           bFound = True
           Exit Do
        End If
        r = ProcessNext(lSnapShot, uProcess)
    Loop
    
    CloseHandle (lSnapShot)
    End If

    If bFound = True Then
        hProcess = OpenProcess(&H1, 0, pid)
        TerminateProcess hProcess, 0
        CloseHandle hProcess
    End If
   
End Sub

