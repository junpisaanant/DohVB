VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmACCS517 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7200
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11730
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7200
   ScaleWidth      =   11730
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   30
      TabIndex        =   11
      Top             =   6570
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10320
      TabIndex        =   3
      Top             =   6570
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6495
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Width           =   11655
      Begin VB.ComboBox cboSort 
         Height          =   315
         Left            =   1740
         Style           =   2  'Dropdown List
         TabIndex        =   17
         Top             =   1800
         Width           =   2300
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการสืบค้น"
         Height          =   1500
         Left            =   210
         TabIndex        =   7
         Top             =   240
         Width           =   11175
         Begin VB.CommandButton cmdSearch 
            BackColor       =   &H000000FF&
            Caption         =   "ค้นหา"
            Height          =   375
            Left            =   9360
            TabIndex        =   21
            Top             =   315
            Width           =   1335
         End
         Begin EMS.SmartTextBox txtAccountCodeTo 
            Height          =   315
            Left            =   5640
            TabIndex        =   14
            Top             =   375
            Width           =   1905
            _ExtentX        =   3360
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   10
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            Id              =   ""
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin VB.ComboBox cboStatus 
            Height          =   315
            Left            =   5640
            Style           =   2  'Dropdown List
            TabIndex        =   19
            Top             =   1080
            Width           =   1905
         End
         Begin VB.ComboBox cboGroup 
            Height          =   315
            Left            =   1535
            Style           =   2  'Dropdown List
            TabIndex        =   18
            Top             =   1080
            Width           =   1920
         End
         Begin EMS.SmartTextBox txtAccountName 
            Height          =   315
            Left            =   1530
            TabIndex        =   10
            Top             =   720
            Width           =   6015
            _ExtentX        =   10610
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
            MaxLength       =   250
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            Id              =   ""
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin EMS.SmartTextBox txtAccountCode 
            Height          =   315
            Left            =   1530
            TabIndex        =   0
            Top             =   375
            Width           =   1920
            _ExtentX        =   3387
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
            InputStyle      =   1
            MaxLength       =   10
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            Id              =   ""
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   375
            Left            =   9360
            TabIndex        =   8
            Top             =   720
            Width           =   1335
         End
         Begin VB.Label Label5 
            BackColor       =   &H00FFFFFF&
            Caption         =   "หมวดบัญชี"
            Height          =   195
            Left            =   705
            TabIndex        =   20
            Top             =   1140
            Width           =   735
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "สถานะ "
            Height          =   195
            Left            =   5055
            TabIndex        =   15
            Top             =   1140
            Width           =   510
         End
         Begin VB.Label lblAccountCodeTo 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ถึงรหัสบัญชี"
            Height          =   195
            Left            =   4695
            TabIndex        =   13
            Top             =   375
            Width           =   810
         End
         Begin VB.Label lblAccountCode 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "รหัสบัญชี GFMIS"
            Height          =   195
            Left            =   270
            TabIndex        =   12
            Top             =   375
            Width           =   1170
         End
         Begin VB.Label lblAccount 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ชื่อบัญชี GFMIS"
            Height          =   195
            Left            =   360
            TabIndex        =   9
            Top             =   720
            Width           =   1080
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   4095
         Left            =   210
         TabIndex        =   2
         Top             =   2160
         Width           =   11175
         _ExtentX        =   19711
         _ExtentY        =   7223
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         PreviewRowLines =   3
         TabKeyBehavior  =   1
         HeaderStyle     =   2
         MethodHoldFields=   -1  'True
         SelectionStyle  =   1
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         ItemCount       =   1
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmACCS517.frx":0000
         FormatStyle(2)  =   "frmACCS517.frx":015C
         FormatStyle(3)  =   "frmACCS517.frx":020C
         FormatStyle(4)  =   "frmACCS517.frx":02C0
         FormatStyle(5)  =   "frmACCS517.frx":0398
         FormatStyle(6)  =   "frmACCS517.frx":0450
         FormatStyle(7)  =   "frmACCS517.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS517.frx":0550
      End
      Begin VB.Label Label4 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เรียงข้อมูลตาม"
         Height          =   195
         Left            =   660
         TabIndex        =   16
         Top             =   1860
         Width           =   1095
      End
   End
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   7680
      Top             =   6600
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      Filter          =   "*.txt"
   End
   Begin VB.Frame fraToFile 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00FF0000&
      Height          =   585
      Left            =   1440
      TabIndex        =   4
      Top             =   6420
      Width           =   6045
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลง File :"
         Height          =   285
         Left            =   120
         TabIndex        =   6
         Top             =   210
         Width           =   1095
      End
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Height          =   375
         Left            =   5460
         TabIndex        =   5
         Top             =   150
         Width           =   375
      End
      Begin EMS.SmartTextBox txtTofile 
         Height          =   315
         Left            =   1230
         TabIndex        =   22
         Top             =   180
         Width           =   4185
         _ExtentX        =   7382
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         Id              =   ""
         FixLength       =   0
         BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
   End
End
Attribute VB_Name = "frmACCS517"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const TITLE_NAME = "สืบค้นข้อมูลรหัสบัญชี GFMIS"
Private Const MODULE_NAME = "frmACCS517"
Private Const SCREEN_ID = "ACCS517"

Private mLock As clsLockUI
Private mCArray As CgrdArray
Private mCGridEX As CGridEX
Private iMode As Enum_ScrMode
Private mErrCode As Long

Private Enum COL
   GFMIS_ACC_CODE = 0
   GFMIS_ACC_NAME
   ACC_CATEGORY_NAME
   Status
   count
End Enum

'============================ SUB & FUNCTION ============================

Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle

Dim Index As Integer

   Index = 0
   txtAccountCode.tabIndex = Index
   Index = Index + 1
   txtAccountCodeTo.tabIndex = Index
   Index = Index + 1
   txtAccountName.tabIndex = Index
   Index = Index + 1
   cboGroup.tabIndex = Index
   Index = Index + 1
   cboStatus.tabIndex = Index
   Index = Index + 1
   cboSort.tabIndex = Index
   Index = Index + 1
   cmdSearch.tabIndex = Index
   Index = Index + 1
   cmdClear.tabIndex = Index
   Index = Index + 1
   grdData.tabIndex = Index
   Index = Index + 1
   cmdPrint.tabIndex = Index
   Index = Index + 1
   chkToFile.tabIndex = Index
   Index = Index + 1
   cmdToFile.tabIndex = Index
   Index = Index + 1
   cmdExit.tabIndex = Index
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   Err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub setModePrint(mode As Enum_ScrMode)
On Error GoTo ErrHandle

   Select Case mode
      Case initial
         chkToFile.value = vbUnchecked
         chkToFile.Enabled = False
         txtTofile.Text = ""
         txtTofile.Locked = True
         cmdToFile.Enabled = False
         cmdPrint.Enabled = False
         
      Case Ready
         chkToFile.Enabled = True
         cmdPrint.Enabled = True
         
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "setModePrint")
   Err.Raise gErrhandler.LastErrNo, "setModePrint", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control

   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      End If
      If TypeOf obj Is ComboBox Then
         obj.listindex = 0
      End If
      If TypeOf obj Is CheckBox Then
         obj.value = vbUnchecked
      End If
   Next obj
   
   grdData.TabStop = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False
   
'   If txtAccountCode.Text = "" And txtAccountCodeTo.Text = "" And _
'      txtAccountName.Text = "" And cboGroup.listindex = 0 And cboStatus.listindex = 0 Then
'      Call GetResMsg(0, GetMsg(Require_Condition, ""), , vbExclamation, MSG_TITLE_EXCLAMATION)
'      mLock.UnlockUI
'      If txtAccountCode.Visible And txtAccountCode.Enabled Then txtAccountCode.SetFocus
'      GoTo BEFORE_EXIT
'   End If
   
   If txtAccountCode.Text <> "" And txtAccountCodeTo.Text = "" Then
      txtAccountCodeTo.Text = txtAccountCode.Text
   End If
   
   If Not CheckFromTo(txtAccountCode.Text, txtAccountCodeTo.Text, "รหัสบัญชี GFMIS จาก", "รหัสบัญชี GFMIS ถึง") Then
      mLock.UnlockUI
      If txtAccountCode.Enabled Then txtAccountCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub AddCboData()
On Error GoTo ErrHandle

   cboStatus.Clear
   cboStatus.AddItem "ทั้งหมด"
   cboStatus.AddItem "ใช้งาน"
   cboStatus.AddItem "ยกเลิก"
   
   cboGroup.Clear
   cboGroup.AddItem ""
   cboGroup.AddItem ("สินทรัพย์")
   cboGroup.AddItem ("หนี้สิน")
   cboGroup.AddItem ("ทุน")
   cboGroup.AddItem ("รายได้")
   cboGroup.AddItem ("ค่าใช้จ่าย")
      
   cboSort.Clear
   cboSort.AddItem ("รหัสบัญชี")
   cboSort.AddItem ("ชื่อบัญชี")
   cboSort.AddItem ("หมวดบัญชี")
  
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddCboData")
   Err.Raise gErrhandler.LastErrNo, "AddCboData", gErrhandler.LastErrMsg
End Sub

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim pData(COL.count) As String
   Dim i As Long
   Dim cls As clsPipeData
   
   Dim sGFMIS_ACC_CODE_FROM As String
   Dim sGFMIS_ACC_CODE_TO As String
   Dim sGFMIS_ACC_NAME As String
   Dim sACC_CATEGORY_ID As String
   Dim sStatus As String
   Dim sORDER_BY As String
   
   LoadData = False

   mCArray.Clear
   
   sGFMIS_ACC_CODE_FROM = txtAccountCode.Text
   sGFMIS_ACC_CODE_TO = txtAccountCodeTo.Text
   sGFMIS_ACC_NAME = txtAccountName.Text
   
   Select Case cboStatus.listindex
      Case 1
         sStatus = "Y"
      Case 2
         sStatus = "N"
   End Select
   
   sACC_CATEGORY_ID = cboGroup.listindex
      
   Select Case cboSort.listindex
      Case 0
         sORDER_BY = "A"
      Case 1
         sORDER_BY = "B"
      Case 2
         sORDER_BY = "C"
   End Select
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If sGFMIS_ACC_CODE_FROM <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "GFMIS_ACC_CODE_FROM", sGFMIS_ACC_CODE_FROM) Then GoTo BEFORE_EXIT
   End If
   If sGFMIS_ACC_CODE_TO <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "GFMIS_ACC_CODE_TO", sGFMIS_ACC_CODE_TO) Then GoTo BEFORE_EXIT
   End If
   If sGFMIS_ACC_NAME <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "GFMIS_ACC_NAME", sGFMIS_ACC_NAME) Then GoTo BEFORE_EXIT
   End If
   If sACC_CATEGORY_ID > 0 Then
      If Not SASDAddVar(gSaSc, pSASD, "ACC_CATEGORY_ID", sACC_CATEGORY_ID) Then GoTo BEFORE_EXIT
   End If

   If sStatus <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "STATUS", sStatus) Then GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, pSASD, "ORDER_BY", sORDER_BY) Then GoTo BEFORE_EXIT
      
   If Not modUtil.CallService(gSaSc, "A5_SrhGFMISAccount", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   Rowcount = val(SASDGetValue(gSaSc, rcode, row_count))
   Set cls = New clsPipeData
  
   Call cls.Init(gSaSc, ColumnPipe, Rowcount, COL.count, rcode)
   Call cls.SetValue(COL.GFMIS_ACC_CODE, "GFMIS_ACC_CODE")
   Call cls.SetValue(COL.GFMIS_ACC_NAME, "GFMIS_ACC_NAME")
   Call cls.SetValue(COL.ACC_CATEGORY_NAME, "ACC_CATEGORY_NAME")
   Call cls.SetValue(COL.Status, "STATUS")

   For i = 0 To Rowcount - 1
      pData(COL.GFMIS_ACC_CODE) = cls.GetValue(COL.GFMIS_ACC_CODE)
      pData(COL.GFMIS_ACC_NAME) = cls.GetValue(COL.GFMIS_ACC_NAME)
      pData(COL.ACC_CATEGORY_NAME) = cls.GetValue(COL.ACC_CATEGORY_NAME)
      pData(COL.Status) = cls.GetValue(COL.Status)
      
      mCArray.Add pData
   Next i

   LoadData = True

BEFORE_EXIT:
   mCGridEX.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Loaddata")
   Err.Raise gErrhandler.LastErrNo, "Loaddata", gErrhandler.LastErrMsg
End Function

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสบัญชี GFMIS", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อบัญชี GFMIS", 11, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมวดบัญชี", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 3, jgexAlignCenter)
   
   m_TotalWidth = 22
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   
   Call mCArray.Init(COL.count)
      
   Call mCGridEX.InitObject(grdData, mCArray, , False)


   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

'===================================== COMMAND =====================================

Private Sub cboGroup_Click()
On Error GoTo ErrHandle
   If grdData.Rowcount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
      iMode = initial
   End If
   
   Call setModePrint(iMode)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboGroup_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboSort_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If grdData.Rowcount > 0 Then
      If Not ValidateData Then GoTo BEFORE_EXIT
      If Not LoadData Then GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboSort_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboStatus_Click()
On Error GoTo ErrHandle
   If grdData.Rowcount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
      iMode = initial
   End If
   
   Call setModePrint(iMode)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboStatus_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkToFile_Click()
On Error GoTo ErrHandle
   If chkToFile.value = checked Then
      cmdToFile.Enabled = True
      txtTofile.Locked = False
      txtTofile.Text = gAppPathReport & SCREEN_ID & ".csv"
   Else
      cmdToFile.Enabled = False
      txtTofile.Text = ""
      txtTofile.Locked = True
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkToFile_Click")
   Err.Raise gErrhandler.LastErrNo, "chkToFile_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cmdClear_Click()
On Error GoTo ErrHandle
   
   iMode = initial
   
   Call ClearField
   If grdData.Rowcount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
   Call setModePrint(iMode)
   
   If txtAccountCode.Visible And txtAccountCode.Enabled Then
      txtAccountCode.SetFocus
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   Dim sCondition As String
   Dim bFirstCondition As Boolean
   Dim cls As clsPrintGrid
   Set cls = New clsPrintGrid
   Load frmPreview

   Set cls.VSPrinter = frmPreview.mSVSP
   Set cls.initGrid = mCGridEX
   cls.set_SCREEN_ID = SCREEN_ID
   cls.set_TITLE_NAME = TITLE_NAME
   cls.SET_ORIENTATION = orLandscape
   
   cls.ColumnFormat = "4|11|4|3"
   
   bFirstCondition = True
   sCondition = "เงื่อนไข: "
   
   If txtAccountCode.Text <> "" Then
      sCondition = sCondition & "รหัสบัญชี GFMIS " & txtAccountCode.Text
      bFirstCondition = False
      If txtAccountCodeTo.Text <> "" Then
         sCondition = sCondition & " ถึง " & txtAccountCodeTo.Text
      End If
   End If
   
   If txtAccountName.Text <> "" Then
      If Not bFirstCondition Then
         sCondition = sCondition & ", "
      End If
      sCondition = sCondition & "ชื่อบัญชี GFMIS " & txtAccountName.Text
      bFirstCondition = False
   End If
   
   If cboGroup.listindex > 0 Then
      If Not bFirstCondition Then
         sCondition = sCondition & ", "
      End If
      sCondition = sCondition & "หมวดบัญชี " & cboGroup.Text
      bFirstCondition = False
   End If
   
   If cboStatus.listindex > 0 Then
      If Not bFirstCondition Then
         sCondition = sCondition & ", "
      End If
      sCondition = sCondition & "สถานะ " & cboStatus.Text
   End If
   
   cls.set_CONDITION = sCondition
   
   If chkToFile.value Then
      If Not ValidateFileName(Trim$(txtTofile.Text)) Then Unload frmPreview: GoTo BEFORE_EXIT
      frmPreview.mSVSP.SaveFile = True
      frmPreview.mSVSP.FileName = Trim$(txtTofile.Text)
      Call frmPreview.mSVSP.OpenSaveFile
   Else
      frmPreview.mSVSP.SaveFile = False
   End If

   If Not cls.Previews(mErrCode) Then GoTo BEFORE_EXIT
    
   Call Openform_Child(frmPreview, frmMain.hwnd, True)
  
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrint_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not LoadData Then
      grdData.TabStop = False
      iMode = initial
      mLock.UnlockUI
      If txtAccountCode.Visible And txtAccountCode.Enabled Then
         txtAccountCode.SetFocus
      End If
   Else
      grdData.TabStop = True
      iMode = Ready
      mLock.UnlockUI
      If grdData.Visible And grdData.Enabled Then
         grdData.SetFocus
      End If
   End If
   
   Call setModePrint(iMode)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearch_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdToFile_Click()
On Error GoTo ErrHandle
   
   If Not SelectFileDialog(cmdDialog, txtTofile) Then
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdToFile_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

   Call DoExit

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAccountCode_Change()
On Error GoTo ErrHandle

   If grdData.Rowcount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
      iMode = initial
   End If
      
   Call setModePrint(iMode)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAccountCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAccountCode_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtAccountCode)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAccountCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAccountCodeTo_Change()
On Error GoTo ErrHandle
   If grdData.Rowcount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
      iMode = initial
   End If
      
   Call setModePrint(iMode)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAccountCodeTo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAccountCodeTo_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtAccountCodeTo)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAccountCodeTo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAccountName_Change()
On Error GoTo ErrHandle

   If grdData.Rowcount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
      iMode = initial
   End If
      
   Call setModePrint(iMode)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAccountName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAccountName_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtAccountName)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAccountName_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


'======================================== FORM ===================================

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   iMode = initial
   
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   
   Call InitForm_Style(Me, True, True)
   Call initGrid
   Call SetTabIndex
   Call AddCboData
   Call ClearField
   
   Call setModePrint(iMode)
   If txtAccountCode.Visible And txtAccountCode.Enabled Then
      txtAccountCode.SetFocus
   End If
   
   grdData.TabStop = False
   
   SendKeys "{TAB}"
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle

   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = SCREEN_ID

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCGridEX = Nothing
   Set mCArray = Nothing
   Set frmACCS517 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


