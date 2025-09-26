VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS197 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Form1"
   ClientHeight    =   7095
   ClientLeft      =   615
   ClientTop       =   3375
   ClientWidth     =   10695
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7095
   ScaleWidth      =   10695
   StartUpPosition =   1  'CenterOwner
   Begin GridEX20.GridEX GridDetail 
      Height          =   4605
      Left            =   90
      TabIndex        =   9
      Top             =   1890
      Width           =   10545
      _ExtentX        =   18600
      _ExtentY        =   8123
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      MethodHoldFields=   -1  'True
      GroupByBoxVisible=   0   'False
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmEMSS197.frx":0000
      FormatStyle(2)  =   "frmEMSS197.frx":015C
      FormatStyle(3)  =   "frmEMSS197.frx":020C
      FormatStyle(4)  =   "frmEMSS197.frx":02C0
      FormatStyle(5)  =   "frmEMSS197.frx":0398
      FormatStyle(6)  =   "frmEMSS197.frx":0450
      FormatStyle(7)  =   "frmEMSS197.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmEMSS197.frx":0550
   End
   Begin VB.Frame Frame4 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1800
      Left            =   90
      TabIndex        =   12
      Top             =   45
      Width           =   10545
      Begin VB.ComboBox cboUseFlag 
         Height          =   315
         ItemData        =   "frmEMSS197.frx":0728
         Left            =   6300
         List            =   "frmEMSS197.frx":072A
         TabIndex        =   6
         Top             =   1380
         Width           =   2625
      End
      Begin VB.ComboBox cboNewFlag 
         Height          =   315
         ItemData        =   "frmEMSS197.frx":072C
         Left            =   2370
         List            =   "frmEMSS197.frx":072E
         TabIndex        =   5
         Top             =   1380
         Width           =   2625
      End
      Begin VB.CommandButton cmdMake_id 
         Caption         =   "..."
         Height          =   300
         Left            =   3150
         TabIndex        =   17
         TabStop         =   0   'False
         Top             =   645
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   1
         Left            =   5655
         Style           =   1  'Graphical
         TabIndex        =   15
         TabStop         =   0   'False
         Top             =   270
         Width           =   315
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   0
         Left            =   3675
         Style           =   1  'Graphical
         TabIndex        =   13
         TabStop         =   0   'False
         Top             =   270
         Width           =   315
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   9210
         TabIndex        =   8
         Top             =   615
         Width           =   1185
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   9210
         TabIndex        =   7
         Top             =   255
         Width           =   1185
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   0
         Left            =   2385
         TabIndex        =   0
         Top             =   270
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         BackColor       =   16777215
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   1
         Left            =   4365
         TabIndex        =   1
         Top             =   270
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         BackColor       =   16777215
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtMakeCode 
         Height          =   315
         Left            =   2370
         TabIndex        =   2
         Top             =   645
         Width           =   735
         _ExtentX        =   1296
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   3
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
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
      Begin EMS.SmartTextBox txtMakeName 
         Height          =   315
         Left            =   3555
         TabIndex        =   18
         TabStop         =   0   'False
         Top             =   645
         Width           =   5355
         _ExtentX        =   9446
         _ExtentY        =   556
         BackColor       =   14737632
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         Locked          =   -1  'True
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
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
      Begin EMS.SmartTextBox txtModelCode 
         Height          =   315
         Left            =   2370
         TabIndex        =   3
         Top             =   1005
         Width           =   2325
         _ExtentX        =   4101
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   5
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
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
      Begin EMS.SmartTextBox txtEngineNum 
         Height          =   315
         Left            =   6300
         TabIndex        =   4
         Top             =   1005
         Width           =   2595
         _ExtentX        =   4577
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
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
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "การนำไปใช้งาน"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   5040
         TabIndex        =   23
         Top             =   1380
         Width           =   1125
      End
      Begin VB.Label Label8 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "หมายเลขเครื่องยนต์"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   4755
         TabIndex        =   22
         Top             =   1005
         Width           =   1410
      End
      Begin VB.Label Label9 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เครื่องยนต์เก่า/ใหม่"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   885
         TabIndex        =   21
         Top             =   1410
         Width           =   1395
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ยี่ห้อเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   1020
         TabIndex        =   20
         Top             =   645
         Width           =   1275
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "รุ่นเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   1020
         TabIndex        =   19
         Top             =   1005
         Width           =   1275
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   0
         Left            =   3270
         TabIndex        =   16
         Top             =   300
         Width           =   960
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "วันที่บันทึก"
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   2
         Left            =   1365
         TabIndex        =   14
         Top             =   300
         Width           =   960
      End
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   90
      TabIndex        =   10
      Top             =   6555
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   9300
      TabIndex        =   11
      Top             =   6555
      Width           =   1335
   End
End
Attribute VB_Name = "frmEMSS197"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS197"
Private Const SCREEN_ID = "EMSS197"
Private Const TITLE_NAME = "ข้อมูลหมายเลขเครื่องยนต์สำรอง"

Private mGridEX As CGridEX
Private mArray As CgrdArray
Private mEN_RESERVE_ID  As String
Private mCancel As Boolean
Private Enum COL
   SEQ = 0
   doc_date
   EN_MAKE_NAME
   EN_MODEL
   ENGINE_NUM
   NEW_FLAG
   USE_FLAG
   USE_DOH_NO
   EN_RESERVE_ID
   count
End Enum

Private choose As Boolean

Property Get RESERVE_ID() As String
   RESERVE_ID = mEN_RESERVE_ID
End Property

Property Get CENCEL() As Boolean
   CENCEL = mCancel
End Property



Private Sub cboNewFlag_Change()
On Error GoTo ErrHandle

   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboNewFlag_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub cboUseFlag_Change()
On Error GoTo ErrHandle

   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboUseFlag_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   mskDate(0).Text = ClearMskEd(mskDate(0))
   mskDate(1).Text = ClearMskEd(mskDate(1))
   txtMakeCode.Text = ""
   txtMakeName.Text = ""
   txtModelCode.Text = ""
   txtEngineNum.Text = ""
   cboNewFlag.listindex = -1
   cboUseFlag.listindex = -1
   Call ClearGrid

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdChoose_Click()
On Error GoTo ErrHandle
   Call SelectData
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdChoose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDate_Click(index As Integer)
On Error GoTo ErrHandle
Call ClickCalendar(mskDate(index))
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdMake_id_Click()
On Error GoTo ErrHandle
  If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim frm As frmEMSS130
   Set frm = New frmEMSS130
   frm.gOPTION_STATUS = True
   Load frm
   frm.Show vbModal
   If frm.SelectCancel Then GoTo BEFORE_EXIT
   txtMakeCode.Text = frm.gBrandId
   txtMakeName.Text = frm.gBrandName

BEFORE_EXIT:
   Unload frm
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdMake_id_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   choose = True
   
   Me.Hide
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
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If Not ValidateData Then GoTo BEFORE_EXIT
   Call LoadData
BEFORE_EXIT:
   Screen.MousePointer = vbDefault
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

Private Sub cmdDohNo_Click()
On Error GoTo ErrHandle
Dim frm As frmEMSS128
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Screen.MousePointer = vbHourglass
   Set frm = New frmEMSS128
   Load frm
   frm.Show vbModal

   Unload frm
   Screen.MousePointer = vbDefault
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDohNo_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   With cmdDate
     .Item(0).Picture = LoadResPicture("CALENDAR", 0)
     .Item(1).Picture = LoadResPicture("CALENDAR", 0)
   End With
   
   Call InitForm_Style(Me, True, True, True)
   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
   Set mGridEX = New CGridEX
   Set mArray = New CgrdArray
   Call initGrid
   Call InitCombo
   mCancel = True
   cmdChoose.enabled = False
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

Private Sub cmdExit_Click()
On Error GoTo ErrHandle


   Set mLock = Nothing
   Set mGridEX = Nothing
   Set mArray = Nothing
   mCancel = True
   Me.Hide
  
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   Set mLock = Nothing
   Set frmEMSS120 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub mskNum_id_Change()
On Error GoTo ErrHandle

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskNum_id_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim pData() As String
Dim pSASD As Long: Dim rcode As Long
Dim Rowcount As Long: Dim sData As String
Dim docDateFr As String: Dim docDateTo As String
Dim enMakeCode As String: Dim enModel As String
Dim engineNum As String: Dim i As Long
Dim newFlag As String: Dim useFlag As String
Dim cls As clsPipeData
LoadData = False
   pSASD = gSaSc.SASDAlloc

   mArray.Clear
   docDateFr = DateDMY2YMD(mskDate(0).Text)
   docDateTo = DateDMY2YMD(mskDate(1).Text)
   enMakeCode = Trim$(txtMakeCode.Text)
   enModel = Trim$(txtModelCode.Text)
   engineNum = Trim$(txtEngineNum.Text)
   
   If cboNewFlag.Text = ENGINE_STATUS_NEW_DESC Then
      newFlag = ENGINE_STATUS_NEW
   ElseIf cboNewFlag.Text = ENGINE_STATUS_OLD_DESC Then
      newFlag = ENGINE_STATUS_OLD
   Else
      newFlag = ""
   End If
   
   If cboUseFlag.Text = ENGINE_STATUS_USE_Y_DESC Then
      useFlag = ENGINE_STATUS_USE_Y
   ElseIf cboUseFlag.Text = ENGINE_STATUS_USE_N_DESC Then
      useFlag = ENGINE_STATUS_USE_N
   Else
      useFlag = ""
   End If
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_DATE_FROM", docDateFr) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_DATE_TO", docDateTo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EN_MAKE_CODE", enMakeCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EN_MODEL", enModel) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ENGINE_NUM", engineNum) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "NEW_FLAG", newFlag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USE_FLAG", useFlag) Then GoTo BEFORE_EXIT


   If Not CallService(gSaSc, "E1_LstEngineReserve", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION + 100, Load_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   Set cls = New clsPipeData

   Rowcount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))
   If Not cls.init(gSaSc, ColumnPipe, Rowcount, COL.count, rcode) Then GoTo BEFORE_EXIT
   
   Call cls.SetValue(COL.EN_RESERVE_ID, "EN_RESERVE_ID")
   Call cls.SetValue(COL.doc_date, "DOC_DATE")
   Call cls.SetValue(COL.EN_MAKE_NAME, "EN_MAKE_NAME")
   Call cls.SetValue(COL.EN_MODEL, "EN_MODEL")
   Call cls.SetValue(COL.ENGINE_NUM, "ENGINE_NUM")
   Call cls.SetValue(COL.NEW_FLAG, "NEW_FLAG")
   Call cls.SetValue(COL.USE_FLAG, "USE_FLAG")
   Call cls.SetValue(COL.USE_DOH_NO, "USE_DOH_NO")

   ReDim pData(0 To COL.count) As String
   
   For i = 1 To Rowcount
      pData(COL.SEQ) = i
      pData(COL.EN_RESERVE_ID) = cls.GetValue(COL.EN_RESERVE_ID)
      pData(COL.doc_date) = ThaiDate(cls.GetValue(COL.doc_date))
      pData(COL.EN_MODEL) = cls.GetValue(COL.EN_MODEL)
      pData(COL.EN_MAKE_NAME) = cls.GetValue(COL.EN_MAKE_NAME)
      pData(COL.ENGINE_NUM) = cls.GetValue(COL.ENGINE_NUM)
      pData(COL.NEW_FLAG) = cls.GetValue(COL.NEW_FLAG)
      pData(COL.USE_FLAG) = cls.GetValue(COL.USE_FLAG)
      pData(COL.USE_DOH_NO) = Format_Machine(cls.GetValue(COL.USE_DOH_NO))
      

      mArray.Add pData
   Next i

cmdChoose.enabled = True
mGridEX.Rebind
 LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub initGrid()
On Error GoTo ErrHandle
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   
   Call Grid_Init_Default(GridDetail, False, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่บันทึก", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยี่ห้อเครื่องยนต์", 1, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รุ่นเครื่องยนต์", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องยนต์", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เครื่องยนต์เก่า/ใหม่", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "การนำไปใช้งาน", 1, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกลที่นำไปใช้", 1, jgexAlignCenter)
   
   
   m_TotalWidth = 9
   
   Call CrateGrid(GridDetail, m_GXColumns, m_TotalWidth, 350)
   Call mArray.init(COL.count)
   Call mGridEX.InitObject(GridDetail, mArray, , False)
   
   GridDetail.Columns(COL.SEQ + 1).Width = 840
   GridDetail.Columns(COL.doc_date + 1).Width = 1185
   GridDetail.Columns(COL.EN_MAKE_NAME + 1).Width = 2310
   GridDetail.Columns(COL.EN_MODEL + 1).Width = 1740
   GridDetail.Columns(COL.ENGINE_NUM + 1).Width = 1755
   GridDetail.Columns(COL.NEW_FLAG + 1).Width = 1470
   GridDetail.Columns(COL.USE_FLAG + 1).Width = 1680
   GridDetail.Columns(COL.USE_DOH_NO + 1).Width = 2500
   
   mGridEX.AutoSortColumn = False
   mGridEX.NotColumnResize = False
   GridDetail.AllowEdit = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub


Private Sub MycmdOrg_idClick(ByRef txt As control, ByRef txtName As control)
On Error GoTo ErrHandle
Dim frm As frmEMSS138
Dim sData As String

   Set frm = New frmEMSS138
   frm.gService_Type = gOrgLevel.Department
   frm.gAmphur_Level = "Y"
   Load frm
   frm.Show vbModal
   
   If Not frm.SelectCancel Then
      sData = frm.gORG_CODE & frm.gORG_SUBCODE
      txt.Text = Format_Org(sData)
      txtName.Text = frm.gORG_NAME
   End If
   mLock.UnlockUI
   txt.SetFocus
   Unload frm
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MycmdOrg_idClick")
   Err.Raise gErrhandler.LastErrNo, "MycmdOrg_idClick", gErrhandler.LastErrMsg
End Sub

Private Function LoadDataOrg(ByRef txt As control, ByRef txtName As control, ByRef txtMsgDetail As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim sDataOrg As String
Dim aData(1) As String
LoadDataOrg = False

   sDataOrg = Format_Org(txt.Text, False)
   aData(0) = Mid(sDataOrg, 1, 3)
   aData(1) = Mid(sDataOrg, 4, 2)
   
   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "ORG_INT_TYPE", gOrgIntType.Internal) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE", aData(0)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_SUBCODE", aData(1)) Then GoTo BEFORE_EXIT
   If Not AddEXtra_Var(gSaSc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E1_GetOrg", pSASD, CALL_SERVICE_TIMEOUT)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E1_GetOrg" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSaSc, "E1_GetOrg", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
    If Not SASDShow_Return_Get(gSaSc, rcode, , , , txtMsgDetail) Then GoTo BEFORE_EXIT 'mNew_Org_id = "":

   'Output Data
'   mNew_Org_id = ""
'   mNew_Org_id = gSASc.SASDGetValue(rcode, "ORG_ID")
   txtName.Text = gSaSc.SASDGetValue(rcode, "ORG_NAME")

   LoadDataOrg = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataOrg")
   Err.Raise gErrhandler.LastErrNo, "LoadDataOrg", gErrhandler.LastErrMsg
End Function

Private Function Validate_MskDoh_id(ByVal MskEd As MaskEdBox) As Boolean
On Error GoTo ErrHandle
 Dim sFormat As String
 Dim intLenght As Integer
 
   Validate_MskDoh_id = False
   
   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then  'ในเงินทุน
      sFormat = gConstMachineFormat9
      intLenght = 9
   Else 'นอกเงินทุน
      sFormat = gConstMachineFormat8
      intLenght = 8
   End If
   
 

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_MskDoh_id")
   Err.Raise gErrhandler.LastErrNo, "Validate_MskDoh_id", gErrhandler.LastErrMsg
End Function


Private Function OpenSaveFile(Optional ByVal strFileName As String) As Boolean
On Error GoTo ErrHandle


Dim mfsoFile As FileSystemObject
Dim mstrFileName As String
Dim mfGet As file
Dim mtsmFile As TextStream

   OpenSaveFile = False
      
   Set mfsoFile = New FileSystemObject
   If mfsoFile.FileExists(strFileName) Then              ' If this File exists
      Set mfGet = mfsoFile.GetFile(strFileName)        ' Get the file's information
      If mfGet.Attributes And ReadOnly Then                 ' If this file is readonly
         If MsgBox(strFileName & " is Read Only. Would you like to continue?", vbYesNo) = vbNo Then
            GoTo BeforeExit
         End If
         mfGet.Attributes = mfGet.Attributes - ReadOnly
      Else
        ' If MsgBox(strFileName & " already exists. Do you want to replace it?", vbYesNo) = vbNo Then
         '   GoTo BeforeExit
         'End If
      End If
   Else
   End If
   Set mtsmFile = mfsoFile.CreateTextFile(strFileName, True, False)
   OpenSaveFile = True
   
BeforeExit:
   Set mfGet = Nothing
   Set mfsoFile = Nothing
   Exit Function
ErrHandle:
   MsgBox Err.Description & "(" & strFileName & ")", vbCritical
   Set mfsoFile = Nothing
   Set mtsmFile = Nothing
   Set mfGet = Nothing
   Exit Function

   Call gErrhandler.LogError(MODULE_NAME, "OpenSaveFile")
   Err.Raise gErrhandler.LastErrNo, "OpenSaveFile", gErrhandler.LastErrMsg
End Function



Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
   ValidateData = False
   If mskDate(0).Text = gConstMskDate And mskDate(1).Text = gConstMskDate And _
      txtMakeName.Text = "" And txtModelCode.Text = "" And _
      txtEngineNum.Text = "" And cboNewFlag.listindex = -1 And cboUseFlag.listindex = -1 Then
      Call GetResMsg(0, GetMsg(Require_Condition), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(0).Text, False, , "วันที่บันทึก", , False) Then
      mLock.UnlockUI
      mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(1).Text, False, , "ถึง", , False) Then
      mLock.UnlockUI
      mskDate(1).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateDateFromTo(mskDate(0).Text, mskDate(1).Text, "วันที่บันทึก", "ถึง", False) Then
      mLock.UnlockUI
      mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   ValidateData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function
Private Function InitCombo()
On Error GoTo ErrHandle
   
   cboNewFlag.AddItem ENGINE_STATUS_NEW_DESC
   cboNewFlag.AddItem ENGINE_STATUS_OLD_DESC
   
   cboUseFlag.AddItem ENGINE_STATUS_USE_Y_DESC
   cboUseFlag.AddItem ENGINE_STATUS_USE_N_DESC
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitCombo")
   Err.Raise gErrhandler.LastErrNo, "InitCombo", gErrhandler.LastErrMsg
End Function
Private Function ClearData()
On Error GoTo ErrHandle
   mskDate(0).Text = gConstMskDate
   mskDate(1).Text = gConstMskDate
   txtMakeCode.Text = ""
   txtMakeName.Text = ""
   txtModelCode.Text = ""
   txtEngineNum.Text = ""
   cboNewFlag.listindex = -1
   cboUseFlag.listindex = -1
   Call ClearGrid
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearData")
   Err.Raise gErrhandler.LastErrNo, "ClearData", gErrhandler.LastErrMsg
End Function
Private Function SelectData()
On Error GoTo ErrHandle
   If mArray.ItemCount <= 0 Then GoTo BEFORE_EXIT
   
   mEN_RESERVE_ID = mArray(GridDetail.row, COL.EN_RESERVE_ID)
   mCancel = False
   
   Me.Hide
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectData")
   Err.Raise gErrhandler.LastErrNo, "SelectData", gErrhandler.LastErrMsg
End Function


Private Sub GridDetail_DblClick()
On Error GoTo ErrHandle
   Call SelectData
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GridDetail_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ClearGrid()
On Error GoTo ErrHandle

   cmdChoose.enabled = False
   If mArray.ItemCount > 0 Then
      mArray.Clear
      mGridEX.Rebind
   End If
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Sub mskDate_Change(index As Integer)
On Error GoTo ErrHandle
   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEngineNum_Change()
On Error GoTo ErrHandle

   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEngineNum_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMakeCode_Change()
On Error GoTo ErrHandle
   txtMakeName.Text = ""
   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMakeCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtMakeCode_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtMakeCode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMakeCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMakeCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim modelName As String
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   If Not GetENMake(Trim$(txtMakeCode.Text), "ยี่ห้อเครื่องจักรกล", modelName) Then GoTo BEFORE_EXIT
   txtMakeName.Text = modelName

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtMakeCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtModel_Change()
On Error GoTo ErrHandle
   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtModel_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Function ValidateMakeCode() As Boolean
On Error GoTo ErrHandle
   ValidateMakeCode = False
   
   If Trim$(txtMakeName.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ยี่ห้อเครื่องยนต์", "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtMakeCode.enabled Then txtMakeCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   ValidateMakeCode = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateMakeCode")
   Err.Raise gErrhandler.LastErrNo, "ValidateMakeCode", gErrhandler.LastErrMsg
End Function

Private Sub txtModelCode_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call ClearGrid

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtModelCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
