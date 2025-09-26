VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS250 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   6975
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11820
   LinkTopic       =   "Form1"
   ScaleHeight     =   6975
   ScaleMode       =   0  'User
   ScaleWidth      =   7334.461
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   6
      Top             =   6585
      Width           =   1335
   End
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   120
      TabIndex        =   5
      Top             =   6585
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   6495
      Left            =   90
      TabIndex        =   0
      Top             =   60
      Width           =   11625
      Begin EMS.SmartTextBox txtCode 
         Height          =   315
         Left            =   1845
         TabIndex        =   1
         TabStop         =   0   'False
         Top             =   45
         Width           =   690
         _ExtentX        =   1217
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   0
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
      Begin GridEX20.GridEX grdData 
         Height          =   6045
         Left            =   45
         TabIndex        =   2
         Top             =   405
         Width           =   11490
         _ExtentX        =   20267
         _ExtentY        =   10663
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         HideSelection   =   2
         HeaderStyle     =   3
         MethodHoldFields=   -1  'True
         AllowEdit       =   0   'False
         BorderStyle     =   3
         GroupByBoxVisible=   0   'False
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmEMSS250.frx":0000
         FormatStyle(2)  =   "frmEMSS250.frx":015C
         FormatStyle(3)  =   "frmEMSS250.frx":020C
         FormatStyle(4)  =   "frmEMSS250.frx":02C0
         FormatStyle(5)  =   "frmEMSS250.frx":0398
         FormatStyle(6)  =   "frmEMSS250.frx":0450
         FormatStyle(7)  =   "frmEMSS250.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmEMSS250.frx":0550
      End
      Begin EMS.SmartTextBox txtName 
         Height          =   315
         Left            =   2610
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   45
         Width           =   3435
         _ExtentX        =   6059
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   0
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
      Begin VB.Label lblORG 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ศูนย์เครื่องจักรกล"
         Height          =   195
         Left            =   540
         TabIndex        =   4
         Top             =   45
         Width           =   1260
      End
   End
End
Attribute VB_Name = "frmEMSS250"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmEMSS250"
Private Const SCREEN_ID = "EMSS250"
Private Const TITLE_NAME = "รายการงานค้างดำเนินการ"

Private mLock As clsLockUI
Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Private mfrmMainMenu As Boolean

Private Enum col
   WARN_NAME
   ORG_NAME
   DOC_TYPE_NAME
   DOC_NO
   BUDGET_EQUIP_TYPE_DESC
   
   BUDGET_EQUIP_TYPE
   WARN_TYPE
   WARN_ID
   Org_ID
   ORG_FULLCODE
   WARN_DESC
   COL_COUNT
End Enum

'==================================== SUB PROGRAM ==============================
Public Property Let FrmMainMenu(val As Boolean)
   mfrmMainMenu = val
End Property

Private Function LoadData() As Boolean
On Error GoTo ErrHandle

   Dim pSASDIN As Long
   Dim pSASDOUT As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim sData As String
   Dim pData() As String
   Dim pMsg As String
   Dim cls As clsPipeData
   Dim i As Long
   
   LoadData = False

   mCArray.Clear
   cmdSelect.Enabled = False
   pSASDIN = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASDIN) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDClear(gSASc, pSASDIN) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASDIN, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASDIN, "BUDGET_EQUIP_TYPE", IIf(gCurrBudgetEquipType = "", "F", gCurrBudgetEquipType)) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSASc, "E2_LstWarning", pSASDIN, pSASDOUT, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
   If Not SASDShow_Return_Get(gSASc, pSASDOUT, , , False) Then GoTo BEFORE_EXIT
   
   sData = gSASc.SASDGetValue(pSASDOUT, "RET_CODE")
   pMsg = gSASc.SASDGetValue(pSASDOUT, "RET_MSG")
   Rowcount = val(SASDGetValue(gSASc, pSASDOUT, "ROWS"))
   
   If Rowcount = 0 Then
      Call MsgBox(GetMsg(No_Data_Found), vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   ReDim pData(col.COL_COUNT - 1) As String
   Set cls = New clsPipeData
   If Not cls.init(gSASc, ColumnPipe, Rowcount, col.COL_COUNT, pSASDOUT) Then GoTo BEFORE_EXIT
   
   Call cls.SetValue(col.BUDGET_EQUIP_TYPE, "BUDGET_EQUIP_TYPE")
   Call cls.SetValue(col.BUDGET_EQUIP_TYPE_DESC, "BUDGET_EQUIP_TYPE_DESC")
   Call cls.SetValue(col.WARN_TYPE, "WARN_TYPE")
   Call cls.SetValue(col.WARN_ID, "WARN_ID")
   Call cls.SetValue(col.WARN_NAME, "WARN_NAME")
   Call cls.SetValue(col.Org_ID, "ORG_ID")
   Call cls.SetValue(col.ORG_FULLCODE, "ORG_FULLCODE")
   Call cls.SetValue(col.ORG_NAME, "ORG_NAME")
   Call cls.SetValue(col.DOC_TYPE_NAME, "DOC_TYPE_NAME")
   Call cls.SetValue(col.DOC_NO, "DOC_NO")
   Call cls.SetValue(col.WARN_DESC, "WARN_DESC")
   
   For i = 0 To Rowcount - 1
      pData(col.BUDGET_EQUIP_TYPE) = cls.GetValue(col.BUDGET_EQUIP_TYPE)
      pData(col.BUDGET_EQUIP_TYPE_DESC) = cls.GetValue(col.BUDGET_EQUIP_TYPE_DESC)
      pData(col.WARN_TYPE) = cls.GetValue(col.WARN_TYPE)
      pData(col.WARN_ID) = cls.GetValue(col.WARN_ID)
      pData(col.WARN_NAME) = cls.GetValue(col.WARN_NAME)
      pData(col.Org_ID) = cls.GetValue(col.Org_ID)
      pData(col.ORG_FULLCODE) = cls.GetValue(col.ORG_FULLCODE)
      pData(col.ORG_NAME) = cls.GetValue(col.ORG_NAME)
      pData(col.DOC_TYPE_NAME) = cls.GetValue(col.DOC_TYPE_NAME)
      pData(col.DOC_NO) = cls.GetValue(col.DOC_NO)
      pData(col.WARN_DESC) = cls.GetValue(col.WARN_DESC)
      
      mCArray.Add pData
   Next i
   
   mCGridEX.Rebind
   cmdSelect.Enabled = True
   LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASDIN)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASDIN, pSASDOUT)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

'================================== EVENT GRID ======================================

Private Function InitGrid() As Boolean
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   
   Call Grid_Init_Default(grdData, False, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "การดำเนินการ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เครื่องจักรกลต้นสังกัด/ที่แจ้งเรื่อง ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทเอกสาร", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เอกสาร", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทเงิน", 3, jgexAlignLeft)
   
   m_TotalWidth = 15
   
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 400)
   Call mCArray.init(col.COL_COUNT)
   Call mCGridEX.InitObject(grdData, mCArray, , False)
   
   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True
   grdData.AllowEdit = False

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "initGrid")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub grdData_DblClick()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call SelectData
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'================================== EVENT FORM ======================================

Private Sub Form_Load()
On Error GoTo ErrHandle

   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If

   
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   
   Call InitForm_Style(Me, True, True)
   Call InitGrid
   Call LoadData
   
   txtCode.Text = gUser.Org_Code & "-" & gUser.Org_SubCode
   txtName.Text = gUser.ORG_NAME
   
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

   If Not mLock.LockUI Then
      Exit Sub
   End If

   frmMain.cStatusBar1.FormNo = SCREEN_ID
   frmMain.lblScreenName.Caption = TITLE_NAME

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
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
   Set frmEMSS250 = Nothing
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'======================================= BUTTON ================================

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If


   If mfrmMainMenu Then
      Unload Me
      GoTo BEFORE_EXIT
   End If
   
   Call Openform_Child(frmEMSM201, frmMain.hwnd, True)
  
   If gCurrBudgetEquipType = gBudgetEquipType.Gov_Code Then
      frmEMSM201.stbMainMenu.Selected(1) = True
   Else
      frmEMSM201.stbMainMenu.Selected(0) = True
   End If
   
   Unload Me


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSelect_Click()
On Error GoTo ErrHandle

   Call SelectData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSelect_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Function SelectData()
On Error GoTo ErrHandle
   Dim pWarnType As String
   Dim frm As Form
   pWarnType = mCArray(grdData.row, col.WARN_TYPE)
   gCurrBudgetEquipType = mCArray(grdData.row, col.BUDGET_EQUIP_TYPE)
   
   If gCurrBudgetEquipType = gBudgetEquipType.Gov_Code Then
      frmMain.lblBudEquipType = gBudgetEquipType.Gov_Desc
   Else
      frmMain.lblBudEquipType = gBudgetEquipType.NonGov_Desc
   End If

         
   Select Case pWarnType
      Case "R"
         Set frm = New frmEMSS201
         frm.From_EMSS250 = True
         frm.MENU = mfrmMainMenu
         frm.docNo = mCArray(grdData.row, col.DOC_NO)
      Case "M"
         Set frm = New frmEMSS276
         frm.From_EMSS250 = True
         frm.MENU = mfrmMainMenu
         frm.docNo = mCArray(grdData.row, col.DOC_NO)
      Case "S"
         Set frm = New frmEMSS203
         frm.From_EMSS250 = True
         frm.MENU = mfrmMainMenu
         frm.setSCREEN_ID = Enum_EQUIP_TRAN.Send
         frm.BudgetType = mCArray(grdData.row, col.BUDGET_EQUIP_TYPE)
         frm.docNo = mCArray(grdData.row, col.DOC_NO)
      Case "C"
         Set frm = New frmEMSS203
         frm.From_EMSS250 = True
         frm.MENU = mfrmMainMenu
         frm.setSCREEN_ID = Enum_EQUIP_TRAN.Recieve
         frm.BudgetType = mCArray(grdData.row, col.BUDGET_EQUIP_TYPE)
         frm.docNo = mCArray(grdData.row, col.DOC_NO)
      Case "A"
         Set frm = New frmEMSS203
         frm.From_EMSS250 = True
         frm.MENU = mfrmMainMenu
         frm.setSCREEN_ID = Enum_EQUIP_TRAN.AddEq
         frm.BudgetType = mCArray(grdData.row, col.BUDGET_EQUIP_TYPE)
         frm.WarnID = mCArray(grdData.row, col.WARN_ID)
   End Select
   
   Load frm
   Call ChangeBudgetEquipType(gCurrBudgetEquipType)
   Call Openform_Child(frm, , True)
     
BEFORE_EXIT:
   Unload Me
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectData")
   Err.Raise gErrhandler.LastErrNo, "SelectData", gErrhandler.LastErrMsg
End Function

