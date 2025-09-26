VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS869 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   11280
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   14610
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   11280
   ScaleWidth      =   14610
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
         FormatStyle(1)  =   "frmEMSS869.frx":0000
         FormatStyle(2)  =   "frmEMSS869.frx":015C
         FormatStyle(3)  =   "frmEMSS869.frx":020C
         FormatStyle(4)  =   "frmEMSS869.frx":02C0
         FormatStyle(5)  =   "frmEMSS869.frx":0398
         FormatStyle(6)  =   "frmEMSS869.frx":0450
         FormatStyle(7)  =   "frmEMSS869.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmEMSS869.frx":0550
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
Attribute VB_Name = "frmEMSS869"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmEMSS869"
Private Const SCREEN_ID = "EMSS869"
Private Const TITLE_NAME = "เครื่องจักรกลอนุมัติจำหน่าย จากศูนย์เครื่องจักรกลอื่น"

Private mLock As clsLockUI
Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Private mfrmMainMenu As Boolean
Private lBudgetType As String
Private Const CONST_COL_COUNT = 9

Private Enum COL
   DOH_NO = 0
   BUDGET_PERIOD
   OWNER_ORG_FULLCODE
   OWNER_ORG_NAME
   JN1_ORG_FULLCODE
   JN1_ORG_NAME
   DOH_ID
   BUDGET_YEAR
   TIMES_NO
End Enum

'==================================== SUB PROGRAM ==============================
Public Property Let SetfrmMainMenu(val As Boolean)
   mfrmMainMenu = val
End Property

Public Property Let SetBudgetType(val As String)
   lBudgetType = val
End Property

Private Function LoadData() As Boolean
   On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim sData As String
   Dim pData(CONST_COL_COUNT) As String
   Dim i As Long

   'ข้อมูลสำหรับเก็บลง pipe
   Dim out_DOH_ID As String
   Dim out_DOH_NO As String
   Dim out_BUDGET_YEAR As String
   Dim out_TIMES_NO As String
   Dim out_OWNER_ORG_FULLCODE As String
   Dim out_OWNER_ORG_NAME As String
   Dim out_JN1_ORG_FULLCODE As String
   Dim out_JN1_ORG_NAME As String

   'ตัวเลขบอกลำดับข้อมูลบน pipe
   Dim lng_DOH_ID As Long
   Dim lng_DOH_NO As Long
   Dim lng_BUDGET_YEAR As Long
   Dim lng_TIMES_NO As Long
   Dim lng_OWNER_ORG_FULLCODE As Long
   Dim lng_OWNER_ORG_NAME As Long
   Dim lng_JN1_ORG_FULLCODE As Long
   Dim lng_JN1_ORG_NAME As Long

   Dim blnEOF As Boolean

   LoadData = False

   mCArray.Clear
   cmdSelect.enabled = False
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", "2") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", lBudgetType) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, "E8_LstWarning", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode, , , False) Then GoTo BEFORE_EXIT

   out_DOH_ID = SASDGetValue(gSaSc, rcode, "DOH_ID")
   out_DOH_NO = SASDGetValue(gSaSc, rcode, "DOH_NO")
   out_BUDGET_YEAR = SASDGetValue(gSaSc, rcode, "BUDGET_YEAR")
   out_TIMES_NO = SASDGetValue(gSaSc, rcode, "TIMES_NO")
   out_OWNER_ORG_FULLCODE = SASDGetValue(gSaSc, rcode, "OWNER_ORG_FULLCODE")
   out_OWNER_ORG_NAME = SASDGetValue(gSaSc, rcode, "OWNER_ORG_NAME")
   out_JN1_ORG_FULLCODE = SASDGetValue(gSaSc, rcode, "JN1_ORG_FULLCODE")
   out_JN1_ORG_NAME = SASDGetValue(gSaSc, rcode, "JN1_ORG_NAME")

   Rowcount = val(SASDGetValue(gSaSc, rcode, ROW_COUNT))
   
   lng_DOH_ID = 1
   lng_DOH_NO = 1
   lng_BUDGET_YEAR = 1
   lng_TIMES_NO = 1
   lng_OWNER_ORG_FULLCODE = 1
   lng_OWNER_ORG_NAME = 1
   lng_JN1_ORG_FULLCODE = 1
   lng_JN1_ORG_NAME = 1
   
   For i = 0 To Rowcount - 1
      pData(COL.DOH_ID) = Trim$(GetParam(out_DOH_ID, lng_DOH_ID, blnEOF))
      pData(COL.DOH_NO) = Trim$(GetParam(out_DOH_NO, lng_DOH_NO, blnEOF))
      pData(COL.DOH_NO) = Format_Machine(pData(COL.DOH_NO))
      pData(COL.BUDGET_YEAR) = Trim$(GetParam(out_BUDGET_YEAR, lng_BUDGET_YEAR, blnEOF))
      pData(COL.TIMES_NO) = Trim$(GetParam(out_TIMES_NO, lng_TIMES_NO, blnEOF))
      pData(COL.OWNER_ORG_FULLCODE) = Format_Org(Trim$(GetParam(out_OWNER_ORG_FULLCODE, lng_OWNER_ORG_FULLCODE, blnEOF)))
      pData(COL.OWNER_ORG_NAME) = pData(COL.OWNER_ORG_FULLCODE) & ":" & Trim$(GetParam(out_OWNER_ORG_NAME, lng_OWNER_ORG_NAME, blnEOF))
      pData(COL.JN1_ORG_FULLCODE) = Format_Org(Trim$(GetParam(out_JN1_ORG_FULLCODE, lng_JN1_ORG_FULLCODE, blnEOF)))
      pData(COL.JN1_ORG_NAME) = pData(COL.JN1_ORG_FULLCODE) & ":" & Trim$(GetParam(out_JN1_ORG_NAME, lng_JN1_ORG_NAME, blnEOF))
      
      pData(COL.BUDGET_PERIOD) = pData(COL.BUDGET_YEAR) & "/" & pData(COL.TIMES_NO)
      mCArray.Add pData
   Next i

   mCGridEx.Rebind
   cmdSelect.enabled = True
   LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

'================================== EVENT GRID ======================================

Private Function InitGrid() As Boolean
   On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   
   Call Grid_Init_Default(grdData, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปี/ครั้งที่", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสศูนย์เครื่องจักรกลต้นสังกัด", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อศูนย์เครื่องจักรกลต้นสังกัด", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสศูนย์เครื่องจักรกลที่จัดทำ", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อศูนย์เครื่องจักรกลที่จัดทำ จน.1", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "DOH_ID", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบประมาณที่อนุมัติจำหน่าย", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ครั้งที่อนุมัติจำหน่าย", 0, jgexAlignLeft, , , False)
   m_TotalWidth = 14
   
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 400)
   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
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
   
   If grdData.Rowcount <= 0 Then GoTo BEFORE_EXIT
   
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

   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   
   Call InitForm_Style(Me, True, True)
   Call InitGrid
   Call LoadData
   
   txtCode.Text = gUser.Org_Code & "-" & gUser.Org_SubCode
   txtName.Text = gUser.Org_Name
   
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
   Set mCGridEx = Nothing
   Set mCArray = Nothing
   Set frmEMSS869 = Nothing
   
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
   
   Call Openform_Child(frmMainMenu, , True) ' frmMain.hwnd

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

   Dim frm As frmEMSS840
   Set frm = New frmEMSS840
   frm.EMSS840 = True
   frm.MENU = mfrmMainMenu
   frm.SetBudgetYear = mCArray(grdData.Row, COL.BUDGET_YEAR)
   frm.SetPeriod = mCArray(grdData.Row, COL.TIMES_NO)
   frm.SetBudgetType = lBudgetType
   frm.gOBJECT_CODE = "EMSS840-" & lBudgetType
   gCurrBudgetEquipType = lBudgetType
   Load frm

   Call Openform_Child(frm, , True)
   
BEFORE_EXIT:
   Unload Me
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectData")
   Err.Raise gErrhandler.LastErrNo, "SelectData", gErrhandler.LastErrMsg
End Function
