VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS180 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7260
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11820
   LinkTopic       =   "Form1"
   ScaleHeight     =   7260
   ScaleWidth      =   11820
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   6495
      Left            =   90
      TabIndex        =   2
      Top             =   180
      Width           =   11625
      Begin EMS.SmartTextBox txtCode 
         Height          =   315
         Left            =   1845
         TabIndex        =   4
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
         TabIndex        =   3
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
         FormatStyle(1)  =   "frmEMSS180.frx":0000
         FormatStyle(2)  =   "frmEMSS180.frx":015C
         FormatStyle(3)  =   "frmEMSS180.frx":020C
         FormatStyle(4)  =   "frmEMSS180.frx":02C0
         FormatStyle(5)  =   "frmEMSS180.frx":0398
         FormatStyle(6)  =   "frmEMSS180.frx":0450
         FormatStyle(7)  =   "frmEMSS180.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmEMSS180.frx":0550
      End
      Begin EMS.SmartTextBox txtName 
         Height          =   315
         Left            =   2610
         TabIndex        =   6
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
         TabIndex        =   5
         Top             =   45
         Width           =   1260
      End
   End
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   120
      TabIndex        =   1
      Top             =   6705
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   0
      Top             =   6705
      Width           =   1335
   End
End
Attribute VB_Name = "frmEMSS180"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmEMSS180"
Private Const SCREEN_ID = "EMSS180"
Private Const TITLE_NAME = "รายการงานค้างดำเนินการ"

Private mLock As clsLockUI
Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Private mfrmMainMenu As Boolean

Private Enum COL
   TRANS_NAME = 0
   ORG
   DOC_TYPE_NAME
   doc_no
   BUDGET_EQUIP_TYPE_DESC

   'Hide
   
   ORG_FULLCODE
   Org_Name
   BUDGET_EQUIP_TYPE
   WARN_TYPE
   trans_id
   count
End Enum

Public Event FormUnload()

'==================================== SUB PROGRAM ==============================
Public Property Let FrmMainMenu(val As Boolean)
   mfrmMainMenu = val
End Property

Private Function LoadData() As Boolean
   On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim sData As String
   Dim pData(COL.count) As String
   Dim i As Long

   'ข้อมูลสำหรับเก็บลง pipe
   Dim out_TRANS_ID As String
   Dim out_TRANS_NAME As String
   Dim out_ORG_FULLCODE As String
   Dim out_ORG_NAME As String
   Dim out_DOC_TYPE_NAME As String
   Dim out_DOC_NO As String
   Dim out_BUDGET_EQUIP_TYPE As String
   Dim out_BUDGET_EQUIP_TYPE_DESC As String
   Dim out_WARN_TYPE As String
   
   'ตัวเลขบอกลำดับข้อมูลบน pipe
   Dim lng_TRANS_ID As Long
   Dim lng_TRANS_NAME As Long
   Dim lng_ORG_FULLCODE As Long
   Dim lng_ORG_NAME As Long
   Dim lng_DOC_TYPE_NAME As Long
   Dim lng_DOC_NO As Long
   Dim lng_BUDGET_EQUIP_TYPE As Long
   Dim lng_BUDGET_EQUIP_TYPE_DESC As Long
   Dim lng_WARN_TYPE As Long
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
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", IIf(gCurrBudgetEquipType = "", "F", gCurrBudgetEquipType)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "E1_LstWarning", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode, , , False) Then GoTo BEFORE_EXIT

   out_TRANS_ID = SASDGetValue(gSaSc, rcode, "TRANS_ID")
   out_TRANS_NAME = SASDGetValue(gSaSc, rcode, "TRANS_NAME")
   out_ORG_FULLCODE = SASDGetValue(gSaSc, rcode, "ORG_FULLCODE")
   out_ORG_NAME = SASDGetValue(gSaSc, rcode, "ORG_NAME")
   out_DOC_TYPE_NAME = SASDGetValue(gSaSc, rcode, "DOC_TYPE_NAME")
   out_DOC_NO = SASDGetValue(gSaSc, rcode, "DOC_NO")
   out_BUDGET_EQUIP_TYPE = SASDGetValue(gSaSc, rcode, "BUDGET_EQUIP_TYPE")
   out_BUDGET_EQUIP_TYPE_DESC = SASDGetValue(gSaSc, rcode, "BUDGET_EQUIP_TYPE_DESC")
   out_WARN_TYPE = SASDGetValue(gSaSc, rcode, "WARN_TYPE")

   Rowcount = val(SASDGetValue(gSaSc, rcode, row_count))

   lng_TRANS_ID = 1
   lng_TRANS_NAME = 1
   lng_ORG_FULLCODE = 1
   lng_ORG_NAME = 1
   lng_DOC_TYPE_NAME = 1
   lng_DOC_NO = 1
   lng_BUDGET_EQUIP_TYPE = 1
   lng_BUDGET_EQUIP_TYPE_DESC = 1
   lng_WARN_TYPE = 1
   
   For i = 0 To Rowcount - 1
      pData(COL.trans_id) = Trim$(GetParam(out_TRANS_ID, lng_TRANS_ID, blnEOF))
      pData(COL.TRANS_NAME) = Trim$(GetParam(out_TRANS_NAME, lng_TRANS_NAME, blnEOF))
      pData(COL.ORG_FULLCODE) = Format_Org(Trim$(GetParam(out_ORG_FULLCODE, lng_ORG_FULLCODE, blnEOF)))
      pData(COL.Org_Name) = Trim$(GetParam(out_ORG_NAME, lng_ORG_NAME, blnEOF))
      pData(COL.DOC_TYPE_NAME) = Trim$(GetParam(out_DOC_TYPE_NAME, lng_DOC_TYPE_NAME, blnEOF))
      pData(COL.doc_no) = Trim$(GetParam(out_DOC_NO, lng_DOC_NO, blnEOF))
      pData(COL.BUDGET_EQUIP_TYPE) = Trim$(GetParam(out_BUDGET_EQUIP_TYPE, lng_BUDGET_EQUIP_TYPE, blnEOF))
      pData(COL.BUDGET_EQUIP_TYPE_DESC) = Trim$(GetParam(out_BUDGET_EQUIP_TYPE_DESC, lng_BUDGET_EQUIP_TYPE_DESC, blnEOF))
   
      pData(COL.ORG) = pData(COL.ORG_FULLCODE) & " " & pData(COL.Org_Name)
      
      pData(COL.WARN_TYPE) = GetParam(out_WARN_TYPE, lng_WARN_TYPE, blnEOF)
      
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

Private Function initGrid() As Boolean
   On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   
   Call Grid_Init_Default(grdData, False, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "การดำเนินการ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เครื่องจักรกลต้นสังกัด/ที่แจ้งเรื่อง ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทเอกสาร", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เอกสาร", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทเงิน", 3, jgexAlignLeft)
   
   m_TotalWidth = 15
   
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 400)
   Call mCArray.init(COL.count)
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
   
   If mCArray.ItemCount <= 0 Then GoTo BEFORE_EXIT
   If grdData.row < 1 Then GoTo BEFORE_EXIT
   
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
   Call initGrid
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
   Set frmEMSS180 = Nothing
   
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
   
   Call Openform_Child(frmEMSM101, frmMain.hwnd, True)
   
   If gCurrBudgetEquipType = gBudgetEquipType.Gov_Code Then
      frmEMSM101.stbMainMenu.Selected(1) = True
   Else
      frmEMSM101.stbMainMenu.Selected(0) = True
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
   
   Dim frm As Form
   
   Select Case mCArray(grdData.row, COL.WARN_TYPE)
      Case "Y", "S"
         Set frm = New frmEMSS103
         frm.EMSS180 = True
         frm.MENU = mfrmMainMenu
         frm.doc_no = mCArray(grdData.row, COL.doc_no)
         frm.pTrans_id = mCArray(grdData.row, COL.trans_id)
         frm.BudgetEquipType = mCArray(grdData.row, COL.BUDGET_EQUIP_TYPE)
         gCurrBudgetEquipType = mCArray(grdData.row, COL.BUDGET_EQUIP_TYPE)
      Case "A", "B"
         Set frm = New frmEMSS171
         frm.EMSS180 = True
         frm.MENU = mfrmMainMenu
         frm.SET_DOC_NO = mCArray(grdData.row, COL.doc_no)
         gCurrBudgetEquipType = mCArray(grdData.row, COL.BUDGET_EQUIP_TYPE)
      
   End Select

   Load frm

   Call Openform_Child(frm, , True)
   
BEFORE_EXIT:
   Unload Me
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectData")
   Err.Raise gErrhandler.LastErrNo, "SelectData", gErrhandler.LastErrMsg
End Function
