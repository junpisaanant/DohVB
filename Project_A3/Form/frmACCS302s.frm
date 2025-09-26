VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS302s 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ข้อมูลการขอเบิกเงิน [ACCS302s]"
   ClientHeight    =   7065
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   9495
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7065
   ScaleWidth      =   9495
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1965
      Left            =   30
      TabIndex        =   16
      Top             =   30
      Width           =   9400
      Begin VB.ComboBox cboRefNoOption 
         Height          =   315
         Left            =   1770
         Style           =   2  'Dropdown List
         TabIndex        =   27
         Top             =   1980
         Width           =   2985
      End
      Begin VB.ComboBox cboStatus 
         Height          =   315
         Left            =   7140
         Style           =   2  'Dropdown List
         TabIndex        =   11
         Top             =   1530
         Width           =   1815
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   375
         Left            =   7740
         TabIndex        =   13
         Top             =   750
         Width           =   1335
      End
      Begin VB.CommandButton cmdCalen 
         Height          =   315
         Left            =   2970
         Picture         =   "frmACCS302s.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   4
         Top             =   750
         Width           =   375
      End
      Begin VB.CommandButton cmdCalenTo 
         Height          =   315
         Left            =   5460
         Picture         =   "frmACCS302s.frx":0700
         Style           =   1  'Graphical
         TabIndex        =   6
         Top             =   750
         Width           =   375
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   375
         Left            =   7740
         TabIndex        =   12
         Top             =   345
         Width           =   1335
      End
      Begin VB.CommandButton cmdFind 
         Caption         =   "..."
         Enabled         =   0   'False
         Height          =   315
         Left            =   2550
         TabIndex        =   1
         TabStop         =   0   'False
         Top             =   330
         Width           =   375
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "Frame3"
         Height          =   375
         Left            =   3480
         TabIndex        =   17
         Top             =   1500
         Width           =   2895
         Begin VB.ComboBox cboReqType 
            Height          =   315
            Left            =   780
            Style           =   2  'Dropdown List
            TabIndex        =   10
            Top             =   30
            Width           =   1935
         End
         Begin VB.Label Label9 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "ประเภท"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   -60
            TabIndex        =   18
            Top             =   60
            Width           =   735
         End
      End
      Begin EMS.SmartTextBox txtReqNoFrom 
         Height          =   315
         Left            =   1785
         TabIndex        =   7
         Top             =   1140
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   16777215
         DisableForeColor=   0
         MaxLength       =   10
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         Id              =   ""
         FixLength       =   -1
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
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Index           =   0
         Left            =   1785
         TabIndex        =   3
         Top             =   750
         Width           =   1140
         _ExtentX        =   2011
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Index           =   1
         Left            =   4245
         TabIndex        =   5
         Top             =   750
         Width           =   1140
         _ExtentX        =   2011
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Left            =   2970
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   345
         Width           =   4260
         _ExtentX        =   7514
         _ExtentY        =   556
         BackColor       =   14737632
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
      Begin MSMask.MaskEdBox mskOrg 
         Height          =   315
         Left            =   1785
         TabIndex        =   0
         Top             =   345
         Width           =   720
         _ExtentX        =   1270
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         BackColor       =   16777215
         ForeColor       =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtReqNoTo 
         Height          =   315
         Left            =   4245
         TabIndex        =   8
         Top             =   1140
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   16777215
         DisableForeColor=   0
         MaxLength       =   10
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         Id              =   ""
         FixLength       =   -1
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
      Begin EMS.SmartTextBox txtA1PvNo 
         Height          =   315
         Left            =   1785
         TabIndex        =   9
         Top             =   1530
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   16777215
         DisableForeColor=   0
         MaxLength       =   20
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
      Begin VB.Label lblRefNoOption 
         BackColor       =   &H00FFFFFF&
         Caption         =   "           อื่นๆ"
         Height          =   165
         Left            =   690
         TabIndex        =   28
         Top             =   2070
         Width           =   915
      End
      Begin VB.Label lblReqNoTo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3450
         TabIndex        =   25
         Top             =   1200
         Width           =   375
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ขอเบิก"
         ForeColor       =   &H00000000&
         Height          =   330
         Left            =   165
         TabIndex        =   24
         Top             =   780
         Width           =   1500
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   330
         Left            =   3405
         TabIndex        =   23
         Top             =   780
         Width           =   420
      End
      Begin VB.Label lblReqNo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลขที่ฎีกา"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   690
         TabIndex        =   22
         Top             =   1200
         Width           =   975
      End
      Begin VB.Label lblOrg 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "หน่วยงาน"
         ForeColor       =   &H00FF0000&
         Height          =   330
         Left            =   945
         TabIndex        =   21
         Top             =   390
         Width           =   720
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "สถานะ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   6150
         TabIndex        =   20
         Top             =   1560
         Width           =   735
      End
      Begin VB.Label Label8 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลขที่เอกสารอ้างอิง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   360
         TabIndex        =   19
         Top             =   1590
         Width           =   1305
      End
   End
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   30
      TabIndex        =   14
      Top             =   6660
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   8120
      TabIndex        =   15
      Top             =   6660
      Width           =   1335
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4620
      Left            =   30
      TabIndex        =   26
      Top             =   2010
      Width           =   9405
      _ExtentX        =   16589
      _ExtentY        =   8149
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      HeaderStyle     =   3
      MethodHoldFields=   -1  'True
      AllowEdit       =   0   'False
      BorderStyle     =   3
      GroupByBoxVisible=   0   'False
      RowHeaders      =   -1  'True
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmACCS302s.frx":0E00
      FormatStyle(2)  =   "frmACCS302s.frx":0F5C
      FormatStyle(3)  =   "frmACCS302s.frx":100C
      FormatStyle(4)  =   "frmACCS302s.frx":10C0
      FormatStyle(5)  =   "frmACCS302s.frx":1198
      FormatStyle(6)  =   "frmACCS302s.frx":1250
      ImageCount      =   0
      PrinterProperties=   "frmACCS302s.frx":1330
   End
End
Attribute VB_Name = "frmACCS302s"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS302s"
Private Const SCREEN_ID = "ACCS302s"
Private Const TITLE_NAME = "ข้อมูลการขอเบิกเงิน"
Private CountAct As Long
Private mClsOrg As clsOrg

Private Enum COL
   SEQUENCE = 0
   REQ_NO
   req_date
   doc_no_disp
   TOTAL_DOC_AMT
   TOTAL_REQ_AMT
   REQ_NAME
   LOADED_DATE
   SAP_R3_NO
   TRANSFERRED_DATE
   RECEIVE_BOOK_NO
   PV_TYPE
   REQ_ID
   REQ_PER_ID
   REMAIN_AMT
   REQ_REF
   doc_no
   
   C_PAY_PERIOD_NO
   count
End Enum

Private mORG_ID As String
Private mFROM_DATE As String
Private mTO_DATE As String
Private mFROM_REQ_NO As String
Private mTO_REQ_NO As String
Private mREF_DOC_NO As String
Private mREQ_TYPE As String
Private mStatus As String
Private mREF_NO_OPTION As String
Private mSRH_OPTION As String

Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Private engine As String
Dim blnEOF As Boolean
Private Const CONST_CODE = 1
Private sCode As String
Private code As String
Private sRefDocNo As String
Private sDocDate As String
Private reqID As String
Private reqNO As String
Private m_CANCEL As Boolean
Private mReqType As String
Private mSrhOption As String
Private mPvType As String
Private mReqPerID As String
Private mReqName As String
Private mRemainAmt As String
Private mStatus_N As Boolean
Private mFromSearch As Boolean
Private mServiceOption As String
Private mReqRef As String
Private mPayPeriodNo As String

Public Property Get gPayPeriodNo() As String
   gPayPeriodNo = mPayPeriodNo
End Property

Public Property Let P_FROM_SEARCH(value As Boolean)
   mFromSearch = value
End Property

Public Property Let P_ORG_CODE(value As String)
   mskOrg.Text = value
End Property

Public Property Let P_ORG_ID(value As String)
   mClsOrg.ORG_ID = value
End Property

Public Property Let P_ORG_NAME(value As String)
   txtOrgName.Text = value
End Property

Public Property Get gREF_DOC_NO() As String
   gREF_DOC_NO = sRefDocNo
End Property

Public Property Get gREQ_NO() As String
   gREQ_NO = reqNO
End Property

Public Property Get gCode() As String
   gCode = code
End Property

Public Property Get gORG_NAME() As String
   gORG_NAME = mClsOrg.ORG_NAME
End Property

Public Property Get gORG_CODE() As String
   gORG_CODE = mClsOrg.ORG_FULLCODE
End Property

Public Property Get gORG_ID() As String
   gORG_ID = mClsOrg.ORG_ID
End Property

Public Property Get gREQ_ID() As String
   gREQ_ID = reqID
End Property

Public Property Get gPV_TYPE() As String
   gPV_TYPE = mPvType
End Property

Public Property Get gDOC_DATE() As String
   gDOC_DATE = sDocDate
End Property

Public Property Get SelectCancel() As Boolean
   SelectCancel = m_CANCEL
End Property

Public Property Get gREQ_PER_ID() As String
   gREQ_PER_ID = mReqPerID
End Property

Public Property Get gREQ_NAME() As String
   gREQ_NAME = mReqName
End Property

Public Property Get gREQ_REF() As String
   gREQ_REF = mReqRef
End Property

Public Property Get gREMAIN_AMT() As String
   gREMAIN_AMT = mRemainAmt
End Property

Public Property Let P_REQ_TYPE(value As String)
   mReqType = value
End Property

Public Property Let P_STATUS_N(P_STATUS_N As Boolean)
   mStatus_N = P_STATUS_N
End Property

Public Property Let P_STATUS(value As String)
   mStatus = value
End Property

Public Property Let P_SRH_OPTION(value As String)
   mSrhOption = value
End Property

Public Property Let P_SERVICE_OPTION(value As String)
   mServiceOption = value
End Property

Private Sub cboReqType_Click()
On Error GoTo ErrHandle
   
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboReqType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboStatus_Click()
On Error GoTo ErrHandle
      
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboStatus_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClear_Click()
On Error GoTo ErrHandle

   Call ClearField

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   m_CANCEL = True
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

Private Sub cmdFind_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

      Call OnCmdOrgClick(mskOrg, txtOrgName, mClsOrg, ONLY_CENTER_ORG)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFind_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetSelectData()
   reqID = mCArray(grdData.Row, COL.REQ_ID)
   reqNO = mCArray(grdData.Row, COL.REQ_NO)
   mPvType = mCArray(grdData.Row, COL.PV_TYPE)
   sRefDocNo = mCArray(grdData.Row, COL.doc_no)
   sDocDate = DateDMY2YMD(mCArray(grdData.Row, COL.req_date))
   mReqPerID = mCArray(grdData.Row, COL.REQ_PER_ID)
   mReqName = mCArray(grdData.Row, COL.REQ_NAME)
   mRemainAmt = mCArray(grdData.Row, COL.REMAIN_AMT)
   mReqRef = mCArray(grdData.Row, COL.REQ_REF)
   mPayPeriodNo = mCArray(grdData.Row, COL.C_PAY_PERIOD_NO)
   m_CANCEL = False
End Sub

Private Sub cmdSelect_Click()
On Error GoTo ErrHandle

   If mCArray.ItemCount > 0 Then
      SetSelectData
      Call DoExit
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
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

   If Not LoadData Then GoTo BEFORE_EXIT

      cmdSelect.Enabled = True
      Call ClearData

BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearch_Click")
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

'   frmMain.lblScreenName.caption = TITLE_NAME
'   frmMain.cStatusBar1.FormNo = SCREEN_ID
  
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

Private Sub Form_Load()
On Error GoTo ErrHandle

   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   Set mClsOrg = New clsOrg
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   
   Me.tag = SCREEN_ID

   Call InitForm_Style(Me, True, True)
   Call initGrid

   cmdCalen.Picture = LoadResPicture("CALENDAR", 0)
   cmdCalenTo.Picture = LoadResPicture("CALENDAR", 0)
   If Not mFromSearch Then
      mClsOrg.ORG_FULLCODE = gUser.ORG_FULLCODE
      mClsOrg.ORG_NAME = gUser.ORG_NAME
      mClsOrg.ORG_ID = gUser.ORG_ID
   Else
      mskOrg.Enabled = False
      cmdFind.Enabled = False
   End If
   
   If Len(mReqType) <> 0 Then
      Select Case mReqType
         Case 1
            cboReqType.listindex = 0
         Case 2
            cboReqType.listindex = 1
      End Select
      cboReqType.Enabled = False
   End If
   If Not mStatus_N Then
      If Len(mStatus) <> 0 Then
         Select Case mStatus
            Case "Y"
               cboStatus.listindex = 0
            Case "N"
               cboStatus.listindex = 1
         End Select
         cboStatus.Enabled = False
      End If
   Else
      cboStatus.listindex = 1
      cboStatus.Enabled = False
   End If
      
   m_CANCEL = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub cmdCalen_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
Call ClickCalendar(mskDate(0))
If Not mLock Is Nothing Then mLock.UnlockUI
If mskDate(0).Enabled Then mskDate(0).SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCalen_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCalento_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
Call ClickCalendar(mskDate(1))
If Not mLock Is Nothing Then mLock.UnlockUI
If mskDate(1).Enabled Then mskDate(1).SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCalen_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray
   
   m_TotalWidth = 310
   
   Call Grid_Init_Default(grdData, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 20, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ฎีกา", 50, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ขอเบิก", 50, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เอกสารอ้างอิง", 80, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 50, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินขอเบิก", 60, jgexAlignRight)

   
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)

   Call mCArray.Init(COL.count)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
      
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   
   Call InitData

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim rowCount As Long
Dim sData As String
Dim pData() As String
Dim i As Long
Dim pCode As String
Dim pMsg As String
Dim cls As clsPipeData
   LoadData = False
   If mCArray.ItemCount > 0 Then: mCArray.Clear

   'Validate
   If Not ValidateData Then GoTo BEFORE_EXIT

   mREF_DOC_NO = txtA1PvNo.Text
   mFROM_DATE = DateDMY2YMD(mskDate(0).Text)
   mTO_DATE = DateDMY2YMD(mskDate(1).Text)
   mFROM_REQ_NO = txtReqNoFrom.Text
   mTO_REQ_NO = txtReqNoTo.Text

   If cboReqType.listindex = 2 Then
      mREQ_TYPE = "A"
   Else
      mREQ_TYPE = cboReqType.listindex + 1
   End If
   
   If cboStatus.listindex = 0 Then
      mStatus = "Y"
   ElseIf cboStatus.listindex = 1 Then
      mStatus = "N"
   Else
      mStatus = "A"
   End If
   
   
   pSASD = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mskOrg.tag) Then: GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FROM_DATE", mFROM_DATE) Then: GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TO_DATE", mTO_DATE) Then: GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FROM_REQ_NO", mFROM_REQ_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TO_REQ_NO", mTO_REQ_NO) Then: GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REF_DOC_NO", mREF_DOC_NO) Then: GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REQ_TYPE", mREQ_TYPE) Then: GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "STATUS", mStatus) Then: GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SRH_OPTION", mSrhOption) Then: GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", mServiceOption) Then: GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, "A3_LstRequest", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
      
   If Not SASDShow_Return_Get(gSaSc, rcode) Then: GoTo BEFORE_EXIT
      
      sData = gSaSc.SASDGetValue(rcode, "ROW_COUNT")
   rowCount = val(sData)
  
   Set cls = New clsPipeData
   
   If Not cls.Init(gSaSc, ColumnPipe, rowCount, COL.count, rcode) Then GoTo BEFORE_EXIT
      
   ReDim pData(COL.count) As String
   
   Call cls.SetValue(COL.REQ_ID, "REQ_ID")
   Call cls.SetValue(COL.REQ_NO, "REQ_NO")
   Call cls.SetValue(COL.req_date, "REQ_DATE")
   Call cls.SetValue(COL.doc_no, "DOC_NO")
   Call cls.SetValue(COL.TOTAL_DOC_AMT, "TOTAL_DOC_AMT")
   Call cls.SetValue(COL.TOTAL_REQ_AMT, "TOTAL_REQ_AMT")
   Call cls.SetValue(COL.LOADED_DATE, "LOADED_DATE")
   Call cls.SetValue(COL.SAP_R3_NO, "SAP_R3_NO")
   Call cls.SetValue(COL.TRANSFERRED_DATE, "TRANSFERRED_DATE")
   Call cls.SetValue(COL.RECEIVE_BOOK_NO, "RECEIVE_BOOK_NO")
   Call cls.SetValue(COL.PV_TYPE, "PV_TYPE")
   Call cls.SetValue(COL.REQ_PER_ID, "REQ_PER_ID")
   Call cls.SetValue(COL.REQ_NAME, "REQ_NAME")
   Call cls.SetValue(COL.REMAIN_AMT, "REMAIN_AMT")
   Call cls.SetValue(COL.REQ_REF, "REQ_REF")
   Call cls.SetValue(COL.C_PAY_PERIOD_NO, "PAY_PERIOD_NO")
   
   For i = 0 To rowCount - 1
      pData(COL.SEQUENCE) = i + 1
      pData(COL.REQ_ID) = cls.GetValue(COL.REQ_ID)
      pData(COL.REQ_NO) = cls.GetValue(COL.REQ_NO)
      pData(COL.req_date) = ThaiDate(cls.GetValue(COL.req_date))
      
      pData(COL.doc_no) = cls.GetValue(COL.doc_no)
      
      pData(COL.TOTAL_DOC_AMT) = Format_Number(cls.GetValue(COL.TOTAL_DOC_AMT))
      pData(COL.TOTAL_REQ_AMT) = Format_Number(cls.GetValue(COL.TOTAL_REQ_AMT))
      pData(COL.PV_TYPE) = cls.GetValue(COL.PV_TYPE)
      pData(COL.REQ_PER_ID) = cls.GetValue(COL.REQ_PER_ID)
      pData(COL.REQ_NAME) = cls.GetValue(COL.REQ_NAME)
      pData(COL.REMAIN_AMT) = Format_Number(cls.GetValue(COL.REMAIN_AMT))
      pData(COL.REQ_REF) = cls.GetValue(COL.REQ_REF)
      
      pData(COL.C_PAY_PERIOD_NO) = cls.GetValue(COL.C_PAY_PERIOD_NO)
      pData(COL.doc_no_disp) = FormatDocNoWithPayPeriodNo(pData(COL.doc_no), pData(COL.C_PAY_PERIOD_NO))
      
      mCArray.Add pData
   Next i
   
   mCGridEx.Rebind
   
   LoadData = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCGridEx = Nothing
   Set mCArray = Nothing
   Set frmACCS302s = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_DblClick()
On Error GoTo ErrHandle
   
   If mCArray.ItemCount > 0 Then
      SetSelectData
      Call DoExit
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control
            
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
          If obj.name = txtOrgName.name And mskOrg.Enabled = False Then
            ' Do Nothing
         Else
            obj.Text = ""
            obj.tag = ""
         End If
      ElseIf (TypeOf obj Is MaskEdBox) Then
         If obj.name = mskOrg.name And mskOrg.Enabled = False Then
            ' Do Nothing
         Else
            obj.Text = ClearMskEd(obj)
            obj.tag = ""
         End If
      End If
   Next obj
   
   If cboReqType.Enabled Then
      cboReqType.listindex = cboReqType.ListCount - 1
   End If
   
   If cboStatus.Enabled Then
      If mStatus_N Then
         cboStatus.listindex = 1
      Else
         cboStatus.listindex = cboStatus.ListCount - 1
      End If
   End If
   
   Call ClearGrid
   Call ClearData

BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearData()

   If Not mFROM_DATE = "" Then mFROM_DATE = ""
   If Not mTO_DATE = "" Then mTO_DATE = ""
   If Not mFROM_REQ_NO = "" Then mFROM_REQ_NO = ""
   If Not mTO_REQ_NO = "" Then mTO_REQ_NO = ""
   If Not mREF_DOC_NO = "" Then mREF_DOC_NO = ""
   If Not mREQ_TYPE = "" Then mREQ_TYPE = ""
   If Not mREF_NO_OPTION = "" Then mREF_NO_OPTION = ""
'   If Not mSRH_OPTION = "" Then mSRH_OPTION = ""
End Sub

Private Sub InitData()

   mskOrg.Text = Format_Org(gUser.ORG_FULLCODE, True)
   txtOrgName.Text = gUser.ORG_NAME
   If gUser.ORG_CENTER = "N" Then
      mskOrg.Enabled = False
      cmdFind.Enabled = False
   End If
   
   If mSrhOption = "Q" Or mSrhOption = "B" Then
      mskOrg.Enabled = False
      cmdFind.Enabled = False
   End If
   
   cmdSelect.Enabled = False
   
   cboReqType.AddItem ("เบิกจ่ายตรงฯ")
   cboReqType.AddItem ("เบิกจ่ายผ่านฯ")
   cboReqType.AddItem ("ทั้งหมด")
   cboReqType.listindex = 2
   
   cboStatus.AddItem ("ปกติ")
   cboStatus.AddItem ("ยกเลิก")
   cboStatus.AddItem ("ทั้งหมด")
   cboStatus.listindex = 2
   
   cboRefNoOption.AddItem ("ยังไม่ได้บันทึก SAP R/3")
   cboRefNoOption.AddItem ("ยังไม่ได้บันทึกเลขที่อ้างอิงการโอนเงิน")
   cboRefNoOption.AddItem ("ยังไม่ได้บันทึกเลขที่อ้างอิงใดๆ")
   cboRefNoOption.AddItem ("ทั้งหมด")
   cboRefNoOption.listindex = 3

End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
   
   Dim enErrType As Enum_ErrorType
   
   ValidateData = False
   
   If gUser.ORG_CENTER = "Y" Then
        If Not AccValidate_Org_Ex(mskOrg, txtOrgName, lblOrg.Caption, True, , ONLY_CENTER_ORG) Then
           mLock.UnlockUI
           If mskOrg.Enabled And mskOrg.Visible Then
              mskOrg.SetFocus
           End If
           GoTo BEFORE_EXIT
        End If
   Else
        If Not AccValidate_Org_Ex(mskOrg, txtOrgName, lblOrg.Caption, True) Then
           mLock.UnlockUI
           If mskOrg.Enabled And mskOrg.Visible Then
              mskOrg.SetFocus
           End If
           GoTo BEFORE_EXIT
        End If
   End If
   
   If Not AccValidate_Date_FromTo_Ex(mskDate(0), mskDate(1), "วันที่ขอเบิก (จาก)", "วันที่ขอเบิก (ถึง)", False, False, False, enErrType) Then
      mLock.UnlockUI
      Select Case enErrType
         Case ERR_TYPE_FROM
            If mskDate(0).Enabled And mskDate(0).Visible Then
               mskDate(0).SetFocus
            End If
         Case ERR_TYPE_TO
            If mskDate(1).Enabled And mskDate(1).Visible Then
               mskDate(1).SetFocus
            End If
      End Select
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_TextBox_FromTo(txtReqNoFrom, txtReqNoTo, lblReqNo.Caption, lblReqNoTo.Caption, False, False, TextBoxStyle_String, enErrType) Then
      mLock.UnlockUI
      Select Case enErrType
         Case ERR_TYPE_FROM
            If txtReqNoFrom.Enabled And txtReqNoFrom.Visible Then
               txtReqNoFrom.SetFocus
            End If
         Case ERR_TYPE_TO
            If txtReqNoTo.Enabled And txtReqNoTo.Visible Then
               txtReqNoTo.SetFocus
            End If
      End Select
      GoTo BEFORE_EXIT
   End If

   ValidateData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Sub mskDate_Change(Index As Integer)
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


Private Sub ClearGrid()
      
   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEx.Rebind
      cmdSelect.Enabled = False
   End If

End Sub

Private Sub mskDate_GotFocus(Index As Integer)
On Error GoTo ErrHandle
   
   Call SetHighLightMaskEdBox(mskDate(Index))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "mskDate_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub mskOrg_Change()
On Error GoTo ErrHandle
   Call ClearGrid
   txtOrgName.Text = ""
   mskOrg.tag = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   If Not Trim$(mskOrg.Text) = gConstOrgFormat Then
      If GetOrg_Acc(mClsOrg, mskOrg, ONLY_CENTER_ORG) Then
         mskOrg.Text = mClsOrg.ORG_FULLCODE
         txtOrgName.Text = mClsOrg.ORG_NAME
         mskOrg.tag = mClsOrg.ORG_ID
      End If
   Else
      Call ClearGrid
      txtOrgName.Text = ""
      mskOrg.tag = ""
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtA1PvNo_Change()
On Error GoTo ErrHandle

   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtA1PvNo_Change")
   Err.Raise gErrhandler.LastErrNo, "txtA1PvNo_Change", gErrhandler.LastErrMsg
End Sub


Private Sub txtA1PvNo_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtA1PvNo)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtA1PvNo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtReqNoFrom_Change()
On Error GoTo ErrHandle
   
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtReqNoFrom_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtReqNoFrom_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtReqNoFrom)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtReqNoFrom_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtReqNoTo_Change()
On Error GoTo ErrHandle
   
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtReqNoTo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtReqNoTo_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtReqNoTo)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtReqNoTo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
