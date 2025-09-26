VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS479 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหารายการรับ Component เพื่อซ่อม"
   ClientHeight    =   6690
   ClientLeft      =   2985
   ClientTop       =   2220
   ClientWidth     =   9135
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6690
   ScaleWidth      =   9135
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame fraCondition 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   2145
      Left            =   60
      TabIndex        =   5
      Top             =   90
      Width           =   9030
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   2
         Left            =   2835
         Style           =   1  'Graphical
         TabIndex        =   23
         TabStop         =   0   'False
         Top             =   1710
         Width           =   315
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   3
         Left            =   4725
         Style           =   1  'Graphical
         TabIndex        =   22
         Top             =   1710
         Width           =   315
      End
      Begin VB.CommandButton cmdOrg 
         Caption         =   "..."
         Height          =   315
         Index           =   1
         Left            =   2400
         TabIndex        =   19
         TabStop         =   0   'False
         Top             =   1020
         Width           =   375
      End
      Begin VB.CommandButton cmdOrg 
         Caption         =   "..."
         Height          =   315
         Index           =   0
         Left            =   2400
         TabIndex        =   15
         TabStop         =   0   'False
         Top             =   660
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   1
         Left            =   4725
         Style           =   1  'Graphical
         TabIndex        =   13
         Top             =   1380
         Width           =   315
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   0
         Left            =   2835
         Style           =   1  'Graphical
         TabIndex        =   12
         TabStop         =   0   'False
         Top             =   1380
         Width           =   315
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   7470
         TabIndex        =   1
         Top             =   630
         Width           =   1335
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   7470
         TabIndex        =   0
         Top             =   270
         Width           =   1335
      End
      Begin EMS.SmartTextBox txtDocNo 
         Height          =   315
         Left            =   1725
         TabIndex        =   8
         Top             =   300
         Width           =   2000
         _ExtentX        =   3519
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
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   0
         Left            =   1725
         TabIndex        =   10
         Top             =   1380
         Width           =   1065
         _ExtentX        =   1879
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   1
         Left            =   3630
         TabIndex        =   11
         Top             =   1380
         Width           =   1065
         _ExtentX        =   1879
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Index           =   0
         Left            =   2790
         TabIndex        =   14
         Top             =   660
         Width           =   3285
         _ExtentX        =   5794
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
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
      Begin MSMask.MaskEdBox mskOrgCode 
         Height          =   315
         Index           =   0
         Left            =   1725
         TabIndex        =   16
         Top             =   660
         Width           =   660
         _ExtentX        =   1164
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Index           =   1
         Left            =   2790
         TabIndex        =   18
         Top             =   1020
         Width           =   3285
         _ExtentX        =   5794
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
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
      Begin MSMask.MaskEdBox mskOrgCode 
         Height          =   315
         Index           =   1
         Left            =   1725
         TabIndex        =   20
         Top             =   1020
         Width           =   660
         _ExtentX        =   1164
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   2
         Left            =   1725
         TabIndex        =   24
         Top             =   1710
         Width           =   1065
         _ExtentX        =   1879
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   3
         Left            =   3630
         TabIndex        =   25
         Top             =   1710
         Width           =   1065
         _ExtentX        =   1879
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label lblDocDateTo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3390
         TabIndex        =   27
         Top             =   1710
         Width           =   180
      End
      Begin VB.Label lblRecDateFrom 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่รับ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1140
         TabIndex        =   26
         Top             =   1710
         Width           =   510
      End
      Begin VB.Label lblOrgTo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1485
         TabIndex        =   21
         Top             =   1035
         Width           =   180
      End
      Begin VB.Label lblOrgFrom 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ศูนย์เครื่องจักรกล จาก"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   90
         TabIndex        =   17
         Top             =   660
         Width           =   1575
      End
      Begin VB.Label lblF126NO 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่ใบโอนย้าย"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   555
         TabIndex        =   9
         Top             =   360
         Width           =   1125
      End
      Begin VB.Label lblDocDateFrom 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่จัดทำ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   960
         TabIndex        =   7
         Top             =   1380
         Width           =   690
      End
      Begin VB.Label llblDocDateTo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3390
         TabIndex        =   6
         Top             =   1380
         Width           =   180
      End
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   90
      TabIndex        =   3
      Top             =   6225
      Width           =   1230
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   7830
      TabIndex        =   4
      Top             =   6240
      Width           =   1230
   End
   Begin GridEX20.GridEX grdData 
      Height          =   1830
      Left            =   60
      TabIndex        =   2
      Top             =   2325
      Width           =   8985
      _ExtentX        =   15849
      _ExtentY        =   3228
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      HideSelection   =   2
      HeaderStyle     =   3
      MethodHoldFields=   -1  'True
      AllowColumnDrag =   0   'False
      AllowEdit       =   0   'False
      BorderStyle     =   2
      GroupByBoxVisible=   0   'False
      RowHeaders      =   -1  'True
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmEMSS479.frx":0000
      FormatStyle(2)  =   "frmEMSS479.frx":015C
      FormatStyle(3)  =   "frmEMSS479.frx":020C
      FormatStyle(4)  =   "frmEMSS479.frx":02C0
      FormatStyle(5)  =   "frmEMSS479.frx":0398
      FormatStyle(6)  =   "frmEMSS479.frx":0450
      FormatStyle(7)  =   "frmEMSS479.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmEMSS479.frx":0550
   End
   Begin GridEX20.GridEX grdDataDetail 
      Height          =   1920
      Left            =   60
      TabIndex        =   28
      Top             =   4230
      Width           =   8985
      _ExtentX        =   15849
      _ExtentY        =   3387
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      HideSelection   =   2
      HeaderStyle     =   3
      MethodHoldFields=   -1  'True
      AllowColumnDrag =   0   'False
      AllowEdit       =   0   'False
      BorderStyle     =   2
      GroupByBoxVisible=   0   'False
      RowHeaders      =   -1  'True
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmEMSS479.frx":0728
      FormatStyle(2)  =   "frmEMSS479.frx":0884
      FormatStyle(3)  =   "frmEMSS479.frx":0934
      FormatStyle(4)  =   "frmEMSS479.frx":09E8
      FormatStyle(5)  =   "frmEMSS479.frx":0AC0
      FormatStyle(6)  =   "frmEMSS479.frx":0B78
      FormatStyle(7)  =   "frmEMSS479.frx":0C58
      ImageCount      =   0
      PrinterProperties=   "frmEMSS479.frx":0C78
   End
End
Attribute VB_Name = "frmEMSS479"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS479"
Private Const TITLE_NAME = "ค้นหารายการรับ Component เพื่อซ่อม"
Private Const SCREEN_ID = "EMSS479"

Private Const CONST_COL_COUNT = 11

Private Const CONST_FROM_ORG_FULLNAME = 0
Private Const CONST_DOH_NO = 1
Private Const CONST_F126_NO = 2
Private Const CONST_DOC_DATE = 3
Private Const CONST_REC_DATE = 4
Private Const CONST_TRANS_ID = 5
Private Const CONST_FROM_ORG_ID = 6
Private Const CONST_FROM_ORG_CODE = 7
Private Const CONST_FROM_ORG_SUBCODE = 8
Private Const CONST_FROM_ORG_NAME = 9
Private Const CONST_DOH_ID = 10

Private Const CONST_D_COL_COUNT = 13

Private Const CONST_D_MAKE_CODE = 0
Private Const CONST_D_PART_CODE = 1
Private Const CONST_D_UNIT_SHORT_NAME = 2
Private Const CONST_D_QUANTITY = 3
Private Const CONST_D_REPAIR_QUANTITY = 4
Private Const CONST_D_TRANS_ID = 5
Private Const CONST_D_TRANS_ORDER_N = 6
Private Const CONST_D_PART_ID = 7
Private Const CONST_D_PART_NAME = 8
Private Const CONST_D_MAKE_ID = 9
Private Const CONST_D_MAKE_NAME = 10
Private Const CONST_D_UNIT_ID = 11
Private Const CONST_D_UNIT_CODE = 12

Private Const CONST_C_ORG_CODE_FROM = 0
Private Const CONST_C_ORG_CODE_TO = 1
Private Const CONST_C_DOC_DATE_FROM = 0
Private Const CONST_C_DOC_DATE_TO = 1
Private Const CONST_C_REC_DATE_FROM = 2
Private Const CONST_C_REC_DATE_TO = 3

Private mCArray As CGrdArray
Private mCGridEx As CGridEX

Private mCArrayDetail As CGrdArray
Private mCGridExDetail As CGridEX

Private mTransID As String
Private mTmpTransID As String
Private mPartID As String
Private mTransOrderN As String
Private mSelectOK As Boolean
Private mF126No As String
Private mDohID As String
Private mDohNo As String

'###############################################
'##                                              Property                                                   ##
'###############################################

Public Property Get SelectOK() As Boolean
   SelectOK = mSelectOK
End Property

Public Property Get TransID() As String
   TransID = mTransID
End Property

Public Property Get PartID() As String
   PartID = mPartID
End Property

Public Property Get TransOrderN() As String
   TransOrderN = mTransOrderN
End Property

Public Property Get F126No() As String
   F126No = mF126No
End Property

Public Property Get DohID() As String
   DohID = mDohID
End Property

Public Property Get DohNo() As String
   DohNo = mDohNo
End Property

'###############################################
'##                                          Form Event                                                  ##
'###############################################

Private Sub Form_Load()
On Error GoTo ErrHandle

   Set mLock = New clsLockUI
   Call mLock.init(Me)
   
   Call InitForm_Style(Me, True, True)
   
   Call InitGrid
   Call InitGridDetail
   Call SetInitControlProperty
   Call SetTabIndex
   Call InitData
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mCArray = Nothing
   Set mCGridEx = Nothing

   Set mLock = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'###############################################
'##                                Command Button Event                                    ##
'###############################################

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not ValidateData Then
      GoTo BEFORE_EXIT
   End If
   
   If Not ListCompForRepair Then
      GoTo BEFORE_EXIT
   End If
   
   If mCArray.ItemCount > 0 Then
      cmdChoose.Enabled = True
   Else
      cmdChoose.Enabled = False
   End If
   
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

Private Sub cmdClear_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearField
   mTmpTransID = ""
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdChoose_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call MyChooseClick
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdChoose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClose_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   mSelectOK = False
   Unload Me
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdClose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDate(Index))
   
   Me.Enabled = True
   If mskDate(Index).Enabled Then
      mskDate(Index).SetFocus
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrg_Click(Index As Integer)
On Error GoTo ErrHandle
   
   Dim frm As frmEMSS815
   Set frm = New frmEMSS815
   
   frm.gAMPHUR_LEVEL = "N" 'ไม่แสดงหมวด
   frm.gSCREEN_ID = "frmEMSS815"
   frm.gTITLE_NAME = "ค้นหาศูนย์เครื่องจักรกล"
   frm.gService_Type = gUser.Org_Level
   frm.show vbModal
   
   If Not frm.SelectCancel Then
      mskOrgCode(Index).Text = Format_Org(frm.gOrg_Code & frm.gORG_SUBCODE)
      txtOrgName(Index).Text = frm.gOrg_Name
   End If
   
   Unload frm
      
   Me.Enabled = True
   If mskOrgCode(Index).Enabled Then
      mskOrgCode(Index).SetFocus
   End If
   
BEFORE_EXIT:
   Set frm = Nothing
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrg_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'###############################################
'##                                     Common Event                                               ##
'###############################################

Private Sub grdData_SelectionChange()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If grdData.row <= 0 Then
      GoTo BEFORE_EXIT
   End If
   
   mTransID = mCArray(grdData.row, CONST_TRANS_ID)
   
   If Not GetCompForRepair Then
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_SelectionChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdDataDetail_DblClick()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call MyChooseClick
   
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

Private Sub mskDate_GotFocus(Index As Integer)
On Error GoTo ErrHandle
   
   Call SetHighLightMaskEdBox(mskDate(Index))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_GotFocus(Index As Integer)
On Error GoTo ErrHandle
   
   Call SetHighLightMaskEdBox(mskOrgCode(Index))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   Dim OrgCode As String
   Dim OrgSubCode As String
   Dim OrgName As String
   Dim OrgID As String
   
   If Not GetOrg(OrgCode, OrgSubCode, OrgID, OrgName, Format_Org(mskOrgCode(Index).Text, False)) Then
      txtOrgName(Index).Text = ""
      GoTo BEFORE_EXIT
   End If
   
   txtOrgName(Index).Text = OrgName
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'###############################################
'##                                         Sub & Function                                            ##
'###############################################

Private Sub InitData()
On Error GoTo ErrHandle
   
   Dim i As Integer
   
   Me.Caption = TITLE_NAME & " [" & SCREEN_ID & "]"
   
   Screen.MousePointer = vbDefault
   cmdChoose.Enabled = False
   
    For i = 0 To cmdDate.count - 1
        cmdDate(i).Picture = LoadResPicture("CALENDAR", 0)
    Next i
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitData")
   err.Raise gErrhandler.LastErrNo, "InitData", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle

   Dim Index As Integer
   Dim obj As control
   
   For Each obj In Me
      If Not TypeOf obj Is Label And Not TypeOf obj Is Frame Then
         obj.TabStop = True
      End If
   Next
   
   Index = 0
   txtDocNo.TabIndex = Index
   Index = Index + 1
   mskOrgCode(CONST_C_ORG_CODE_FROM).TabIndex = Index
   Index = Index + 1
   cmdOrg(CONST_C_ORG_CODE_FROM).TabIndex = Index
   Index = Index + 1
   mskOrgCode(CONST_C_ORG_CODE_TO).TabIndex = Index
   Index = Index + 1
   cmdOrg(CONST_C_ORG_CODE_TO).TabIndex = Index
   Index = Index + 1
   mskDate(CONST_C_DOC_DATE_FROM).TabIndex = Index
   Index = Index + 1
   cmdDate(CONST_C_DOC_DATE_FROM).TabIndex = Index
   Index = Index + 1
   mskDate(CONST_C_DOC_DATE_TO).TabIndex = Index
   Index = Index + 1
   cmdDate(CONST_C_DOC_DATE_TO).TabIndex = Index
   Index = Index + 1
   mskDate(CONST_C_REC_DATE_FROM).TabIndex = Index
   Index = Index + 1
   cmdDate(CONST_C_REC_DATE_FROM).TabIndex = Index
   Index = Index + 1
   mskDate(CONST_C_REC_DATE_TO).TabIndex = Index
   Index = Index + 1
   cmdDate(CONST_C_REC_DATE_TO).TabIndex = Index
   Index = Index + 1
   cmdSearch.TabIndex = Index
   Index = Index + 1
   cmdClear.TabIndex = Index
   Index = Index + 1
   grdData.TabIndex = Index
   Index = Index + 1
   cmdChoose.TabIndex = Index
   Index = Index + 1
   cmdClose.TabIndex = Index

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub SetInitControlProperty()
On Error GoTo ErrHandle
   
   txtDocNo.MaxLength = 20
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetInitControlProperty")
   err.Raise gErrhandler.LastErrNo, "SetInitControlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub MyChooseClick()
On Error GoTo ErrHandle

   mSelectOK = True
   
   mTransID = mCArrayDetail(grdDataDetail.row, CONST_D_TRANS_ID)
   mPartID = mCArrayDetail(grdDataDetail.row, CONST_D_PART_ID)
   mTransOrderN = mCArrayDetail(grdDataDetail.row, CONST_D_TRANS_ORDER_N)
   
   mDohID = mCArray(grdData.row, CONST_DOH_ID)
   mDohNo = mCArray(grdData.row, CONST_DOH_NO)
   mF126No = mCArray(grdData.row, CONST_F126_NO)
   
   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyChooseClick")
   err.Raise gErrhandler.LastErrNo, "MyChooseClick", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle

   Dim obj As control
            
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      End If
      If TypeOf obj Is MaskEdBox Then
         obj.Text = ClearMskEd(obj)
      End If
   Next
   
   mTransID = ""
   mPartID = ""
   mTransOrderN = ""
   
   mCArray.Clear
   mCGridEx.Rebind
   
   mCArrayDetail.Clear
   mCGridExDetail.Rebind
   
   cmdChoose.Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub InitGrid()
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   
   Set mCGridEx = New CGridEX
   Set mCArray = New CGrdArray

   Call Grid_Init_Default(grdData, True, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เครื่องจักรกลที่ส่ง", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบโอนย้าย", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่เอกสาร", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่รับ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "TRANS_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "FROM_ORG_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "FROM_ORG_CODE", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "FROM_ORG_SUBCODE", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "FROM_ORG_NAME", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "DOH_ID", 0, jgexAlignCenter, , , False)

   m_TotalWidth = 18

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   Call mCGridEx.Rebind
     
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True

BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
    err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub InitGridDetail()
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   
   Set mCGridExDetail = New CGridEX
   Set mCArrayDetail = New CGrdArray

   Call Grid_Init_Default(grdDataDetail, True, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสยี่ห้อ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขพัสดุ", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยนับ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวน", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนที่ซ่อม", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "TRANS_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "TRANS_ORDER_N", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PART_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PART_NAME", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "MAKE_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "MAKE_NAME", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "UNIT_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "UNIT_CODE", 0, jgexAlignCenter, , , False)
   
   m_TotalWidth = 16

   Call CrateGrid(grdDataDetail, m_GXColumns, m_TotalWidth)
   Call mCArrayDetail.init(CONST_D_COL_COUNT)
   Call mCGridExDetail.InitObject(grdDataDetail, mCArrayDetail, , False)
   Call mCGridExDetail.Rebind
     
   mCGridExDetail.AutoSortColumn = False
   mCGridExDetail.NotColumnResize = True

BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "InitGridDetail")
    err.Raise gErrhandler.LastErrNo, "InitGridDetail", gErrhandler.LastErrMsg
End Sub

Private Function ListCompForRepair() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim i As Integer
   Dim lngRowCount As Long
   Dim lngColCount As Long
   Dim pData() As String
   Dim cls As clsPipeData

   ListCompForRepair = False
   
   strServiceName = "E4_LstCompForRepair"

   mCArray.Clear
   mCGridEx.Rebind

   lngSin = gSASc.SASDAlloc

   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If

   'Add Var
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", gCurrBudgetType) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "F126_NO", Trim$(txtDocNo.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "F_ORG_CODE", SmartIIf(mskOrgCode(CONST_C_ORG_CODE_FROM).Text = gConstOrgFormat, "", Format_Org(mskOrgCode(CONST_C_ORG_CODE_FROM).Text, False))) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "T_ORG_CODE", SmartIIf(mskOrgCode(CONST_C_ORG_CODE_TO).Text = gConstOrgFormat, "", Format_Org(mskOrgCode(CONST_C_ORG_CODE_TO).Text, False))) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "F_DOC_DATE", DateDMY2YMD(mskDate(CONST_C_DOC_DATE_FROM).Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "T_DOC_DATE", DateDMY2YMD(mskDate(CONST_C_DOC_DATE_TO).Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "F_REC_DATE", DateDMY2YMD(mskDate(CONST_C_REC_DATE_FROM).Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "T_REC_DATE", DateDMY2YMD(mskDate(CONST_C_REC_DATE_TO).Text)) Then
      GoTo BEFORE_EXIT
   End If
   

   'Call Service
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Get(gSASc, lngSout, lngRetCode, strRetMsg, True) Then
      GoTo BEFORE_EXIT
   End If

   lngRowCount = CLng(SASDGetValue(gSASc, lngSout, "ROW_COUNT"))
   lngColCount = CLng(SASDGetValue(gSASc, lngSout, "COL_COUNT"))
   
   Set cls = New clsPipeData
   ReDim pData(CONST_COL_COUNT) As String
   
   With cls
      If Not .init(gSASc, ColumnPipe, lngRowCount, CONST_COL_COUNT, lngSout) Then
         GoTo BEFORE_EXIT
      End If
      
      Call .SetValue(CONST_TRANS_ID, "TRANS_ID")
      Call .SetValue(CONST_FROM_ORG_ID, "FROM_ORG_ID")
      Call .SetValue(CONST_FROM_ORG_CODE, "FROM_ORG_CODE")
      Call .SetValue(CONST_FROM_ORG_SUBCODE, "FROM_ORG_SUBCODE")
      Call .SetValue(CONST_FROM_ORG_NAME, "FROM_ORG_NAME")
      Call .SetValue(CONST_DOH_ID, "DOH_ID")
      Call .SetValue(CONST_DOH_NO, "DOH_NO")
      Call .SetValue(CONST_F126_NO, "F126_NO")
      Call .SetValue(CONST_DOC_DATE, "DOC_DATE")
      Call .SetValue(CONST_REC_DATE, "REC_DATE")
      
      For i = 1 To lngRowCount
         pData(CONST_TRANS_ID) = .GetValue(CONST_TRANS_ID)
         pData(CONST_FROM_ORG_FULLNAME) = .GetValue(CONST_FROM_ORG_CODE) & "-" & .GetValue(CONST_FROM_ORG_SUBCODE) & " " & .GetValue(CONST_FROM_ORG_NAME)
         pData(CONST_DOH_ID) = .GetValue(CONST_DOH_ID)
         pData(CONST_DOH_NO) = Format_Machine(.GetValue(CONST_DOH_NO))
         pData(CONST_F126_NO) = .GetValue(CONST_F126_NO)
         pData(CONST_DOC_DATE) = ThaiDate(.GetValue(CONST_DOC_DATE))
         pData(CONST_REC_DATE) = ThaiDate(.GetValue(CONST_REC_DATE))
         
         mCArray.Add (pData)
      Next i
      
   End With
   
   mLock.UnlockUI
   mCGridEx.Rebind
   
   mTmpTransID = ""
   
   ListCompForRepair = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ListCompForRepair")
   err.Raise gErrhandler.LastErrNo, "ListCompForRepair", gErrhandler.LastErrMsg
End Function

Private Function GetCompForRepair() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim i As Integer
   Dim lngRowCount As Long
   Dim lngColCount As Long
   Dim pData() As String
   Dim cls As clsPipeData

   GetCompForRepair = False
   
   strServiceName = "E4_GetCompForRepair"
   
   If mTransID = mTmpTransID Then
      GoTo BEFORE_EXIT
   End If
   
   mCArrayDetail.Clear
   mCGridExDetail.Rebind

   lngSin = gSASc.SASDAlloc

   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   'Add Var
   If Not SASDAddVar(gSASc, lngSin, "TRANS_ID", mTransID) Then
      GoTo BEFORE_EXIT
   End If

   'Call Service
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Get(gSASc, lngSout, lngRetCode, strRetMsg, True) Then
      GoTo BEFORE_EXIT
   End If

   lngRowCount = CLng(SASDGetValue(gSASc, lngSout, "ROW_COUNT"))
   lngColCount = CLng(SASDGetValue(gSASc, lngSout, "COL_COUNT"))
   
   Set cls = New clsPipeData
   ReDim pData(CONST_D_COL_COUNT) As String
   
   With cls
      If Not .init(gSASc, ColumnPipe, lngRowCount, CONST_D_COL_COUNT, lngSout) Then
         GoTo BEFORE_EXIT
      End If
      
      Call .SetValue(CONST_D_TRANS_ID, "TRANS_ID")
      Call .SetValue(CONST_D_TRANS_ORDER_N, "TRANS_ORDER_N")
      Call .SetValue(CONST_D_PART_ID, "PART_ID")
      Call .SetValue(CONST_D_PART_CODE, "PART_CODE")
      Call .SetValue(CONST_D_PART_NAME, "PART_NAME")
      Call .SetValue(CONST_D_MAKE_ID, "MAKE_ID")
      Call .SetValue(CONST_D_MAKE_CODE, "MAKE_CODE")
      Call .SetValue(CONST_D_MAKE_NAME, "MAKE_NAME")
      Call .SetValue(CONST_D_UNIT_ID, "UNIT_ID")
      Call .SetValue(CONST_D_UNIT_CODE, "UNIT_CODE")
      Call .SetValue(CONST_D_UNIT_SHORT_NAME, "UNIT_SHORT_NAME")
      Call .SetValue(CONST_D_QUANTITY, "QUANTITY")
      Call .SetValue(CONST_D_REPAIR_QUANTITY, "REPAIR_QUANTITY")
   
      For i = 1 To lngRowCount
         pData(CONST_D_TRANS_ID) = .GetValue(CONST_D_TRANS_ID)
         pData(CONST_D_TRANS_ORDER_N) = .GetValue(CONST_D_TRANS_ORDER_N)
         pData(CONST_D_PART_ID) = .GetValue(CONST_D_PART_ID)
         pData(CONST_D_PART_CODE) = .GetValue(CONST_D_PART_CODE)
         pData(CONST_D_PART_NAME) = .GetValue(CONST_D_PART_NAME)
         pData(CONST_D_MAKE_ID) = .GetValue(CONST_D_MAKE_ID)
         pData(CONST_D_MAKE_CODE) = .GetValue(CONST_D_MAKE_CODE)
         pData(CONST_D_MAKE_NAME) = .GetValue(CONST_D_MAKE_NAME)
         pData(CONST_D_UNIT_ID) = .GetValue(CONST_D_UNIT_ID)
         pData(CONST_D_UNIT_CODE) = .GetValue(CONST_D_UNIT_CODE)
         pData(CONST_D_UNIT_SHORT_NAME) = .GetValue(CONST_D_UNIT_SHORT_NAME)
         pData(CONST_D_QUANTITY) = Format_Number(.GetValue(CONST_D_QUANTITY), 0)
         pData(CONST_D_REPAIR_QUANTITY) = Format_Number(.GetValue(CONST_D_REPAIR_QUANTITY), 0)
         
         mCArrayDetail.Add (pData)
      Next i

   End With
   
   mCGridExDetail.Rebind
   
   mTmpTransID = mTransID
   
   GetCompForRepair = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetCompForRepair")
   err.Raise gErrhandler.LastErrNo, "GetCompForRepair", gErrhandler.LastErrMsg
End Function

Private Function ValidateData()
On Error GoTo ErrHandle
   
   ValidateData = False
   
   If Len(Trim$(txtDocNo.Text)) = 0 _
   And mskOrgCode(CONST_C_ORG_CODE_FROM).Text = gConstOrgFormat _
   And mskOrgCode(CONST_C_ORG_CODE_TO).Text = gConstOrgFormat _
   And mskDate(CONST_C_DOC_DATE_FROM).Text = gConstMskDate _
   And mskDate(CONST_C_DOC_DATE_TO).Text = gConstMskDate _
   And mskDate(CONST_C_REC_DATE_FROM).Text = gConstMskDate _
   And mskDate(CONST_C_REC_DATE_TO).Text = gConstMskDate Then
      MsgBox GetMsg(Require_Condition), vbExclamation, MSG_TITLE_EXCLAMATION
      GoTo BEFORE_EXIT
   End If
   
'   If Not Validate_Org(mskOrgCode(CONST_C_ORG_CODE_FROM), False, "ศูนย์เครื่องจักรกล (จาก)") Then
'      Me.enabled = True
'      If mskOrgCode(CONST_C_ORG_CODE_FROM).enabled Then
'         mskOrgCode(CONST_C_ORG_CODE_FROM).SetFocus
'      End If
'      GoTo BEFORE_EXIT
'   End If
'
'   If Not Validate_Org(mskOrgCode(CONST_C_ORG_CODE_TO), False, "ศูนย์เครื่องจักรกล (ถึง)") Then
'      Me.enabled = True
'      If mskOrgCode(CONST_C_ORG_CODE_TO).enabled Then
'         mskOrgCode(CONST_C_ORG_CODE_TO).SetFocus
'      End If
'      GoTo BEFORE_EXIT
'   End If
'
'   If Not CheckFromTo(mskOrgCode(CONST_C_ORG_CODE_FROM).Text, mskOrgCode(CONST_C_ORG_CODE_TO).Text, "ศูนย์เครื่องจักรกล (จาก)", "ศูนย์เครื่องจักรกล (ถึง)") Then
'      Me.enabled = True
'      If mskOrgCode(CONST_C_ORG_CODE_FROM).enabled Then
'         mskOrgCode(CONST_C_ORG_CODE_FROM).SetFocus
'      End If
'      GoTo BEFORE_EXIT
'   End If
   
   If Not Global_Validate_OrgCode_FromTo(mskOrgCode(CONST_C_ORG_CODE_FROM), mskOrgCode(CONST_C_ORG_CODE_TO), txtOrgName(CONST_C_ORG_CODE_FROM), txtOrgName(CONST_C_ORG_CODE_TO), False) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(CONST_C_DOC_DATE_FROM).Text, False, , "วันที่จัดทำ (จาก) ") Then
      Me.Enabled = True
      If mskDate(CONST_C_DOC_DATE_FROM).Enabled Then
         mskDate(CONST_C_DOC_DATE_FROM).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(CONST_C_DOC_DATE_TO).Text, False, , "วันที่จัดทำ (ถึง) ") Then
      Me.Enabled = True
      If mskDate(CONST_C_DOC_DATE_TO).Enabled Then
         mskDate(CONST_C_DOC_DATE_TO).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not CheckDateFromTo(mskDate(CONST_C_DOC_DATE_FROM).Text, mskDate(CONST_C_DOC_DATE_TO).Text, "วันที่จัดทำ (จาก) ", "วันที่จัดทำ (ถึง) ") Then
      Me.Enabled = True
      If mskDate(CONST_C_DOC_DATE_FROM).Enabled Then
         mskDate(CONST_C_DOC_DATE_FROM).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(CONST_C_REC_DATE_FROM).Text, False, , "วันที่รับ (จาก) ") Then
      Me.Enabled = True
      If mskDate(CONST_C_REC_DATE_FROM).Enabled Then
         mskDate(CONST_C_REC_DATE_FROM).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(CONST_C_REC_DATE_TO).Text, False, , "วันที่รับ (ถึง) ") Then
      Me.Enabled = True
      If mskDate(CONST_C_REC_DATE_TO).Enabled Then
         mskDate(CONST_C_REC_DATE_TO).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not CheckDateFromTo(mskDate(CONST_C_REC_DATE_FROM).Text, mskDate(CONST_C_REC_DATE_TO).Text, "วันที่รับ (จาก) ", "วันที่รับ (ถึง) ") Then
      Me.Enabled = True
      If mskDate(CONST_C_REC_DATE_FROM).Enabled Then
         mskDate(CONST_C_REC_DATE_FROM).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValiDateData")
   err.Raise gErrhandler.LastErrNo, "ValiDateData", gErrhandler.LastErrMsg
End Function
