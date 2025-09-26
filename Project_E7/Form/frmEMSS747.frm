VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS747 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาการรับ Component เพื่อซ่อม"
   ClientHeight    =   5925
   ClientLeft      =   2985
   ClientTop       =   2220
   ClientWidth     =   8985
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5925
   ScaleWidth      =   8985
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame fraHeader 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   2295
      Left            =   90
      TabIndex        =   5
      Top             =   60
      Width           =   8820
      Begin VB.ComboBox cboStatus 
         Height          =   315
         Left            =   1800
         Style           =   2  'Dropdown List
         TabIndex        =   28
         Top             =   1860
         Width           =   1995
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   2
         Left            =   2925
         Style           =   1  'Graphical
         TabIndex        =   22
         TabStop         =   0   'False
         Top             =   1500
         Width           =   315
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   3
         Left            =   5145
         Style           =   1  'Graphical
         TabIndex        =   21
         Top             =   1500
         Width           =   315
      End
      Begin VB.CommandButton cmdOrg 
         Caption         =   "..."
         Height          =   300
         Left            =   2550
         Style           =   1  'Graphical
         TabIndex        =   17
         TabStop         =   0   'False
         Top             =   360
         Width           =   315
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   1
         Left            =   5145
         Style           =   1  'Graphical
         TabIndex        =   14
         Top             =   1140
         Width           =   315
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   0
         Left            =   2925
         Style           =   1  'Graphical
         TabIndex        =   13
         TabStop         =   0   'False
         Top             =   1140
         Width           =   315
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   7350
         TabIndex        =   1
         Top             =   720
         Width           =   1335
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   7350
         TabIndex        =   0
         Top             =   360
         Width           =   1335
      End
      Begin EMS.SmartTextBox txtRepairReqDocNo 
         Height          =   315
         Left            =   1800
         TabIndex        =   9
         Top             =   750
         Width           =   1695
         _ExtentX        =   2990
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
         Left            =   1800
         TabIndex        =   11
         Top             =   1140
         Width           =   1125
         _ExtentX        =   1984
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
         Left            =   4020
         TabIndex        =   12
         Top             =   1140
         Width           =   1125
         _ExtentX        =   1984
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtDocNo 
         Height          =   315
         Left            =   4770
         TabIndex        =   15
         Top             =   750
         Width           =   2055
         _ExtentX        =   3625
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
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Left            =   2895
         TabIndex        =   18
         Top             =   360
         Width           =   3960
         _ExtentX        =   6985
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
         Height          =   285
         Left            =   1800
         TabIndex        =   19
         Top             =   375
         Width           =   750
         _ExtentX        =   1323
         _ExtentY        =   503
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   2
         Left            =   1800
         TabIndex        =   23
         Top             =   1500
         Width           =   1125
         _ExtentX        =   1984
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
         Left            =   4020
         TabIndex        =   24
         Top             =   1500
         Width           =   1125
         _ExtentX        =   1984
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "สถานะการโอน"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   660
         TabIndex        =   27
         Top             =   1890
         Width           =   1020
      End
      Begin VB.Label lblRecDateTo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3780
         TabIndex        =   26
         Top             =   1500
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
         Left            =   1185
         TabIndex        =   25
         Top             =   1500
         Width           =   510
      End
      Begin VB.Label lblFromOrg 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ศูนย์เครื่องจักรกลที่ส่ง"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   0
         TabIndex        =   20
         Top             =   390
         Width           =   1695
      End
      Begin VB.Label lblDocNo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "ใบโอนย้ายเลขที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3585
         TabIndex        =   16
         Top             =   750
         Width           =   1125
      End
      Begin VB.Label lblRepairReq 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "พ.6-01 เลขที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   825
         TabIndex        =   10
         Top             =   750
         Width           =   870
      End
      Begin VB.Label lblDocDateFrom 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่เอกสาร"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   855
         TabIndex        =   8
         Top             =   1140
         Width           =   840
      End
      Begin VB.Label lblDocDateTo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3780
         TabIndex        =   7
         Top             =   1140
         Width           =   180
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "ขนาด/ลักษณะ"
         ForeColor       =   &H000000FF&
         Height          =   195
         Index           =   4
         Left            =   960
         TabIndex        =   6
         Top             =   2325
         Width           =   990
      End
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   60
      TabIndex        =   3
      Top             =   5445
      Width           =   1230
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   7680
      TabIndex        =   4
      Top             =   5445
      Width           =   1230
   End
   Begin GridEX20.GridEX grdData 
      Height          =   2910
      Left            =   60
      TabIndex        =   2
      Top             =   2445
      Width           =   8835
      _ExtentX        =   15584
      _ExtentY        =   5133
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
      FormatStyle(1)  =   "frmEMSS747.frx":0000
      FormatStyle(2)  =   "frmEMSS747.frx":015C
      FormatStyle(3)  =   "frmEMSS747.frx":020C
      FormatStyle(4)  =   "frmEMSS747.frx":02C0
      FormatStyle(5)  =   "frmEMSS747.frx":0398
      FormatStyle(6)  =   "frmEMSS747.frx":0450
      FormatStyle(7)  =   "frmEMSS747.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmEMSS747.frx":0550
   End
End
Attribute VB_Name = "frmEMSS747"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS747"
Private Const FORM_TITLE = "ค้นหาการรับ Component เพื่อซ่อม"
Private Const SCREEN_ID = "EMSS747"

Private Const CONST_COL_COUNT = 9

Private Const CONST_FROM_ORG_NAME = 0
Private Const CONST_F601_NO = 1
Private Const CONST_F126_NO = 2
Private Const CONST_DOC_DATE = 3
Private Const CONST_REC_DATE = 4
Private Const CONST_FLAG_REC = 5
Private Const CONST_FROM_ORG_ID = 6
Private Const CONST_FROM_ORG_CODE = 7
Private Const CONST_FROM_ORG_SUBCODE = 8

Private Const CONST_D_DOC_DATE_FROM = 0
Private Const CONST_D_DOC_DATE_TO = 1
Private Const CONST_D_REC_DATE_FROM = 2
Private Const CONST_D_REC_DATE_TO = 3

Private Const CONST_TRANS_DOC_STATUS_OPEN = "O"
Private Const CONST_TRANS_DOC_STATUS_YES = "Y"
Private Const CONST_TRANS_DOC_STATUS_NO = "N"
Private Const CONST_TRANS_DOC_STATUS_DESC_OPEN = "จัดทำเอกสาร"
Private Const CONST_TRANS_DOC_STATUS_DESC_YES = "รับโอนแล้ว"
Private Const CONST_TRANS_DOC_STATUS_DESC_NO = "ยังไม่รับโอน"

Private mCArray As CgrdArray
Private mCGridEx As CGridEX

Private mSelected As Boolean
Private mDocNo As String
Private mOrgID As String

'###############################################
'##                                              Property                                                    ##
'###############################################

Public Property Get Selected() As Boolean
   Selected = mSelected
End Property

Public Property Get DocNo() As String
   DocNo = mDocNo
End Property

'###############################################
'##                                          Form Event                                                  ##
'###############################################

Private Sub Form_Load()
On Error GoTo ErrHandle

   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   
   Call InitForm_Style(Me, True, True)
   Call InitData
   Call InitGrid
   Call SetTabIndex
   Call SetInitControlProperty
   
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
   Set frmEMSS747 = Nothing
   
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

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   
   Call ClickCalendar(mskDate(Index))
   
   Me.enabled = True
   If mskDate(Index).enabled Then
      mskDate(Index).SetFocus
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrg_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim frm As frmEMSS815
   
   Set frm = New frmEMSS815
   
   frm.show vbModal
   
   If frm.SelectCancel Then
      GoTo BEFORE_EXIT
   End If
   
   mOrgID = frm.gORG_ID
   mskOrgCode.Text = Format_Org(frm.gORG_CODE & frm.gORG_SUBCODE)
   txtOrgName.Text = frm.gOrg_Name
   
BEFORE_EXIT:
   Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrg_Click")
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
   
   If Not ValidateData Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SearchTransComp Then
      GoTo BEFORE_EXIT
   End If
   
   cmdChoose.enabled = True
   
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
   
   Call ClearData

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
   
   Call ChooseClick
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdChoose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClose_Click()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'###############################################
'##                                     Common Event                                               ##
'###############################################

Private Sub grdData_DblClick()
On Error GoTo ErrHandle
   
   Call ChooseClick
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_Change()
On Error GoTo ErrHandle
   
   mOrgID = ""
   txtOrgName.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim OrgCode As String
   Dim OrgSubCode As String
   Dim OrgName As String
   
   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Org(mskOrgCode, True, lblFromOrg.Caption) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not getOrg(OrgCode, OrgSubCode, mOrgID, OrgName, mskOrgCode.Text) Then
      GoTo BEFORE_EXIT
   End If
   
   txtOrgName.Text = OrgName
   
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
   
   Me.Caption = FORM_TITLE & " [" & SCREEN_ID & "]"
   
   Screen.MousePointer = vbDefault
   cmdChoose.enabled = False
   
    For i = 0 To cmdDate.count - 1
        cmdDate(i).Picture = LoadResPicture("CALENDAR", 0)
    Next i
    
    cboStatus.Clear
    cboStatus.AddItem "ทั้งหมด"
    cboStatus.AddItem CONST_TRANS_DOC_STATUS_DESC_OPEN
    cboStatus.AddItem CONST_TRANS_DOC_STATUS_DESC_YES
    cboStatus.listindex = 0
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitData")
   Err.Raise gErrhandler.LastErrNo, "InitData", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle
   
   Dim Index As Integer
   
   Index = 0
   mskOrgCode.TabIndex = Index
   Index = Index + 1
   cmdOrg.TabIndex = Index
   Index = Index + 1
   txtRepairReqDocNo.TabIndex = Index
   Index = Index + 1
   txtDocNo.TabIndex = Index
   Index = Index + 1
   mskDate(CONST_D_DOC_DATE_FROM).TabIndex = Index
   Index = Index + 1
   cmdDate(CONST_D_DOC_DATE_FROM).TabIndex = Index
   Index = Index + 1
   mskDate(CONST_D_DOC_DATE_TO).TabIndex = Index
   Index = Index + 1
   cmdDate(CONST_D_DOC_DATE_TO).TabIndex = Index
   Index = Index + 1
   mskDate(CONST_D_REC_DATE_FROM).TabIndex = Index
   Index = Index + 1
   cmdDate(CONST_D_REC_DATE_FROM).TabIndex = Index
   Index = Index + 1
   mskDate(CONST_D_REC_DATE_TO).TabIndex = Index
   Index = Index + 1
   cmdDate(CONST_D_REC_DATE_TO).TabIndex = Index
   Index = Index + 1
   cboStatus.TabIndex = Index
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
   Err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub SetInitControlProperty()
On Error GoTo ErrHandle
   
   Dim obj As control
   
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Alignment = vbLeftJustify
         obj.InputStyle = eNormal
         obj.MaxLength = 0
         obj.MaxValue = 0
         obj.TabStop = True
      ElseIf TypeOf obj Is MaskEdBox Then
         obj.TabStop = True
      ElseIf TypeOf obj Is CommandButton Then
         obj.TabStop = True
      ElseIf TypeOf obj Is ComboBox Then
         obj.TabStop = True
      End If
   Next
   
   txtOrgName.MaxLength = 100
   txtRepairReqDocNo.MaxLength = 20
   txtDocNo.MaxLength = 20
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetInitControlProperty")
   Err.Raise gErrhandler.LastErrNo, "SetInitControlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrid()
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   
   Call Grid_Init_Default(grdData, True, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เครื่องจักรกลที่ส่ง", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ พ.6-01", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบโอนย้าย", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่เอกสาร", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่รับ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะการโอน", 4, jgexAlignCenter)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "FROM_ORG_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "FROM_ORG_CODE", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "FROM_ORG_SUBCODE", 0, jgexAlignCenter, , , False)

   m_TotalWidth = 20

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)

   Call mCArray.Init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   Call mCGridEx.Rebind
     
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True

BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
    Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub ClearData()
On Error GoTo ErrHandle

   Dim obj As control
   
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      ElseIf TypeOf obj Is MaskEdBox Then
         If obj.name = "mskOrgCode" Then
            obj.Text = gConstOrgFormat
         Else
            obj.Text = gConstMskDate
         End If
      End If
   Next
   
   mCArray.Clear
   mCGridEx.Rebind
   
   cmdChoose.enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearData")
   Err.Raise gErrhandler.LastErrNo, "ClearData", gErrhandler.LastErrMsg
End Sub

Private Sub ChooseClick()
On Error GoTo ErrHandle
   
   If mCArray.ItemCount = 0 Then
      GoTo BEFORE_EXIT
   End If
   
   mSelected = True
   mDocNo = mCArray(grdData.row, CONST_F126_NO)
   
   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChooseClick")
   Err.Raise gErrhandler.LastErrNo, "ChooseClick", gErrhandler.LastErrMsg
End Sub

Private Function SearchTransComp() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim i As Integer
   Dim lngRowCount As Long
   Dim lngColCount As Long
   Dim cls As clsPipeData

   SearchTransComp = False
   
   strServiceName = "E7_SrhTransComp"
   
   mCArray.Clear
   mCGridEx.Rebind

   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   'Add Var
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.Org_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", gCurrBudgetType) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "FROM_ORG_ID", mOrgID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "F601_NO", Trim$(txtRepairReqDocNo.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "F126_NO", Trim$(txtDocNo.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "DOC_DATE_FROM", DateDMY2YMD(Trim$(mskDate(CONST_D_DOC_DATE_FROM).Text))) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "DOC_DATE_TO", DateDMY2YMD(Trim$(mskDate(CONST_D_DOC_DATE_TO).Text))) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "REC_DATE_FROM", DateDMY2YMD(Trim$(mskDate(CONST_D_REC_DATE_FROM).Text))) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "REC_DATE_TO", DateDMY2YMD(Trim$(mskDate(CONST_D_REC_DATE_TO).Text))) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "FLAG_REC", EncodeTransCompDocStatus(cboStatus.listindex)) Then
      GoTo BEFORE_EXIT
   End If
   
   'Call Service
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_List(gSASc, lngSout, lngRetCode, strRetMsg, True) Then
      GoTo BEFORE_EXIT
   End If

   lngRowCount = val(SASDGetValue(gSASc, lngSout, "ROW_COUNT"))
   lngColCount = val(SASDGetValue(gSASc, lngSout, "COL_COUNT"))
   ReDim pData(CONST_COL_COUNT - 1) As String
   Set cls = New clsPipeData
   
   With cls
      If Not .Init(gSASc, ColumnPipe, lngRowCount, lngColCount, lngSout) Then
         GoTo BEFORE_EXIT
      End If
      
      Call .SetValue(CONST_FROM_ORG_ID, "FROM_ORG_ID")
      Call .SetValue(CONST_FROM_ORG_CODE, "FROM_ORG_CODE")
      Call .SetValue(CONST_FROM_ORG_SUBCODE, "FROM_ORG_SUBCODE")
      Call .SetValue(CONST_FROM_ORG_NAME, "FROM_ORG_NAME")
      Call .SetValue(CONST_F601_NO, "F601_NO")
      Call .SetValue(CONST_F126_NO, "F126_NO")
      Call .SetValue(CONST_DOC_DATE, "DOC_DATE")
      Call .SetValue(CONST_REC_DATE, "REC_DATE")
      Call .SetValue(CONST_FLAG_REC, "FLAG_REC")
   
      mCArray.Clear
      For i = 0 To lngRowCount - 1
         pData(CONST_FROM_ORG_ID) = .GetValue(CONST_FROM_ORG_ID)
         pData(CONST_FROM_ORG_CODE) = .GetValue(CONST_FROM_ORG_CODE)
         pData(CONST_FROM_ORG_SUBCODE) = .GetValue(CONST_FROM_ORG_SUBCODE)
         pData(CONST_FROM_ORG_NAME) = .GetValue(CONST_FROM_ORG_NAME)
         pData(CONST_F601_NO) = .GetValue(CONST_F601_NO)
         pData(CONST_F126_NO) = .GetValue(CONST_F126_NO)
         pData(CONST_DOC_DATE) = ThaiDate(.GetValue(CONST_DOC_DATE))
         pData(CONST_REC_DATE) = ThaiDate(.GetValue(CONST_REC_DATE))
         pData(CONST_FLAG_REC) = DecodeTransCompDocStatus(.GetValue(CONST_FLAG_REC))
         
         If Not mCArray.Add(pData) Then
            GoTo BEFORE_EXIT
         End If
      Next i
   End With
   
   mCGridEx.Rebind
   
   SearchTransComp = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "SearchTransComp")
   Err.Raise gErrhandler.LastErrNo, "SearchTransComp", gErrhandler.LastErrMsg
End Function

Private Function DecodeTransCompDocStatus(STATUS As String) As String
On Error GoTo ErrHandle
   
   Select Case STATUS
      Case CONST_TRANS_DOC_STATUS_OPEN
         DecodeTransCompDocStatus = CONST_TRANS_DOC_STATUS_DESC_OPEN
      Case CONST_TRANS_DOC_STATUS_YES
         DecodeTransCompDocStatus = CONST_TRANS_DOC_STATUS_DESC_YES
      Case CONST_TRANS_DOC_STATUS_DESC_NO
         DecodeTransCompDocStatus = CONST_TRANS_DOC_STATUS_DESC_NO
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EncodeTransCompDocStatus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Function EncodeTransCompDocStatus(Index As Integer) As String
On Error GoTo ErrHandle

   Select Case Index
      Case 1
         EncodeTransCompDocStatus = CONST_TRANS_DOC_STATUS_OPEN
      Case 2
         EncodeTransCompDocStatus = CONST_TRANS_DOC_STATUS_YES
      Case Else
         EncodeTransCompDocStatus = ""
   End Select

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EncodeTransCompDocStatus")
   Err.Raise gErrhandler.LastErrNo, "EncodeTransCompDocStatus", gErrhandler.LastErrMsg
End Function

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False
   
   If mskOrgCode.Text = gConstOrgFormat _
   And GetLenght(txtRepairReqDocNo.Text) = 0 _
   And GetLenght(txtDocNo.Text) = 0 _
   And mskDate(CONST_D_DOC_DATE_FROM).Text = gConstMskDate _
   And mskDate(CONST_D_DOC_DATE_TO).Text = gConstMskDate _
   And mskDate(CONST_D_REC_DATE_FROM).Text = gConstMskDate _
   And mskDate(CONST_D_REC_DATE_TO).Text = gConstMskDate Then
      MsgBox GetMsg(Require_Condition), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.enabled = True
      If mskOrgCode.enabled Then
         mskOrgCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Org(mskOrgCode, False, lblFromOrg.Caption) Then
      Me.enabled = True
      If mskOrgCode.enabled Then
         mskOrgCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(CONST_D_DOC_DATE_FROM).Text, False, , "วันที่เอกสาร (จาก)") Then
      Me.enabled = True
      If mskDate(CONST_D_DOC_DATE_FROM).enabled Then
         mskDate(CONST_D_DOC_DATE_FROM).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(CONST_D_DOC_DATE_TO).Text, False, , "วันที่เอกสาร (ถึง)") Then
      Me.enabled = True
      If mskDate(CONST_D_DOC_DATE_TO).enabled Then
         mskDate(CONST_D_DOC_DATE_TO).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not CheckDateFromTo(mskDate(CONST_D_DOC_DATE_FROM).Text, mskDate(CONST_D_DOC_DATE_TO).Text, "วันที่เอกสาร(จาก)", "วันที่เอกสาร(ถึง)") Then
      Me.enabled = True
      If mskDate(CONST_D_DOC_DATE_FROM).enabled Then
         mskDate(CONST_D_DOC_DATE_FROM).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(CONST_D_REC_DATE_FROM).Text, False, , "วันที่รับ (จาก)", , False) Then
      Me.enabled = True
      If mskDate(CONST_D_REC_DATE_FROM).enabled Then
         mskDate(CONST_D_REC_DATE_FROM).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(CONST_D_REC_DATE_TO).Text, False, , "วันที่รับ (ถึง)", , False) Then
      Me.enabled = True
      If mskDate(CONST_D_REC_DATE_TO).enabled Then
         mskDate(CONST_D_REC_DATE_TO).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not CheckDateFromTo(mskDate(CONST_D_REC_DATE_FROM).Text, mskDate(CONST_D_REC_DATE_TO).Text, "วันที่รับ(จาก)", "วันที่รับ(ถึง)") Then
      Me.enabled = True
      If mskDate(CONST_D_REC_DATE_FROM).enabled Then
         mskDate(CONST_D_REC_DATE_FROM).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function
