VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS719 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาเอกสารการปรับยอดคงเหลือ"
   ClientHeight    =   5805
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7785
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5805
   ScaleWidth      =   7785
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame fraHeader 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      ForeColor       =   &H00000000&
      Height          =   1875
      Left            =   60
      TabIndex        =   7
      Top             =   60
      Width           =   7635
      Begin VB.CommandButton cmdPart 
         Caption         =   "..."
         Height          =   300
         Left            =   3120
         Style           =   1  'Graphical
         TabIndex        =   22
         TabStop         =   0   'False
         Top             =   660
         Width           =   315
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   3
         Left            =   4335
         Style           =   1  'Graphical
         TabIndex        =   15
         TabStop         =   0   'False
         Top             =   1380
         Width           =   315
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   2
         Left            =   2310
         Style           =   1  'Graphical
         TabIndex        =   14
         TabStop         =   0   'False
         Top             =   1380
         Width           =   315
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   6060
         TabIndex        =   4
         Top             =   600
         Width           =   1335
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   6060
         TabIndex        =   3
         Top             =   240
         Width           =   1335
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   0
         Left            =   2310
         Style           =   1  'Graphical
         TabIndex        =   9
         TabStop         =   0   'False
         Top             =   1035
         Width           =   315
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   1
         Left            =   4335
         Style           =   1  'Graphical
         TabIndex        =   8
         TabStop         =   0   'False
         Top             =   1035
         Width           =   315
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   0
         Left            =   1260
         TabIndex        =   1
         Top             =   1035
         Width           =   1035
         _ExtentX        =   1826
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtDocNo 
         Height          =   315
         Left            =   1260
         TabIndex        =   0
         Top             =   270
         Width           =   1845
         _ExtentX        =   3254
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
         MaxValue        =   0
         MaxLength       =   20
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
         Index           =   1
         Left            =   3285
         TabIndex        =   2
         Top             =   1035
         Width           =   1035
         _ExtentX        =   1826
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   2
         Left            =   1260
         TabIndex        =   16
         Top             =   1380
         Width           =   1035
         _ExtentX        =   1826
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
         Left            =   3285
         TabIndex        =   17
         Top             =   1380
         Width           =   1035
         _ExtentX        =   1826
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtPartCode 
         Height          =   315
         Left            =   1245
         TabIndex        =   20
         Top             =   660
         Width           =   1850
         _ExtentX        =   3254
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
         MaxValue        =   0
         MaxLength       =   20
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
      Begin VB.Label lblPart 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเลขพัสดุ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   255
         TabIndex        =   21
         Top             =   660
         Width           =   960
      End
      Begin VB.Label lblAdjustDateTo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3030
         TabIndex        =   19
         Top             =   1425
         Width           =   180
      End
      Begin VB.Label lblAdjustDateFrom 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ปรับยอด"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   255
         TabIndex        =   18
         Top             =   1395
         Width           =   915
      End
      Begin VB.Label lblDocNo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "เอกสารเลขที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   285
         TabIndex        =   12
         Top             =   270
         Width           =   885
      End
      Begin VB.Label lblDocDateFrom 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่เอกสาร"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   330
         TabIndex        =   11
         Top             =   1050
         Width           =   840
      End
      Begin VB.Label lblDocDateTo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3030
         TabIndex        =   10
         Top             =   1080
         Width           =   180
      End
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   60
      TabIndex        =   5
      Top             =   5340
      Width           =   1230
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   6435
      TabIndex        =   6
      Top             =   5340
      Width           =   1230
   End
   Begin GridEX20.GridEX grdData 
      Height          =   3270
      Left            =   60
      TabIndex        =   13
      Top             =   1980
      Width           =   7650
      _ExtentX        =   13494
      _ExtentY        =   5768
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      HideSelection   =   2
      HeaderStyle     =   3
      MethodHoldFields=   -1  'True
      AllowEdit       =   0   'False
      BorderStyle     =   2
      GroupByBoxVisible=   0   'False
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   1
      Column(1)       =   "frmEMSS719.frx":0000
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmEMSS719.frx":0064
      FormatStyle(2)  =   "frmEMSS719.frx":01C0
      FormatStyle(3)  =   "frmEMSS719.frx":0270
      FormatStyle(4)  =   "frmEMSS719.frx":0324
      FormatStyle(5)  =   "frmEMSS719.frx":03FC
      FormatStyle(6)  =   "frmEMSS719.frx":04B4
      FormatStyle(7)  =   "frmEMSS719.frx":0594
      ImageCount      =   0
      PrinterProperties=   "frmEMSS719.frx":05B4
   End
End
Attribute VB_Name = "frmEMSS719"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS719"
Private Const FORM_TITLE = "ค้นหาเอกสารการปรับยอดคงเหลือ"
Private Const SCREEN_ID = "EMSS719"

Private mCArray As CgrdArray
Private mCGridEx As CGridEX

Private Const CONST_COL_COUNT = 8
Private Const CONST_BUDGET_YEAR = 0
Private Const CONST_DOC_NO = 1
Private Const CONST_DOC_DATE = 2
Private Const CONST_ADJUST_DATE = 3
Private Const CONST_PART_ADJUST_ID = 4
Private Const CONST_ORG_ID = 5
Private Const CONST_BUDGET_TYPE = 6
Private Const CONST_STATUS = 7

Private Const CONST_DOC_DATE_FROM = 0
Private Const CONST_DOC_DATE_TO = 1
Private Const CONST_ADJUST_DATE_FROM = 2
Private Const CONST_ADJUST_DATE_TO = 3

Private mDocNo As String
Private mSelected As Boolean
Private mPartID As String

'###############################################
'##                                              Property                                                    ##
'###############################################

Public Property Get DocNo() As String
   DocNo = mDocNo
End Property

Public Property Get Selected() As Boolean
   Selected = mSelected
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
   Set frmEMSS719 = Nothing
   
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

Private Sub cmdDate_Click(index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDate(index))
   
   Me.enabled = True
   If mskDate(index).enabled Then
      mskDate(index).SetFocus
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

Private Sub cmdPart_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim Frm As frmEMSS721
   
   Set Frm = New frmEMSS721
   Frm.show vbModal
   
   If Not Frm.Choose Then
      GoTo BEFORE_EXIT
   End If
   
   mPartID = Frm.gPART_ID
   txtPartCode.Text = Frm.gPART_CODE
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPart_Click")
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
   
   If Not ListAdjust Then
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

   Dim obj As control
   
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      ElseIf TypeOf obj Is MaskEdBox Then
         obj.Text = gConstMskDate
      End If
   Next
   
   mPartID = ""
   
   mCArray.Clear
   mCGridEx.Rebind
   
   cmdChoose.enabled = False
   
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
   
   mSelected = False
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

'###############################################
'##                                         Sub & Function                                            ##
'###############################################

Private Sub InitData()
On Error GoTo ErrHandle

   Dim i As Integer
   
   For i = 0 To cmdDate.count - 1
      cmdDate(i).Picture = LoadResPicture("CALENDAR", 0)
   Next i
   
   Me.Caption = FORM_TITLE & " [" & SCREEN_ID & "]"
   
   Screen.MousePointer = vbDefault
   cmdChoose.enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitData")
   Err.Raise gErrhandler.LastErrNo, "InitData", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle

   Dim index As Integer
   
   index = 0
   txtDocNo.TabIndex = index
   index = index + 1
   txtPartCode.TabIndex = index
   index = index + 1
   cmdPart.TabIndex = index
   index = index + 1
   mskDate(CONST_DOC_DATE_FROM).TabIndex = index
   index = index + 1
   cmdDate(CONST_DOC_DATE_FROM).TabIndex = index
   index = index + 1
   mskDate(CONST_DOC_DATE_TO).TabIndex = index
   index = index + 1
   cmdDate(CONST_DOC_DATE_TO).TabIndex = index
   index = index + 1
   mskDate(CONST_ADJUST_DATE_FROM).TabIndex = index
   index = index + 1
   cmdDate(CONST_ADJUST_DATE_TO).TabIndex = index
   index = index + 1
   cmdSearch.TabIndex = index
   index = index + 1
   cmdClear.TabIndex = index
   index = index + 1
   grdData.TabIndex = index
   index = index + 1
   cmdChoose.TabIndex = index
   index = index + 1
   cmdClose.TabIndex = index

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
      ElseIf TypeOf obj Is MaskEdBox Then
         obj.Mask = "##/##/####"
         obj.MaxLength = 10
      End If
   Next
   
   txtDocNo.MaxLength = 20
   txtPartCode.MaxLength = 20

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetInitControlProperty")
   Err.Raise gErrhandler.LastErrNo, "SetInitControlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub ChooseClick()
On Error GoTo ErrHandle
   
   If mCArray.ItemCount = 0 Then
      GoTo BEFORE_EXIT
   End If
   
   mDocNo = mCArray(grdData.row, CONST_DOC_NO)
   mSelected = True
   
   Unload Me
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChooseClick")
   Err.Raise gErrhandler.LastErrNo, "ChooseClick", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrid()
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบประมาณ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เอกสาร", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่เอกสาร", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ปรับยอด", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PART_ADJUST_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ORG_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "BUDGET_TYPE", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "STATUS", 0, jgexAlignCenter, , , False)

   m_TotalWidth = 14

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 480)

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.Init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   grdData.AllowEdit = False
   grdData.ColumnAutoResize = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitgrdData")
   Err.Raise gErrhandler.LastErrNo, "InitgrdData", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData()
On Error GoTo ErrHandle

   If GetLenght(txtDocNo.Text) = 0 _
   And GetLenght(txtPartCode.Text) = 0 _
   And mskDate(CONST_DOC_DATE_FROM) = gConstMskDate _
   And mskDate(CONST_DOC_DATE_TO) = gConstMskDate _
   And mskDate(CONST_ADJUST_DATE_FROM) = gConstMskDate _
   And mskDate(CONST_ADJUST_DATE_TO) = gConstMskDate Then
      MsgBox GetMsg(Require_Condition), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.enabled = True
      If txtDocNo.enabled Then
         txtDocNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(CONST_DOC_DATE_FROM), False, , "วันที่เอกสาร (จาก)", , False) Then
      Me.enabled = True
      If mskDate(CONST_DOC_DATE_FROM).enabled Then
         mskDate(CONST_DOC_DATE_FROM).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(CONST_DOC_DATE_TO), False, , "วันที่เอกสาร (ถึง)", , False) Then
      Me.enabled = True
      If mskDate(CONST_DOC_DATE_TO).enabled Then
         mskDate(CONST_DOC_DATE_TO).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not CheckDateFromTo(mskDate(CONST_DOC_DATE_FROM).Text, mskDate(CONST_DOC_DATE_TO).Text, "วันที่เอกสาร (จาก)", "วันที่เอกสาร (ถึง)") Then
      Me.enabled = True
      If mskDate(CONST_DOC_DATE_FROM).enabled Then
         mskDate(CONST_DOC_DATE_FROM).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(CONST_ADJUST_DATE_FROM), False, , "วันที่ปรับยอด (จาก)", , False) Then
      Me.enabled = True
      If mskDate(CONST_ADJUST_DATE_FROM).enabled Then
         mskDate(CONST_ADJUST_DATE_FROM).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(CONST_ADJUST_DATE_TO), False, , "วันที่ปรับยอด (ถึง)", , False) Then
      Me.enabled = True
      If mskDate(CONST_ADJUST_DATE_TO).enabled Then
         mskDate(CONST_ADJUST_DATE_TO).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not CheckDateFromTo(mskDate(CONST_ADJUST_DATE_FROM).Text, mskDate(CONST_ADJUST_DATE_TO).Text, "วันที่ปรับยอด (จาก)", "วันที่ปรับยอด (ถึง)") Then
      Me.enabled = True
      If mskDate(CONST_ADJUST_DATE_FROM).enabled Then
         mskDate(CONST_ADJUST_DATE_FROM).SetFocus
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

Private Function ListAdjust() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim i As Integer
   Dim j As Integer
   Dim lngRowCount As Long
   Dim lngColCount As Long
   Dim strTmp As String
   
   Dim pData() As String
   Dim cls As clsPipeData
   
   ListAdjust = False
   
   strServiceName = "E7_LstAdjust"
   
   lngSin = gSASc.SASDAlloc
   If Not SASDClear(gSASc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, lngSin, "DOC_NO", Trim$(txtDocNo.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "S_DOC_DATE", DateDMY2YMD(mskDate(CONST_DOC_DATE_FROM).Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "E_DOC_DATE", DateDMY2YMD(mskDate(CONST_DOC_DATE_TO).Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", gCurrBudgetType) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.Org_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "PART_CODE", txtPartCode.Text) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "S_ADJUST_DATE", DateDMY2YMD(mskDate(CONST_ADJUST_DATE_FROM).Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "E_ADJUST_DATE", DateDMY2YMD(mskDate(CONST_ADJUST_DATE_TO).Text)) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_List(gSASc, lngSout, lngRetCode, strRetMsg, True) Then
      GoTo BEFORE_EXIT
   End If
   
   If lngRetCode <> RET_OK Then
      GoTo BEFORE_EXIT
   End If
   
   lngRowCount = val(SASDGetValue(gSASc, lngSout, "ROW_COUNT"))
   lngColCount = val(SASDGetValue(gSASc, lngSout, "COL_COUNT"))
   ReDim pData(CONST_COL_COUNT) As String
   Set cls = New clsPipeData
   
   With cls
      If Not .Init(gSASc, ColumnPipe, lngRowCount, CONST_COL_COUNT, lngSout) Then
         GoTo BEFORE_EXIT
      End If
      
      Call .SetValue(CONST_BUDGET_YEAR, "BUDGET_YEAR")
      Call .SetValue(CONST_DOC_NO, "DOC_NO")
      Call .SetValue(CONST_DOC_DATE, "DOC_DATE")
      Call .SetValue(CONST_ADJUST_DATE, "ADJUST_DATE")
      Call .SetValue(CONST_PART_ADJUST_ID, "PART_ADJUST_ID")
      Call .SetValue(CONST_ORG_ID, "ORG_ID")
      Call .SetValue(CONST_BUDGET_TYPE, "BUDGET_TYPE")
      Call .SetValue(CONST_STATUS, "STATUS")
      
      mCArray.Clear
      For i = 0 To lngRowCount - 1
         pData(CONST_BUDGET_YEAR) = .GetValue(CONST_BUDGET_YEAR)
         pData(CONST_DOC_NO) = .GetValue(CONST_DOC_NO)
         pData(CONST_DOC_DATE) = ThaiDate(.GetValue(CONST_DOC_DATE))
         pData(CONST_ADJUST_DATE) = ThaiDate(.GetValue(CONST_ADJUST_DATE))
         pData(CONST_PART_ADJUST_ID) = .GetValue(CONST_PART_ADJUST_ID)
         pData(CONST_ORG_ID) = .GetValue(CONST_ORG_ID)
         pData(CONST_BUDGET_TYPE) = .GetValue(CONST_BUDGET_TYPE)
         pData(CONST_STATUS) = .GetValue(CONST_STATUS)
         
         mCArray.Add (pData)
      Next i
      
   End With
   
   mCGridEx.Rebind
   
   ListAdjust = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ListAdjust")
   Err.Raise gErrhandler.LastErrNo, "ListAdjust", gErrhandler.LastErrMsg
End Function
