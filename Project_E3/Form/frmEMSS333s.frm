VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS333s 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาใบเบิกจ่ายอะไหล่"
   ClientHeight    =   4935
   ClientLeft      =   3330
   ClientTop       =   2535
   ClientWidth     =   8310
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4935
   ScaleWidth      =   8310
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   335
      Left            =   7140
      TabIndex        =   13
      Top             =   4560
      Width           =   1100
   End
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   335
      Left            =   120
      TabIndex        =   12
      Top             =   4560
      Width           =   1100
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1755
      Left            =   100
      TabIndex        =   14
      Top             =   120
      Width           =   8100
      Begin VB.CheckBox chkAll 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลือกทั้งหมด"
         Height          =   225
         Left            =   360
         TabIndex        =   22
         Top             =   1470
         Width           =   1335
      End
      Begin VB.ComboBox cboLimit 
         Height          =   315
         ItemData        =   "frmEMSS333s.frx":0000
         Left            =   1230
         List            =   "frmEMSS333s.frx":0028
         Style           =   2  'Dropdown List
         TabIndex        =   7
         Top             =   960
         Width           =   2265
      End
      Begin VB.CommandButton cmdMachineID 
         Caption         =   "..."
         Height          =   315
         Left            =   6320
         TabIndex        =   2
         Top             =   240
         Width           =   365
      End
      Begin VB.CommandButton cmdDate_to 
         Height          =   315
         Left            =   5940
         Style           =   1  'Graphical
         TabIndex        =   6
         Top             =   600
         Width           =   365
      End
      Begin VB.CommandButton cmdDate_from 
         Height          =   315
         Left            =   2540
         Style           =   1  'Graphical
         TabIndex        =   4
         Top             =   600
         Width           =   365
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   335
         Left            =   6860
         TabIndex        =   11
         Top             =   600
         Width           =   1100
      End
      Begin VB.CommandButton cmdFind 
         Caption         =   "ค้นหา"
         Height          =   335
         Left            =   6860
         TabIndex        =   10
         Top             =   240
         Width           =   1100
      End
      Begin EMS.SmartTextBox txtP608ID 
         Height          =   315
         Left            =   4660
         TabIndex        =   8
         Top             =   960
         Width           =   1700
         _ExtentX        =   2990
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         Id              =   ""
         ForeColor       =   -2147483630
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
      Begin MSMask.MaskEdBox mskDate_from 
         Height          =   315
         Left            =   1230
         TabIndex        =   3
         Top             =   600
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate_to 
         Height          =   315
         Left            =   4660
         TabIndex        =   5
         Top             =   600
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskMachineID 
         Height          =   315
         Left            =   4660
         TabIndex        =   1
         Top             =   240
         Width           =   1635
         _ExtentX        =   2884
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   18
         Mask            =   "##-#####-####-##-#"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtP104ID 
         Height          =   315
         Left            =   1230
         TabIndex        =   0
         Top             =   240
         Width           =   1700
         _ExtentX        =   2990
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         Id              =   ""
         ForeColor       =   -2147483630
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
      Begin EMS.SmartTextBox txtP405ID 
         Height          =   315
         Left            =   4660
         TabIndex        =   9
         Top             =   1320
         Width           =   1700
         _ExtentX        =   2990
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         Id              =   ""
         ForeColor       =   -2147483630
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
      Begin VB.Label lblLimit 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ขอบเขต"
         Height          =   195
         Left            =   615
         TabIndex        =   21
         Top             =   1020
         Width           =   555
      End
      Begin VB.Label lblP405ID 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "พ.4-05"
         Height          =   195
         Left            =   4120
         TabIndex        =   20
         Top             =   1380
         Width           =   480
      End
      Begin VB.Label lblP104ID 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่ พ.1-04"
         Height          =   195
         Left            =   300
         TabIndex        =   19
         Top             =   300
         Width           =   870
      End
      Begin VB.Label lblMachineID 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเลขเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3040
         TabIndex        =   18
         Top             =   300
         Width           =   1560
      End
      Begin VB.Label lblDate_to 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         Height          =   195
         Left            =   4420
         TabIndex        =   17
         Top             =   660
         Width           =   180
      End
      Begin VB.Label lblDate_from 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่เบิกจาก"
         Height          =   195
         Left            =   300
         TabIndex        =   16
         Top             =   660
         Width           =   870
      End
      Begin VB.Label lblP608ID 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "พ.6-01"
         Height          =   195
         Left            =   4135
         TabIndex        =   15
         Top             =   1020
         Width           =   465
      End
   End
   Begin GridEX20.GridEX grdData 
      Height          =   2550
      Left            =   100
      TabIndex        =   23
      Top             =   1920
      Width           =   8100
      _ExtentX        =   14288
      _ExtentY        =   4498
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
      FormatStyle(1)  =   "frmEMSS333s.frx":011F
      FormatStyle(2)  =   "frmEMSS333s.frx":027B
      FormatStyle(3)  =   "frmEMSS333s.frx":032B
      FormatStyle(4)  =   "frmEMSS333s.frx":03DF
      FormatStyle(5)  =   "frmEMSS333s.frx":04B7
      FormatStyle(6)  =   "frmEMSS333s.frx":056F
      FormatStyle(7)  =   "frmEMSS333s.frx":064F
      ImageCount      =   0
      PrinterProperties=   "frmEMSS333s.frx":066F
   End
End
Attribute VB_Name = "frmEMSS333s"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const TITLE_NAME As String = "ค้นหาใบเบิกจ่ายอะไหล่"
Private Const MODULE_NAME As String = "frmEMSS333s"
Private Const SCREEN_ID = "EMSS333s"
Private mLock As clsLockUI

Private mCArray As CGrdArray
Private mCGridEx As CGridEX

Private Const CONST_FLAG_PARTIAL_REC_NAME = "(รับอะไหล่บางส่วน)"

Private Const SERVICE_OPTION_ALL = 1
Private Const SERVICE_OPTION_STOCK = 2
Private Const SERVICE_OPTION_REPAIR = 3
Private Const SERVICE_OPTION_LUBRICATE = 4
Private Const SERVICE_OPTION_STOCK_STOREHOUSE = 5

Private Const SERVICE_OPTION_NAME_ALL = "ทั้งหมด"
Private Const SERVICE_OPTION_NAME_STOCK = "เพื่อ Stock(เข้าโรงงาน)"
Private Const SERVICE_OPTION_NAME_REPAIR = "ซ่อมบำรุง"
Private Const SERVICE_OPTION_NAME_LUBRICATE = "หล่อลื่น"
Private Const SERVICE_OPTION_NAME_STOCK_STOREHOUSE = "เพื่อ Stock(เข้าคลัง)"

Private Const SERVICE_OPTION_SHORTNAME_ALL = "A"
Private Const SERVICE_OPTION_SHORTNAME_STOCK = "S"
Private Const SERVICE_OPTION_SHORTNAME_REPAIR = "R"
Private Const SERVICE_OPTION_SHORTNAME_LUBRICATE = "L"
Private Const SERVICE_OPTION_SHORTNAME_STOCK_STOREHOUSE = "H"

Private Const CONST_COL_COUNT = 21
Private Const CONST_CHECKBOX = 0
Private Const CONST_PART_REQ_ID = 1
Private Const CONST_DOH_NO = 2
Private Const CONST_P104 = 3
Private Const CONST_DOC_STATUS_DISPLAY = 4
Private Const CONST_DOC_DATE = 5
Private Const CONST_FLAG_FOR_JOB = 6
Private Const CONST_REF1_DOC_NO = 7
Private Const CONST_REF2_DOC_NO = 8
Private Const CONST_CREATE_USER = 9
Private Const CONST_CREATE_DATETIME = 10
Private Const CONST_UPDATE_USER = 11
Private Const CONST_UPDATE_DATETIME = 12
Private Const CONST_DOC_STATUS = 13
Private Const CONST_DOC_STATUS_DESC = 14
Private Const CONST_FLAG_PARTIAL_REC = 15
Private Const CONST_FLAG_PARTIAL_CLOSE = 16
Private Const CONST_FLAG_STOCK_TYPE = 17
Private Const CONST_FLAG_SAME_ORG = 18
Private Const CONST_PART_REQ_DESC = 19
Private Const CONST_FLAG_OVERHAUL = 20

Private mDOC_NO As String
Private mDOC_DATE As String
Private mPartReqID As String
Private mblnCmdOK As Boolean
Private mLOCK_DOH_NO As String
Private mDocSTATUS As String
Private mSystemCode As String
Private mFlagComponent As Boolean
Private mFlagCheckbox As Boolean

Public Property Let lLOCK_DOH_NO(pValue As String)
   mLOCK_DOH_NO = pValue
End Property

Public Property Let SetDocStatus(Status As String)
   mDocSTATUS = Status
End Property

Public Property Get DOC_NO() As String
   DOC_NO = mDOC_NO
End Property

Public Property Get DOC_DATE() As String
   DOC_DATE = mDOC_DATE
End Property

Public Property Get PartReqId()
   PartReqId = mPartReqID
End Property

Public Property Let FlagComponent(flag As Boolean)
   mFlagComponent = flag
End Property

Public Property Let FlagCheckbox(value As Boolean)
   mFlagCheckbox = value
End Property

Public Property Get CGrdArray()
   Set CGrdArray = mCArray
End Property

Public Property Get gConfirm() As Boolean
On Error GoTo ErrHandle

   gConfirm = mblnCmdOK
   
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_gConfirm")
   err.Raise gErrhandler.LastErrNo, "PropGet_gConfirm", gErrhandler.LastErrMsg
End Property

Private Sub cboLimit_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Call ClearGrid
   Call SetForm(cboLimit.ItemData(ListIndexID(cboLimit)))

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboLimit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ListIndexID(Combo1 As ComboBox) As Long
On Error GoTo ErrHandle
   Dim pData As Long
   
   If Combo1.listindex = -1 Then
      pData = 0
   Else
      pData = Combo1.listindex
   End If
   ListIndexID = pData
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ListIndexID")
   err.Raise gErrhandler.LastErrNo, "ListIndexID", gErrhandler.LastErrMsg
End Function

Private Sub SetForm(pData As Long)
On Error GoTo ErrHandle

   Select Case pData
   Case SERVICE_OPTION_ALL
      lblP608ID.Visible = False
      txtP608ID.Visible = False
      lblP405ID.Visible = False
      txtP405ID.Visible = False
   Case SERVICE_OPTION_STOCK
      lblP608ID.Visible = False
      txtP608ID.Visible = False
      lblP405ID.Visible = False
      txtP405ID.Visible = False
   Case SERVICE_OPTION_REPAIR
      txtP405ID.Visible = True
      lblP405ID.Visible = True
      lblP608ID.Visible = True
      lblP608ID.Caption = "พ.6-01"
      txtP608ID.Visible = True
   Case SERVICE_OPTION_LUBRICATE
      txtP405ID.Visible = False
      lblP405ID.Visible = False
      lblP608ID.Visible = True
      lblP608ID.Caption = "พ.6-08"
      txtP608ID.Visible = True
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetForm")
   err.Raise gErrhandler.LastErrNo, "SetForm", gErrhandler.LastErrMsg
End Sub

Private Sub chkAll_Click()
On Error GoTo ErrHandle
   
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkAll_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkAll_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrHandle
   
   Dim iRow As Integer
   Dim i As Integer
   
   iRow = grdData.row
   
   For i = 1 To mCArray.ItemCount
      mCArray(i, CONST_CHECKBOX) = chkAll.value
   Next i
   mCGridEx.Rebind

   grdData.row = iRow
   
   Call ProcessGridCheckbox
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkAll_MouseUp")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClear_Click()
On Error GoTo ErrHandle

   Call ClearField
   Call ClearGrid
   cmdSelect.Enabled = False
   Me.Enabled = True
   If txtP104ID.Enabled And txtP104ID.Visible Then
      txtP104ID.SetFocus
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

Private Sub ClearGrid()
On Error GoTo ErrHandle

   If mCArray Is Nothing Then
      GoTo BEFORE_EXIT
   End If
   If mCGridEx Is Nothing Then
      GoTo BEFORE_EXIT
   End If
   If mCArray.ItemCount = 0 Then
      GoTo BEFORE_EXIT
   End If

   mCArray.Clear
   mCGridEx.Rebind
   'grdData.ColumnAutoResize = True
   cmdSelect.Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control
            
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      ElseIf TypeOf obj Is ComboBox Then
         obj.listindex = -1
      ElseIf TypeOf obj Is ComboSelect Then
         obj.listindex = -1
      End If
   Next
   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
      mskMachineID.Text = gConstMachineFormat9
   Else ' นอกเงินทุน
      mskMachineID.Text = gConstMachineFormat8
   End If
   mskDate_from.Text = gConstMskDate
   mskDate_to.Text = gConstMskDate
   cboLimit.listindex = 0
   Call SetForm(SERVICE_OPTION_ALL)
   grdData.ItemCount = 0

Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub cmdClose_Click()
On Error GoTo ErrHandle

   mblnCmdOK = False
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

Private Sub cmdDate_from_Click()
On Error GoTo ErrHandle

   Call ClickCalendar(mskDate_from)
   With mskDate_from
      If .Enabled And .Visible Then
         .SetFocus
      End If
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_from_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDate_to_Click()
On Error GoTo ErrHandle

   Call ClickCalendar(mskDate_to)
   With mskDate_to
      If .Enabled And .Visible Then
         .SetFocus
      End If
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_to_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdFind_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If Not ValidateData Then
      mCArray.Clear
      mCGridEx.Rebind
      GoTo BEFORE_EXIT:
   End If

   If Not MySearchClick Then
      mCArray.Clear
      mCGridEx.Rebind
      Me.Enabled = True
      If txtP608ID.Enabled And txtP608ID.Visible Then
         txtP608ID.SetFocus
      End If
      cmdSelect.Enabled = False
   End If
   
   If Not mFlagCheckbox Then
      If grdData.ItemCount > 0 Then
         cmdSelect.Enabled = True
      Else
         cmdSelect.Enabled = False
      End If
   Else
      Call ProcessGridCheckbox
   End If
   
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

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
Dim obj As control

   ValidateData = False

   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         If Len(Trim$(obj.Text)) > 0 Then
            ValidateData = True
         End If
      End If
   Next
   
   If mskDate_from = gConstMskDate And mskDate_to <> gConstMskDate Then
      ValidateData = False
      MsgBox GetMsg(Missing_Data, "วันที่เบิกจาก"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If mskDate_from.Enabled And mskDate_from.Visible Then
         mskDate_from.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(mskDate_from.Text) <> gConstMskDate Then
      If Not Validate_Date(mskDate_from.Text, True, , "วันที่เบิกจาก", , False) Then
         ValidateData = False
         Me.Enabled = True
         If mskDate_from.Enabled And mskDate_from.Visible Then
            mskDate_from.SetFocus
         End If
         GoTo BEFORE_EXIT
      Else
         ValidateData = True
      End If
   End If
   
   If Trim$(mskDate_to.Text) <> gConstMskDate Then
      If Not Validate_Date(mskDate_to.Text, True, , "ถึงวันที่", , False) Then
         ValidateData = False
         Me.Enabled = True
         If mskDate_to.Enabled And mskDate_to.Visible Then
            mskDate_to.SetFocus
         End If
         GoTo BEFORE_EXIT
      Else
         ValidateData = True
      End If
   End If
   
   If InStr(mskMachineID.Text, "_") = 0 Then
      ValidateData = True
   ElseIf Not Validate_MskMachine(mskMachineID, False, "หมายเลขเครื่องจักรกล") Then
      ValidateData = False
      Me.Enabled = True
      If mskMachineID.Enabled Then
         mskMachineID.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If ValidateData = False Then
      Call GetResMsg(0, GetMsg(Require_Condition), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtP104ID.SetFocus
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub cmdMachineID_Click()
On Error GoTo ErrHandle

   If Not SelectDOH Then
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdMachineID_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function SelectDOH() As Boolean
On Error GoTo ErrHandle
Dim selFormatMask As String

   frmEMSS_301.show vbModal
   If frmEMSS_301.gConfirm Then
      If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
         selFormatMask = gConstMachineMask9
      Else ' นอกเงินทุน
         selFormatMask = gConstMachineMask8
      End If
      mskMachineID.Text = frmEMSS_301.gDOH_NO
   End If
   Unload frmEMSS_301

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectDOH")
   err.Raise gErrhandler.LastErrNo, "SelectDOH", gErrhandler.LastErrMsg
End Function

Private Sub cmdSelect_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Dim i As Integer
   
   If Not mFlagCheckbox Then
      If mCArray.ItemCount > 0 Then
         If Not FillData Then GoTo BEFORE_EXIT
         mblnCmdOK = True
         Me.Hide
      End If
   Else
      For i = mCArray.ItemCount To 1 Step -1
         If mCArray.data(i, CONST_CHECKBOX) = "0" Or mCArray.data(i, CONST_CHECKBOX) = "" Then
            mCArray.Remove (i)
         End If
      Next i
      mblnCmdOK = True
      Me.Hide
   End If
   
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

Private Function FillData() As Boolean
On Error GoTo ErrHandle
         
   Dim strForJob As String
   Dim ovhFlag As Boolean
   FillData = False
   
   If mCArray(grdData.row, CONST_FLAG_OVERHAUL) = "Y" Then ovhFlag = True
   strForJob = mCArray(grdData.row, CONST_FLAG_FOR_JOB)
   
   If gFlagForJob <> "A" Then
      If SystemCode = CONST_SYSTEM_CODE_E3 Then
         If strForJob <> SERVICE_OPTION_NAME_LUBRICATE And strForJob <> SERVICE_OPTION_NAME_STOCK Then
            MsgBox GetMsg(Invalid_Data, "ขอบเขตงาน", " เลือกได้เฉพาะงานหล่อลื่นหรืองานเพื่อ stock(เข้าโรงงาน) เท่านั้น"), vbExclamation, MSG_TITLE_EXCLAMATION
            GoTo BEFORE_EXIT
         End If
         If ovhFlag Then
            MsgBox GetMsg(Invalid_Data, "ขอบเขตงาน", " เลือกได้งานหล่อลื่นหรืองานเพื่อ stock(เข้าโรงงาน) ที่ไม่ใช่เบิกเพื่อซ่อมปรับปรุงสภาพ เท่านั้น"), vbExclamation, MSG_TITLE_EXCLAMATION
            GoTo BEFORE_EXIT
         End If
      ElseIf SystemCode = CONST_SYSTEM_CODE_E4 Then
         If strForJob <> SERVICE_OPTION_NAME_REPAIR And strForJob <> SERVICE_OPTION_NAME_STOCK Then
            MsgBox GetMsg(Invalid_Data, "ขอบเขตงาน", " เลือกได้เฉพาะงานซ่อมบำรุงหรืองานเพื่อ stock(เข้าโรงงาน) เท่านั้น"), vbExclamation, MSG_TITLE_EXCLAMATION
            GoTo BEFORE_EXIT
         End If
      ElseIf SystemCode = CONST_SYSTEM_CODE_E7 Then
         If strForJob <> SERVICE_OPTION_NAME_STOCK_STOREHOUSE Then
            MsgBox GetMsg(Invalid_Data, "ขอบเขตงาน", " เลือกได้เฉพาะงานเพื่อ stock(เข้าคลัง) เท่านั้น"), vbExclamation, MSG_TITLE_EXCLAMATION
            GoTo BEFORE_EXIT
         End If
      End If
   End If
   
   mDOC_NO = mCArray.data(grdData.RowIndex(grdData.row), CONST_P104)
   mPartReqID = mCArray.data(grdData.RowIndex(grdData.row), CONST_PART_REQ_ID)
   mDOC_DATE = mCArray.data(grdData.RowIndex(grdData.row), CONST_DOC_DATE)
   
   FillData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillData")
   err.Raise gErrhandler.LastErrNo, "FillData", gErrhandler.LastErrMsg
End Function

Private Sub Form_Activate()
On Error GoTo ErrHandle
   
   Screen.MousePointer = vbDefault
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Call InitForm_Style(Me, True, True, True)
   Call CenterForm(Me)
   Set mCGridEx = New CGridEX
   Set mCArray = New CGrdArray
   mblnCmdOK = False
   Me.Caption = TITLE_NAME & space(1) & "[" & SCREEN_ID & "]"
   Call initGrid
   Call InitMaskMachine(mskMachineID)
   Call AddcboLimit
   '   cboLimit.listindex = 0
   Call SetForm(SERVICE_OPTION_ALL)
   
   cmdDate_from.Picture = LoadResPicture("CALENDAR", 0)
   cmdDate_to.Picture = LoadResPicture("CALENDAR", 0)
   cmdSelect.Enabled = False
   
   If mLOCK_DOH_NO <> "" Then cmdMachineID.Enabled = False

   Screen.MousePointer = vbDefault
   
   If mFlagCheckbox Then
      chkAll.Visible = True
   Else
      chkAll.Visible = False
   End If
   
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

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

   Call Grid_Init_Default(grdData, True, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditCheckBox, "", 1, jgexAlignLeft, , , mFlagCheckbox)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "Id ของใบเบิกอะไหล่", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เอกสาร ใบเบิก", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่เอกสาร", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "งาน", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ พ.6-01 / พ.6-08", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ พ.4-05", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้สร้าง", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่สร้าง", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้แก้ไข", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่แก้ไข", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสสถานะ", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อสถานะ", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "flag การรับอะไหล่บางส่วน", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "flag ปิดการรับอะไหล่บางส่วน", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "FLAG_SAME_ORG", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PART_REQ_DESC", 0, jgexAlignLeft, , , False)

   m_TotalWidth = 20

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 480)

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , True)
   
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   
   If mFlagCheckbox Then
      grdData.AllowEdit = True
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub


Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set frmEMSS333s = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub AddcboLimit()
On Error GoTo ErrHandle

   cboLimit.Clear
   
   Select Case gFlagForJob

   Case SERVICE_OPTION_SHORTNAME_LUBRICATE, SERVICE_OPTION_SHORTNAME_REPAIR, SERVICE_OPTION_SHORTNAME_ALL
      cboLimit.AddItem SERVICE_OPTION_NAME_ALL
      cboLimit.ItemData(cboLimit.NewIndex) = SERVICE_OPTION_ALL

      cboLimit.AddItem SERVICE_OPTION_NAME_STOCK
      cboLimit.ItemData(cboLimit.NewIndex) = SERVICE_OPTION_STOCK

      cboLimit.AddItem SERVICE_OPTION_NAME_STOCK_STOREHOUSE
      cboLimit.ItemData(cboLimit.NewIndex) = SERVICE_OPTION_STOCK_STOREHOUSE

      cboLimit.AddItem SERVICE_OPTION_NAME_LUBRICATE
      cboLimit.ItemData(cboLimit.NewIndex) = SERVICE_OPTION_LUBRICATE
      
      cboLimit.AddItem SERVICE_OPTION_NAME_REPAIR
      cboLimit.ItemData(cboLimit.NewIndex) = SERVICE_OPTION_REPAIR
      
      cboLimit.listindex = 0
      
   Case SERVICE_OPTION_SHORTNAME_STOCK
'      cboLimit.AddItem SERVICE_OPTION_NAME_STOCK
'      cboLimit.ItemData(cboLimit.NewIndex) = SERVICE_OPTION_STOCK
      
      cboLimit.AddItem SERVICE_OPTION_NAME_STOCK_STOREHOUSE
      cboLimit.ItemData(cboLimit.NewIndex) = SERVICE_OPTION_STOCK_STOREHOUSE
      
      cboLimit.listindex = 0
      cboLimit.Enabled = False
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddcboLimit")
   err.Raise gErrhandler.LastErrNo, "AddcboLimit", gErrhandler.LastErrMsg
End Sub

Private Sub grdData_Click()
On Error GoTo ErrHandle
   
   If Not mFlagCheckbox Then
      GoTo BEFORE_EXIT
   End If
   
   If grdData.COL <> 1 Then
      GoTo BEFORE_EXIT
   End If
    
   mCArray(grdData.row, CONST_CHECKBOX) = grdData.value(CONST_CHECKBOX + 1)
   
   Call ProcessGridCheckbox
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_DblClick()
On Error GoTo ErrHandle

   
   If Not mFlagCheckbox Then
      If mCArray.ItemCount > 0 Then
         If Not FillData Then GoTo BEFORE_EXIT
         mblnCmdOK = True
         Me.Hide
      End If
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle

   If KeyCode <> 13 Then
      GoTo BEFORE_EXIT
   End If
   If mCArray.ItemCount > 0 Then
      If Not FillData Then GoTo BEFORE_EXIT
      mblnCmdOK = True
      Me.Hide
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_from_Change()
On Error GoTo ErrHandle

   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_from_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_from_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskDate_from)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_from_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_to_Change()
On Error GoTo ErrHandle

   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_to_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_to_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskDate_to)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_to_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskMachineID_Change()
On Error GoTo ErrHandle

   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskMachineID_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskMachineID_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskMachineID)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskMachineID_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtP104ID_Change()
On Error GoTo ErrHandle

   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtP104ID_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtP104ID_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtP104ID)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtP104ID_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtP405ID_Change()
On Error GoTo ErrHandle

   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtP405ID_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtP405ID_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtP405ID)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtP405ID_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtP608ID_Change()
On Error GoTo ErrHandle

   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtP608ID_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function MySearchClick() As Boolean
On Error GoTo ErrHandle
   
   Dim i As Long
   Dim lngRecordCount As Long
   Dim lngRow As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   Dim strLike As String
   Dim temp As String
   Dim blnFlagStoreHouse As Boolean
   Dim strDocStatus As String
   Dim strDocStatusDesc As String
   Dim strFlagPartialRec As String
   Dim strFlagSameOrg As String
   Dim strPartReqDesc As String
   Dim blnFlagPartialRec As Boolean
   Dim blnFlagSameOrg As Boolean
   
   Dim strTmpDate As String
   
   Dim pData() As String
   Dim aStart() As Long
   Dim aString() As String
   Dim aEof() As Boolean

   MySearchClick = False
   
   strServiceName = "E3_SrhPartReq"
   
   mCArray.Clear
   mCGridEx.Rebind
   
   If mFlagCheckbox Then
      Call ProcessGridCheckbox
   End If
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   Select Case cboLimit.ItemData(ListIndexID(cboLimit))
      Case SERVICE_OPTION_ALL
         temp = SERVICE_OPTION_SHORTNAME_ALL
         
      Case SERVICE_OPTION_STOCK
         temp = SERVICE_OPTION_SHORTNAME_STOCK
         
      Case SERVICE_OPTION_REPAIR
         temp = SERVICE_OPTION_SHORTNAME_REPAIR
         
         If Not SASDAddVar(gSASc, lngSin, "P601", ReplaceStarWithPercent(Trim$(txtP608ID.Text), strLike)) Then
            GoTo BEFORE_EXIT
         End If
         If Not SASDAddVar(gSASc, lngSin, "P601_LIKE", strLike) Then
            GoTo BEFORE_EXIT
         End If
         
         If Not SASDAddVar(gSASc, lngSin, "P405", ReplaceStarWithPercent(Trim$(txtP405ID.Text), strLike)) Then
            GoTo BEFORE_EXIT
         End If
         If Not SASDAddVar(gSASc, lngSin, "P405_LIKE", strLike) Then
            GoTo BEFORE_EXIT
         End If
         
      Case SERVICE_OPTION_LUBRICATE
         temp = SERVICE_OPTION_SHORTNAME_LUBRICATE
         
         If Not SASDAddVar(gSASc, lngSin, "P608", ReplaceStarWithPercent(Trim$(txtP608ID.Text), strLike)) Then
            GoTo BEFORE_EXIT
         End If
         If Not SASDAddVar(gSASc, lngSin, "P608_LIKE", strLike) Then
            GoTo BEFORE_EXIT
         End If
      
      Case SERVICE_OPTION_STOCK_STOREHOUSE
         temp = SERVICE_OPTION_SHORTNAME_STOCK
         blnFlagStoreHouse = True
   End Select
   
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_OPTION", temp) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not blnFlagStoreHouse Then
      If Not SASDAddVar(gSASc, lngSin, "FLAG_FOR_PAGE", gFlagForJob) Then
         GoTo BEFORE_EXIT
      End If
   Else
      If Not SASDAddVar(gSASc, lngSin, "FLAG_FOR_PAGE", "S") Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If

   If InStr(mskMachineID.Text, "_") = 0 Then
      If Not SASDAddVar(gSASc, lngSin, "DOH_NO", Replace$(Trim$(mskMachineID.Text), "-", "")) Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "P104", ReplaceStarWithPercent(Trim$(txtP104ID.Text), strLike)) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "P104_LIKE", strLike) Then
         GoTo BEFORE_EXIT
      End If
   
   If Trim$(mskDate_from.Text) <> gConstMskDate Then
      If Not SASDAddVar(gSASc, lngSin, "START_DOC_DATE", DateDMY2YMD(Trim$(mskDate_from.Text))) Then
         GoTo BEFORE_EXIT
      End If
   Else
      If Not SASDAddVar(gSASc, lngSin, "START_DOC_DATE", "") Then
         GoTo BEFORE_EXIT
      End If
   End If

   If Trim$(mskDate_to.Text) <> gConstMskDate Then
      If Not SASDAddVar(gSASc, lngSin, "END_DOC_DATE", DateDMY2YMD(Trim$(mskDate_to.Text))) Then
         GoTo BEFORE_EXIT
      End If
   Else
      If Not SASDAddVar(gSASc, lngSin, "END_DOC_DATE", "") Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Len(Trim$(mDocSTATUS)) <> 0 Then
      If Not SASDAddVar(gSASc, lngSin, "DOC_STATUS", mDocSTATUS) Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   If mFlagComponent Then
      If Not SASDAddVar(gSASc, lngSin, "FLAG_COMPONENT", IIf(mFlagComponent, FLAG_COMPONENT_YES, FLAG_COMPONENT_NO)) Then
         GoTo BEFORE_EXIT
      End If
   End If

   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_List(gSASc, lngSout, lngRetCode, strRetMsg, True) Then
      GoTo BEFORE_EXIT
   End If

   lngRecordCount = val(gSASc.SASDGetValue(lngSout, "ROW_COUNT"))
   If lngRecordCount <= 0 Then
      GoTo BEFORE_EXIT:
   End If
   
   ReDim pData(CONST_COL_COUNT - 1) As String
   ReDim aStart(CONST_COL_COUNT - 1) As Long
   ReDim aString(CONST_COL_COUNT - 1) As String
   ReDim aEof(CONST_COL_COUNT - 1) As Boolean
   
   For i = 0 To CONST_COL_COUNT - 1
      aStart(i) = 1
   Next i
   
   aString(CONST_PART_REQ_ID) = SASDGetValue(gSASc, lngSout, "PART_REQ_ID")
   aString(CONST_DOH_NO) = SASDGetValue(gSASc, lngSout, "DOH_NO")
   aString(CONST_P104) = SASDGetValue(gSASc, lngSout, "P104")
'   aString(CONST_DOC_STATUS_DISPLAY) = SASDGetValue(gSASc, lngSout, "DOC_STATUS_DISPLAY")
   aString(CONST_DOC_DATE) = SASDGetValue(gSASc, lngSout, "DOC_DATE")
   aString(CONST_FLAG_FOR_JOB) = SASDGetValue(gSASc, lngSout, "FLAG_FOR_JOB")
   aString(CONST_REF1_DOC_NO) = SASDGetValue(gSASc, lngSout, "REF1_DOC_NO")
   aString(CONST_REF2_DOC_NO) = SASDGetValue(gSASc, lngSout, "REF2_DOC_NO")
   aString(CONST_CREATE_USER) = SASDGetValue(gSASc, lngSout, "CREATE_USER")
   aString(CONST_CREATE_DATETIME) = SASDGetValue(gSASc, lngSout, "CREATE_DATETIME")
   aString(CONST_UPDATE_USER) = SASDGetValue(gSASc, lngSout, "UPDATE_USER")
   aString(CONST_UPDATE_DATETIME) = SASDGetValue(gSASc, lngSout, "UPDATE_DATETIME")
   aString(CONST_DOC_STATUS) = SASDGetValue(gSASc, lngSout, "DOC_STATUS")
   aString(CONST_DOC_STATUS_DESC) = SASDGetValue(gSASc, lngSout, "DOC_STATUS_DESC")
   aString(CONST_FLAG_PARTIAL_REC) = SASDGetValue(gSASc, lngSout, "FLAG_PARTIAL_REC")
   aString(CONST_FLAG_PARTIAL_CLOSE) = SASDGetValue(gSASc, lngSout, "FLAG_PARTIAL_CLOSE")
   aString(CONST_FLAG_STOCK_TYPE) = SASDGetValue(gSASc, lngSout, "FLAG_STOCK_TYPE")
   aString(CONST_FLAG_SAME_ORG) = SASDGetValue(gSASc, lngSout, "FLAG_SAME_ORG")
   aString(CONST_PART_REQ_DESC) = SASDGetValue(gSASc, lngSout, "PART_REQ_DESC")
   aString(CONST_FLAG_OVERHAUL) = SASDGetValue(gSASc, lngSout, "FLAG_OVERHAUL")
   
   For i = 1 To lngRecordCount

      lngRow = i - 1
      
      pData(CONST_FLAG_OVERHAUL) = GetParam(aString(CONST_FLAG_OVERHAUL), aStart(CONST_FLAG_OVERHAUL), aEof(CONST_FLAG_OVERHAUL))
      
      pData(CONST_PART_REQ_ID) = GetParam(aString(CONST_PART_REQ_ID), aStart(CONST_PART_REQ_ID), aEof(CONST_PART_REQ_ID))
      temp = GetParam(aString(CONST_DOH_NO), aStart(CONST_DOH_NO), aEof(CONST_DOH_NO))
      pData(CONST_DOH_NO) = IIf(temp <> "", Format_Machine(temp), "")
      pData(CONST_P104) = GetParam(aString(CONST_P104), aStart(CONST_P104), aEof(CONST_P104))
      
      strDocStatus = GetParam(aString(CONST_DOC_STATUS), aStart(CONST_DOC_STATUS), aEof(CONST_DOC_STATUS))
      strDocStatusDesc = GetParam(aString(CONST_DOC_STATUS_DESC), aStart(CONST_DOC_STATUS_DESC), aEof(CONST_DOC_STATUS_DESC))
      strFlagPartialRec = GetParam(aString(CONST_FLAG_PARTIAL_REC), aStart(CONST_FLAG_PARTIAL_REC), aEof(CONST_FLAG_PARTIAL_REC))
      strFlagSameOrg = GetParam(aString(CONST_FLAG_SAME_ORG), aStart(CONST_FLAG_SAME_ORG), aEof(CONST_FLAG_SAME_ORG))
      strPartReqDesc = GetParam(aString(CONST_PART_REQ_DESC), aStart(CONST_PART_REQ_DESC), aEof(CONST_PART_REQ_DESC))
      
      blnFlagPartialRec = IIf(strFlagPartialRec = FLAG_Y, True, False)
      blnFlagSameOrg = IIf(strFlagSameOrg = FLAG_Y, True, False)
      pData(CONST_DOC_STATUS_DISPLAY) = GetDocStatus("B", strDocStatus, strPartReqDesc, blnFlagPartialRec, blnFlagSameOrg)
      
      strTmpDate = GetParam(aString(CONST_DOC_DATE), aStart(CONST_DOC_DATE), aEof(CONST_DOC_DATE))
      If strTmpDate <> "" Then
         pData(CONST_DOC_DATE) = UserDateToThai(strTmpDate)
      End If
      
      pData(CONST_FLAG_STOCK_TYPE) = GetParam(aString(CONST_FLAG_STOCK_TYPE), aStart(CONST_FLAG_STOCK_TYPE), aEof(CONST_FLAG_STOCK_TYPE))
      temp = GetParam(aString(CONST_FLAG_FOR_JOB), aStart(CONST_FLAG_FOR_JOB), aEof(CONST_FLAG_FOR_JOB))
      Select Case temp
      Case SERVICE_OPTION_SHORTNAME_STOCK
         If pData(CONST_FLAG_STOCK_TYPE) = 2 Then
            pData(CONST_FLAG_FOR_JOB) = SERVICE_OPTION_NAME_STOCK
         ElseIf pData(CONST_FLAG_STOCK_TYPE) = 1 Then
            pData(CONST_FLAG_FOR_JOB) = SERVICE_OPTION_NAME_STOCK_STOREHOUSE
         End If
      Case SERVICE_OPTION_SHORTNAME_REPAIR
         pData(CONST_FLAG_FOR_JOB) = SERVICE_OPTION_NAME_REPAIR
      Case SERVICE_OPTION_SHORTNAME_LUBRICATE
         pData(CONST_FLAG_FOR_JOB) = SERVICE_OPTION_NAME_LUBRICATE
      End Select
      
      pData(CONST_REF1_DOC_NO) = GetParam(aString(CONST_REF1_DOC_NO), aStart(CONST_REF1_DOC_NO), aEof(CONST_REF1_DOC_NO))
      pData(CONST_REF2_DOC_NO) = GetParam(aString(CONST_REF2_DOC_NO), aStart(CONST_REF2_DOC_NO), aEof(CONST_REF2_DOC_NO))
      pData(CONST_CREATE_USER) = GetParam(aString(CONST_CREATE_USER), aStart(CONST_CREATE_USER), aEof(CONST_CREATE_USER))
      
      strTmpDate = GetParam(aString(CONST_CREATE_DATETIME), aStart(CONST_CREATE_DATETIME), aEof(CONST_CREATE_DATETIME))
      If strTmpDate <> "" Then
         pData(CONST_CREATE_DATETIME) = UserDateToThai(strTmpDate)
      End If
   
      pData(CONST_UPDATE_USER) = GetParam(aString(CONST_UPDATE_USER), aStart(CONST_UPDATE_USER), aEof(CONST_UPDATE_USER))
      
      strTmpDate = GetParam(aString(CONST_UPDATE_DATETIME), aStart(CONST_UPDATE_DATETIME), aEof(CONST_UPDATE_DATETIME))
      If strTmpDate <> "" Then
         pData(CONST_UPDATE_DATETIME) = UserDateToThai(strTmpDate)
      End If
            
      If Not mCArray.Add(pData) Then
         GoTo BEFORE_EXIT
      End If

   Next i

   mCGridEx.Rebind

   MySearchClick = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "MySearchClick")
   err.Raise gErrhandler.LastErrNo, "MySearchClick", gErrhandler.LastErrMsg
End Function

Private Sub txtP608ID_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtP608ID)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtP608ID_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ProcessGridCheckbox()
On Error GoTo ErrHandle
   
   Dim i As Integer
   Dim blnUnCheckAtLeastOne As Boolean
   Dim blnCheckAtLeastOne As Boolean
   
   If grdData.Rowcount <= 0 Then
      chkAll.value = 0
      cmdSelect.Enabled = False
      GoTo BEFORE_EXIT
   End If
  
   For i = 1 To mCArray.ItemCount
      If mCArray(i, CONST_CHECKBOX) = "0" Or mCArray(i, CONST_CHECKBOX) = "" Then
         blnUnCheckAtLeastOne = True
      Else
         blnCheckAtLeastOne = True
      End If
   Next i
   
   If blnUnCheckAtLeastOne Then
      chkAll.value = 0
   Else
      chkAll.value = 1
   End If
   
   If blnCheckAtLeastOne Then
      cmdSelect.Enabled = True
   Else
      cmdSelect.Enabled = False
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ProcessGridCheckbox")
   err.Raise gErrhandler.LastErrNo, "ProcessGridCheckbox", gErrhandler.LastErrMsg
End Sub
