VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS732 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาเลขที่บันทึก"
   ClientHeight    =   5445
   ClientLeft      =   3330
   ClientTop       =   2535
   ClientWidth     =   8310
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5445
   ScaleWidth      =   8310
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   300
      Left            =   7140
      TabIndex        =   14
      Top             =   5055
      Width           =   1100
   End
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   300
      Left            =   120
      TabIndex        =   13
      Top             =   5055
      Width           =   1100
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ค้นหา"
      Height          =   1395
      Left            =   120
      TabIndex        =   15
      Top             =   120
      Width           =   8055
      Begin VB.ComboBox cboLimit 
         Height          =   315
         ItemData        =   "frmEMSS732.frx":0000
         Left            =   1500
         List            =   "frmEMSS732.frx":0028
         Style           =   2  'Dropdown List
         TabIndex        =   7
         Top             =   960
         Width           =   2265
      End
      Begin VB.CommandButton cmdMachineID 
         Caption         =   "..."
         Height          =   300
         Left            =   6300
         TabIndex        =   2
         Top             =   240
         Visible         =   0   'False
         Width           =   300
      End
      Begin VB.CommandButton cmdDate_to 
         Height          =   300
         Left            =   5670
         Style           =   1  'Graphical
         TabIndex        =   6
         Top             =   600
         Width           =   300
      End
      Begin VB.CommandButton cmdDate_from 
         Height          =   300
         Left            =   2820
         Style           =   1  'Graphical
         TabIndex        =   4
         Top             =   600
         Width           =   300
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   6780
         TabIndex        =   11
         Top             =   600
         Width           =   1100
      End
      Begin VB.CommandButton cmdFind 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   6780
         TabIndex        =   10
         Top             =   240
         Width           =   1100
      End
      Begin EMS.SmartTextBox txtP608ID 
         Height          =   315
         Left            =   4620
         TabIndex        =   8
         Top             =   960
         Visible         =   0   'False
         Width           =   1635
         _ExtentX        =   2884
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
         Height          =   300
         Left            =   1500
         TabIndex        =   3
         Top             =   600
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate_to 
         Height          =   300
         Left            =   4350
         TabIndex        =   5
         Top             =   600
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskMachineID 
         Height          =   300
         Left            =   4620
         TabIndex        =   1
         Top             =   240
         Visible         =   0   'False
         Width           =   1635
         _ExtentX        =   2884
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   18
         Mask            =   "##-#####-####-##-#"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtP104ID 
         Height          =   315
         Left            =   1500
         TabIndex        =   0
         Top             =   240
         Width           =   1635
         _ExtentX        =   2884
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
         Left            =   4620
         TabIndex        =   9
         Top             =   960
         Visible         =   0   'False
         Width           =   1635
         _ExtentX        =   2884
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
         Caption         =   "ประเภทการขอ"
         Height          =   195
         Left            =   435
         TabIndex        =   22
         Top             =   960
         Width           =   1005
      End
      Begin VB.Label lblP405ID 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "พ.4-05"
         Height          =   195
         Left            =   4095
         TabIndex        =   21
         Top             =   960
         Visible         =   0   'False
         Width           =   480
      End
      Begin VB.Label lblP104ID 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่บันทึก"
         Height          =   195
         Left            =   660
         TabIndex        =   20
         Top             =   240
         Width           =   795
      End
      Begin VB.Label lblMachineID 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเลขเครื่องจักร"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3210
         TabIndex        =   19
         Top             =   240
         Visible         =   0   'False
         Width           =   1365
      End
      Begin VB.Label lblDate_to 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         Height          =   195
         Left            =   4125
         TabIndex        =   18
         Top             =   600
         Width           =   180
      End
      Begin VB.Label lblDate_from 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่เบิกจาก"
         Height          =   195
         Left            =   585
         TabIndex        =   17
         Top             =   600
         Width           =   870
      End
      Begin VB.Label lblP608ID 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "พ.6-01"
         Height          =   195
         Left            =   4110
         TabIndex        =   16
         Top             =   960
         Visible         =   0   'False
         Width           =   465
      End
   End
   Begin GridEX20.GridEX grdData 
      Height          =   3435
      Left            =   120
      TabIndex        =   12
      Top             =   1560
      Width           =   8085
      _ExtentX        =   14261
      _ExtentY        =   6059
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      MethodHoldFields=   -1  'True
      AllowColumnDrag =   0   'False
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   6
      Column(1)       =   "frmEMSS732.frx":011F
      Column(2)       =   "frmEMSS732.frx":0277
      Column(3)       =   "frmEMSS732.frx":037F
      Column(4)       =   "frmEMSS732.frx":0483
      Column(5)       =   "frmEMSS732.frx":059B
      Column(6)       =   "frmEMSS732.frx":0687
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS732.frx":07B3
      FormatStyle(2)  =   "frmEMSS732.frx":090F
      FormatStyle(3)  =   "frmEMSS732.frx":09BF
      FormatStyle(4)  =   "frmEMSS732.frx":0A73
      FormatStyle(5)  =   "frmEMSS732.frx":0B4B
      FormatStyle(6)  =   "frmEMSS732.frx":0C03
      ImageCount      =   0
      PrinterProperties=   "frmEMSS732.frx":0CE3
   End
End
Attribute VB_Name = "frmEMSS732"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const TITLE_NAME As String = "ค้นหาเลขที่บันทึก"
Private Const MODULE_NAME As String = "frmEMSS732"
Private Const SCREEN_ID = "EMSS732"
Private mLock As clsLockUI

Private mCArray As CgrdArray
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

Private Const CONST_COL_COUNT = 13
'Private Const CONST_PART_REQ_ID = 0
Private Const CONST_DOH_NO = 0
Private Const CONST_P104 = 1
Private Const CONST_DOC_STATUS_DISPLAY = 2
Private Const CONST_DOC_DATE = 3
Private Const CONST_FLAG_FOR_JOB = 4
'Private Const CONST_REF1_DOC_NO = 6
'Private Const CONST_REF2_DOC_NO = 7
Private Const CONST_CREATE_USER = 5
Private Const CONST_CREATE_DATETIME = 6
Private Const CONST_UPDATE_USER = 7
Private Const CONST_UPDATE_DATETIME = 8
Private Const CONST_Doc_Status = 9
Private Const CONST_DOC_STATUS_DESC = 10
Private Const CONST_FLAG_PARTIAL_REC = 11
Private Const CONST_FLAG_PARTIAL_CLOSE = 12

Private mDOC_NO As String
Private mPartReqID As String
Private mblnCmdOK As Boolean
Private mLOCK_DOH_NO As String

Public Property Let lLOCK_DOH_NO(pValue As String)
   mLOCK_DOH_NO = pValue
End Property

Public Property Get DOC_NO() As String
On Error GoTo ErrHandle

   DOC_NO = mDOC_NO

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_Doc_No")
   Err.Raise gErrhandler.LastErrNo, "PropGet_Doc_No", gErrhandler.LastErrMsg
End Property

Public Property Get PartReqId()
On Error GoTo ErrHandle

   PartReqId = mPartReqID
   
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_PartReqId")
   Err.Raise gErrhandler.LastErrNo, "PropGet_PartReqId", gErrhandler.LastErrMsg
End Property

Public Property Get gConfirm() As Boolean
On Error GoTo ErrHandle

   gConfirm = mblnCmdOK
   
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_gConfirm")
   Err.Raise gErrhandler.LastErrNo, "PropGet_gConfirm", gErrhandler.LastErrMsg
End Property

Private Sub cboLimit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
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
      pData = FindStringIndex(Combo1, Combo1.Text, True)
   Else
      pData = Combo1.listindex
   End If
   ListIndexID = pData
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ListIndexID")
   Err.Raise gErrhandler.LastErrNo, "ListIndexID", gErrhandler.LastErrMsg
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
   Err.Raise gErrhandler.LastErrNo, "SetForm", gErrhandler.LastErrMsg
End Sub

Private Sub cmdClear_Click()
On Error GoTo ErrHandle

   Call ClearField
   Call ClearGrid
   cmdSelect.enabled = False
   Me.enabled = True
   If txtP104ID.enabled And txtP104ID.Visible Then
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
   cmdSelect.enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control
            
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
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
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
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
      If .enabled And .Visible Then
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
      If .enabled And .Visible Then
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
   If Not mLock.LockUI Then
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
      Me.enabled = True
      If txtP608ID.enabled And txtP608ID.Visible Then
         txtP608ID.SetFocus
      End If
      cmdSelect.enabled = False
   Else
      If grdData.ItemCount > 0 Then
         cmdSelect.enabled = True
      Else
         cmdSelect.enabled = False
      End If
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
      MsgBox GetMsg(Missing_Data, "วันที่เริ่มงาน"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.enabled = True
      If mskDate_from.enabled And mskDate_from.Visible Then
         mskDate_from.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(mskDate_from.Text) <> gConstMskDate Then
      If Not Validate_Date(mskDate_from.Text, True, , "วันที่เริ่มงาน", , False) Then
         ValidateData = False
         Me.enabled = True
         If mskDate_from.enabled And mskDate_from.Visible Then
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
         Me.enabled = True
         If mskDate_to.enabled And mskDate_to.Visible Then
            mskDate_to.SetFocus
         End If
         GoTo BEFORE_EXIT
      Else
         ValidateData = True
      End If
   End If
   
   If InStr(mskMachineID.Text, "_") = 0 Then
      ValidateData = True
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
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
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
   Err.Raise gErrhandler.LastErrNo, "SelectDOH", gErrhandler.LastErrMsg
End Function

Private Sub cmdSelect_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If mCArray.ItemCount > 0 Then
      If Not FillData Then GoTo BEFORE_EXIT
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

   FillData = False

   mDOC_NO = mCArray.Data(grdData.RowIndex(grdData.row), CONST_P104)
   'mPartReqId = mCArray.data(grdData.RowIndex(grdData.Row), CONST_PART_REQ_ID)
   
   FillData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillData")
   Err.Raise gErrhandler.LastErrNo, "FillData", gErrhandler.LastErrMsg
End Function

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call InitForm_Style(Me, True, True, True)
   Call CenterForm(Me)
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   mblnCmdOK = False
   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
   Call InitGrid
   Call InitMaskMachine(mskMachineID)
   Call AddcboLimit
   cboLimit.listindex = 0
   Call SetForm(SERVICE_OPTION_ALL)
   
   cmdDate_from.Picture = LoadResPicture("CALENDAR", 0)
   cmdDate_to.Picture = LoadResPicture("CALENDAR", 0)
   cmdSelect.enabled = False
   
   If mLOCK_DOH_NO <> "" Then cmdMachineID.enabled = False
   
   Screen.MousePointer = vbDefault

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

Private Sub InitGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "Id ของใบเบิกอะไหล่", 0, jgexAlignLeft, , , False)
   'Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักร", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่บันทึก", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่เอกสาร", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "งาน", 4, jgexAlignCenter)
   'Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ พ.6-01 / พ.6-08", 3, jgexAlignCenter)
   'Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ พ.4-05", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้สร้าง", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่สร้าง", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้แก้ไข", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่แก้ไข", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสสถานะ", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อสถานะ", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "flag การรับอะไหล่บางส่วน", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "flag ปิดการรับอะไหล่บางส่วน", 0, jgexAlignLeft, , , False)

   m_TotalWidth = 15

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 480)

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.Init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub


Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set frmEMSS732 = Nothing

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
   Case FLAG_FOR_JOB_LUBRICATE_FLAG
      cboLimit.AddItem SERVICE_OPTION_NAME_ALL
      cboLimit.ItemData(cboLimit.NewIndex) = SERVICE_OPTION_ALL
      
      cboLimit.AddItem SERVICE_OPTION_NAME_STOCK
      cboLimit.ItemData(cboLimit.NewIndex) = SERVICE_OPTION_STOCK
      
      cboLimit.AddItem SERVICE_OPTION_NAME_LUBRICATE
      cboLimit.ItemData(cboLimit.NewIndex) = SERVICE_OPTION_LUBRICATE
      
   Case FLAG_FOR_JOB_REPAIR_FLAG
      cboLimit.AddItem SERVICE_OPTION_NAME_ALL
      cboLimit.ItemData(cboLimit.NewIndex) = SERVICE_OPTION_ALL
      
      cboLimit.AddItem SERVICE_OPTION_NAME_STOCK
      cboLimit.ItemData(cboLimit.NewIndex) = SERVICE_OPTION_STOCK
      
      cboLimit.AddItem SERVICE_OPTION_NAME_REPAIR
      cboLimit.ItemData(cboLimit.NewIndex) = SERVICE_OPTION_REPAIR
      
   Case SERVICE_OPTION_SHORTNAME_STOCK
      cboLimit.AddItem SERVICE_OPTION_NAME_STOCK
      cboLimit.ItemData(cboLimit.NewIndex) = SERVICE_OPTION_STOCK
      
      cboLimit.listindex = 0
      cboLimit.enabled = False
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddcboLimit")
   Err.Raise gErrhandler.LastErrNo, "AddcboLimit", gErrhandler.LastErrMsg
End Sub

Private Sub grdData_DblClick()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If mCArray.ItemCount > 0 Then
      If Not FillData Then GoTo BEFORE_EXIT
      mblnCmdOK = True
      Me.Hide
   End If
   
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
   Dim pData() As String
   Dim strLike As String
   Dim temp As String
   Dim cls As clsPipeData
   
   MySearchClick = False
   
   strServiceName = "E3_SrhPartReq"
   
   mCArray.Clear
   mCGridEx.Rebind
   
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
   End Select
   
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_OPTION", temp) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "FLAG_FOR_PAGE", gFlagForJob) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.Org_ID) Then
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
   Set cls = New clsPipeData
   
   With cls
      
      If Not cls.Init(gSASc, ColumnPipe, lngRecordCount, CONST_COL_COUNT, lngSout) Then
         GoTo BEFORE_EXIT
      End If
      
      Call .SetValue(CONST_DOH_NO, "DOH_NO")
      Call .SetValue(CONST_P104, "P104")
      Call .SetValue(CONST_DOC_DATE, "DOC_DATE")
      Call .SetValue(CONST_FLAG_FOR_JOB, "FLAG_FOR_JOB")
      Call .SetValue(CONST_CREATE_USER, "CREATE_USER")
      Call .SetValue(CONST_CREATE_DATETIME, "CREATE_DATETIME")
      Call .SetValue(CONST_UPDATE_USER, "UPDATE_USER")
      Call .SetValue(CONST_UPDATE_DATETIME, "UPDATE_DATETIME")
      Call .SetValue(CONST_Doc_Status, "DOC_STATUS")
      Call .SetValue(CONST_DOC_STATUS_DESC, "DOC_STATUS_DESC")
      Call .SetValue(CONST_FLAG_PARTIAL_REC, "FLAG_PARTIAL_REC")
      Call .SetValue(CONST_FLAG_PARTIAL_CLOSE, "FLAG_PARTIAL_CLOSE")
      
      For i = 1 To lngRecordCount
   
         pData(CONST_DOH_NO) = Format_Machine(.GetValue(CONST_DOH_NO))
         pData(CONST_P104) = .GetValue(CONST_P104)
         pData(CONST_DOC_STATUS_DESC) = .GetValue(CONST_DOC_STATUS_DESC)
         pData(CONST_Doc_Status) = .GetValue(CONST_Doc_Status)
         pData(CONST_FLAG_PARTIAL_REC) = .GetValue(CONST_FLAG_PARTIAL_REC)
         pData(CONST_FLAG_PARTIAL_CLOSE) = .GetValue(CONST_FLAG_PARTIAL_CLOSE)

         Select Case pData(CONST_Doc_Status)
         Case gReqStatus.Open
            pData(CONST_DOC_STATUS_DISPLAY) = pData(CONST_DOC_STATUS_DESC)
         Case gReqStatus.Approve
            If pData(CONST_FLAG_PARTIAL_REC) = "N" Then
               pData(CONST_DOC_STATUS_DISPLAY) = pData(CONST_DOC_STATUS_DESC)
            Else
               pData(CONST_DOC_STATUS_DISPLAY) = pData(CONST_DOC_STATUS_DESC) & _
                                                 CONST_FLAG_PARTIAL_REC_NAME
            End If
         Case gReqStatus.Procument
            If pData(CONST_FLAG_PARTIAL_REC) = "N" Then
               pData(CONST_DOC_STATUS_DISPLAY) = pData(CONST_DOC_STATUS_DESC)
            Else
               pData(CONST_DOC_STATUS_DISPLAY) = pData(CONST_DOC_STATUS_DESC) & _
                                                 CONST_FLAG_PARTIAL_REC_NAME
            End If
         Case gReqStatus.Close
            If pData(CONST_FLAG_PARTIAL_REC) = "N" Then
               pData(CONST_DOC_STATUS_DISPLAY) = pData(CONST_DOC_STATUS_DESC)
            Else
               pData(CONST_DOC_STATUS_DISPLAY) = pData(CONST_DOC_STATUS_DESC) & _
                                                 CONST_FLAG_PARTIAL_REC_NAME
            End If
         Case gReqStatus.Cancel
            If pData(CONST_FLAG_PARTIAL_REC) = "N" Then
               pData(CONST_DOC_STATUS_DISPLAY) = pData(CONST_DOC_STATUS_DESC)
            Else
               pData(CONST_DOC_STATUS_DISPLAY) = pData(CONST_DOC_STATUS_DESC) & _
                                                 CONST_FLAG_PARTIAL_REC_NAME
            End If
         End Select
         
         pData(CONST_DOC_DATE) = UserDateToThai(.GetValue(CONST_DOC_DATE))
         temp = .GetValue(CONST_FLAG_FOR_JOB)
         Select Case temp
         Case SERVICE_OPTION_SHORTNAME_STOCK
            pData(CONST_FLAG_FOR_JOB) = SERVICE_OPTION_NAME_STOCK
         Case SERVICE_OPTION_SHORTNAME_REPAIR
            pData(CONST_FLAG_FOR_JOB) = SERVICE_OPTION_NAME_REPAIR
         Case SERVICE_OPTION_SHORTNAME_LUBRICATE
            pData(CONST_FLAG_FOR_JOB) = SERVICE_OPTION_NAME_LUBRICATE
         End Select

         pData(CONST_CREATE_USER) = .GetValue(CONST_CREATE_USER)
         pData(CONST_CREATE_DATETIME) = UserDateToThai(.GetValue(CONST_CREATE_DATETIME))
         pData(CONST_UPDATE_USER) = .GetValue(CONST_UPDATE_USER)
         pData(CONST_UPDATE_DATETIME) = UserDateToThai(.GetValue(CONST_UPDATE_DATETIME))
         
         If Not mCArray.Add(pData) Then
            GoTo BEFORE_EXIT
         End If
   
      Next i
   
   End With

   mCGridEx.Rebind

   MySearchClick = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "MySearchClick")
   Err.Raise gErrhandler.LastErrNo, "MySearchClick", gErrhandler.LastErrMsg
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
