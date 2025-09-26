VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS421s 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาใบขอซ่อม"
   ClientHeight    =   4935
   ClientLeft      =   3630
   ClientTop       =   3555
   ClientWidth     =   8310
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4935
   ScaleWidth      =   8310
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   300
      Left            =   7140
      TabIndex        =   11
      Top             =   4560
      Width           =   1100
   End
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   300
      Left            =   120
      TabIndex        =   10
      Top             =   4560
      Width           =   1100
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ค้นหา"
      Height          =   1725
      Left            =   120
      TabIndex        =   12
      Top             =   120
      Width           =   8055
      Begin VB.ComboBox cboRepairType 
         Height          =   315
         Left            =   1740
         Style           =   2  'Dropdown List
         TabIndex        =   17
         Top             =   1320
         Width           =   2655
      End
      Begin VB.CommandButton cmdMachineID 
         Caption         =   "..."
         Height          =   300
         Left            =   3420
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   600
         Width           =   300
      End
      Begin VB.CommandButton cmdDateTo 
         Height          =   300
         Left            =   5040
         Style           =   1  'Graphical
         TabIndex        =   6
         TabStop         =   0   'False
         Top             =   960
         Width           =   300
      End
      Begin VB.CommandButton cmdDateFrom 
         Height          =   300
         Left            =   3060
         Style           =   1  'Graphical
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   960
         Width           =   300
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   6780
         TabIndex        =   8
         Top             =   600
         Width           =   1100
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   6780
         TabIndex        =   7
         Top             =   240
         Width           =   1100
      End
      Begin EMS.SmartTextBox txtF601 
         Height          =   315
         Left            =   1740
         TabIndex        =   0
         Top             =   240
         Width           =   1635
         _ExtentX        =   2884
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   16777215
         MaxValue        =   0
         MaxLength       =   20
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
      Begin MSMask.MaskEdBox mskDateFrom 
         Height          =   300
         Left            =   1740
         TabIndex        =   3
         Top             =   960
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDateTo 
         Height          =   300
         Left            =   3720
         TabIndex        =   5
         Top             =   960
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
         Left            =   1740
         TabIndex        =   1
         Top             =   600
         Width           =   1635
         _ExtentX        =   2884
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   18
         Mask            =   "##-#####-####-##-#"
         PromptChar      =   "_"
      End
      Begin VB.Label lblRepairType 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ประเภทการซ่อม"
         Height          =   255
         Left            =   360
         TabIndex        =   18
         Top             =   1320
         Width           =   1335
      End
      Begin VB.Label lblMachineID 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเลขเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   135
         TabIndex        =   16
         Top             =   600
         Width           =   1560
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         Height          =   255
         Index           =   1
         Left            =   3420
         TabIndex        =   15
         Top             =   960
         Width           =   255
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ให้บริการจาก"
         Height          =   255
         Index           =   0
         Left            =   360
         TabIndex        =   14
         Top             =   960
         Width           =   1335
      End
      Begin VB.Label lblP608ID 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่ พ.6-01"
         Height          =   255
         Left            =   720
         TabIndex        =   13
         Top             =   240
         Width           =   975
      End
   End
   Begin GridEX20.GridEX grdData 
      Height          =   2595
      Left            =   120
      TabIndex        =   9
      Top             =   1890
      Width           =   8085
      _ExtentX        =   14261
      _ExtentY        =   4577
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
      ColumnsCount    =   7
      Column(1)       =   "frmEMSS421s.frx":0000
      Column(2)       =   "frmEMSS421s.frx":014C
      Column(3)       =   "frmEMSS421s.frx":0254
      Column(4)       =   "frmEMSS421s.frx":0388
      Column(5)       =   "frmEMSS421s.frx":04A8
      Column(6)       =   "frmEMSS421s.frx":05AC
      Column(7)       =   "frmEMSS421s.frx":06B0
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS421s.frx":07BC
      FormatStyle(2)  =   "frmEMSS421s.frx":0918
      FormatStyle(3)  =   "frmEMSS421s.frx":09C8
      FormatStyle(4)  =   "frmEMSS421s.frx":0A7C
      FormatStyle(5)  =   "frmEMSS421s.frx":0B54
      FormatStyle(6)  =   "frmEMSS421s.frx":0C0C
      ImageCount      =   0
      PrinterProperties=   "frmEMSS421s.frx":0CEC
   End
End
Attribute VB_Name = "frmEMSS421s"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const CONST_COL_COUNT = 20
Private Const CONST_REPAIR_REQ_ID = 0
Private Const CONST_DOC_DATE = 1
Private Const CONST_DOC_NO = 2
Private Const CONST_FLAG_APPROVE = 3
Private Const CONST_REPAIR_REQ_DOC_STATUS = 4
Private Const CONST_DOH_NO = 5
Private Const CONST_REPAIR_REQ_TYPE = 6
Private Const CONST_CREATE_USER = 7
Private Const CONST_CREATE_DATETIME = 8
Private Const CONST_UPDATE_USER = 9
Private Const CONST_UPDATE_DATETIME = 10
Private Const CONST_ORG_ID = 11
Private Const CONST_DOH_ID = 12
Private Const CONST_EQUIP_NAME = 13
Private Const CONST_EQ_MAKE_CODE = 14
Private Const CONST_EQ_MAKE_NAME = 15
Private Const CONST_EQ_MODEL_CODE = 16
Private Const CONST_EQ_MODEL_NAME = 17
Private Const CONST_SP_ID = 18
Private Const CONST_SP_DESC = 19

Private mCArray As CgrdArray
Private mCGridEx As CGridEX

Private Const TITLE_NAME As String = "ค้นหาใบขอซ่อม"
Private Const MODULE_NAME As String = "frmEMSS421s"
Private Const SCREEN_ID = "EMSS421s"
Private mLock As clsLockUI

Private Const CONST_OPEN = "จัดทำเอกสาร"
Private Const CONST_APPROVE = "อนุมัติ"
Private Const CONST_CLOSE = "ปิด"

Private DateFrom As String
Private DateTo As String
Private mREPAIR_REQ_ID As String
Private mORG_ID As String
Private mDOC_NO As String
Private mDOC_DATE As String
Private mDOH_ID As String
Private mDOH_NO As String
Private mEQUIP_NAME As String
Private mCREATE_USER As String
Private mCREATE_DATETIME As String
Private mUPDATE_USER As String
Private mUPDATE_DATETIME As String
Private mEQ_MAKE_CODE As String
Private mEQ_MAKE_NAME As String
Private mEQ_MODEL_CODE As String
Private mEQ_MODEL_NAME As String
Private mSP_ID As String
Private mSP_DESC As String
Private mREPAIR_REQ_DOC_STATUS As String
Private mStatus As String
Private mblnCmdOK As Boolean
Private mRepairReqType As String

Public Property Get REPAIR_REQ_ID() As String
On Error GoTo ErrHandle

   REPAIR_REQ_ID = mREPAIR_REQ_ID

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_REPAIR_REQ_ID")
   err.Raise gErrhandler.LastErrNo, "PropGet_REPAIR_REQ_ID", gErrhandler.LastErrMsg
End Property

Public Property Get ORG_ID() As Variant
On Error GoTo ErrHandle

   ORG_ID = mORG_ID

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_ORG_ID")
   err.Raise gErrhandler.LastErrNo, "PropGet_ORG_ID", gErrhandler.LastErrMsg
End Property

Public Property Let ORG_ID(ID As Variant)
   mORG_ID = ID
End Property

Public Property Get DOC_NO() As String
On Error GoTo ErrHandle

   DOC_NO = mDOC_NO

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_DOC_NO")
   err.Raise gErrhandler.LastErrNo, "PropGet_DOC_NO", gErrhandler.LastErrMsg
End Property

Public Property Get doc_date() As Variant
On Error GoTo ErrHandle

   doc_date = mDOC_DATE
   
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_DOC_DATE")
   err.Raise gErrhandler.LastErrNo, "PropGet_DOC_DATE", gErrhandler.LastErrMsg
End Property

Public Property Get DOH_ID() As Variant
On Error GoTo ErrHandle

   DOH_ID = mDOH_ID

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_DOH_ID")
   err.Raise gErrhandler.LastErrNo, "PropGet_DOH_ID", gErrhandler.LastErrMsg
End Property

Public Property Get DOH_NO() As Variant
On Error GoTo ErrHandle

   DOH_NO = mDOH_NO

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_DOH_NO")
   err.Raise gErrhandler.LastErrNo, "PropGet_DOH_NO", gErrhandler.LastErrMsg
End Property

Public Property Get EQUIP_NAME() As Variant
On Error GoTo ErrHandle

   EQUIP_NAME = mEQUIP_NAME

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_EQUIP_NAME")
   err.Raise gErrhandler.LastErrNo, "PropGet_EQUIP_NAME", gErrhandler.LastErrMsg
End Property

Public Property Get CREATE_USER() As Variant
On Error GoTo ErrHandle

   CREATE_USER = mCREATE_USER

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_CREATE_USER")
   err.Raise gErrhandler.LastErrNo, "PropGet_CREATE_USER", gErrhandler.LastErrMsg
End Property


Public Property Get CREATE_DATETIME() As Variant
On Error GoTo ErrHandle

   CREATE_DATETIME = mCREATE_DATETIME

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_CREATE_DATETIME")
   err.Raise gErrhandler.LastErrNo, "PropGet_CREATE_DATETIME", gErrhandler.LastErrMsg
End Property

Public Property Get UPDATE_USER() As Variant
On Error GoTo ErrHandle

   UPDATE_USER = mUPDATE_USER

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_UPDATE_USER")
   err.Raise gErrhandler.LastErrNo, "PropGet_UPDATE_USER", gErrhandler.LastErrMsg
End Property

Public Property Get UPDATE_DATETIME() As Variant
On Error GoTo ErrHandle

   UPDATE_DATETIME = mUPDATE_DATETIME

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_UPDATE_DATETIME")
   err.Raise gErrhandler.LastErrNo, "PropGet_UPDATE_DATETIME", gErrhandler.LastErrMsg
End Property

Public Property Get EQ_MAKE_CODE() As Variant
On Error GoTo ErrHandle

   EQ_MAKE_CODE = mEQ_MAKE_CODE

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_EQ_MAKE_CODE")
   err.Raise gErrhandler.LastErrNo, "PropGet_EQ_MAKE_CODE", gErrhandler.LastErrMsg
End Property

Public Property Get EQ_MAKE_NAME() As Variant
On Error GoTo ErrHandle

   EQ_MAKE_NAME = mEQ_MAKE_NAME

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_EQ_MAKE_NAME")
   err.Raise gErrhandler.LastErrNo, "PropGet_EQ_MAKE_NAME", gErrhandler.LastErrMsg
End Property

Public Property Get EQ_MODEL_CODE() As Variant
On Error GoTo ErrHandle

   EQ_MODEL_CODE = mEQ_MODEL_CODE

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_EQ_MODEL_CODE")
   err.Raise gErrhandler.LastErrNo, "PropGet_EQ_MODEL_CODE", gErrhandler.LastErrMsg
End Property

Public Property Get EQ_MODEL_NAME() As Variant
On Error GoTo ErrHandle

   EQ_MODEL_NAME = mEQ_MODEL_NAME

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_EQ_MODEL_NAME")
   err.Raise gErrhandler.LastErrNo, "PropGet_EQ_MODEL_NAME", gErrhandler.LastErrMsg
End Property

Public Property Get SP_ID() As Variant
On Error GoTo ErrHandle

   SP_ID = mSP_ID

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_SP_ID")
   err.Raise gErrhandler.LastErrNo, "PropGet_SP_ID", gErrhandler.LastErrMsg
End Property

Public Property Get SP_DESC() As Variant
On Error GoTo ErrHandle

   SP_DESC = mSP_DESC

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_SP_DESC")
   err.Raise gErrhandler.LastErrNo, "PropGet_SP_DESC", gErrhandler.LastErrMsg
End Property

Public Property Get REPAIR_REQ_DOC_STATUS() As Variant
On Error GoTo ErrHandle

   REPAIR_REQ_DOC_STATUS = mREPAIR_REQ_DOC_STATUS

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_REPAIR_REQ_DOC_STATUS")
   err.Raise gErrhandler.LastErrNo, "PropGet_REPAIR_REQ_DOC_STATUS", gErrhandler.LastErrMsg
End Property

Public Property Let Doc_Status(ByVal pData As String)
On Error GoTo ErrHandle

   mStatus = pData
   
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_DOC_STATUS")
   err.Raise gErrhandler.LastErrNo, "PropLet_DOC_STATUS", gErrhandler.LastErrMsg
End Property

Public Property Let RepairReqType(rType As String)
   mRepairReqType = rType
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

Private Sub cmdAdd_Click()
Me.Hide
Unload Me
End Sub

Private Sub cmdClear_Click()
On Error GoTo ErrHandle

   Call ClearField
   Call ClearGrid
   cmdSelect.enabled = False
   
   Me.enabled = True
   If txtF601.enabled And txtF601.Visible Then
      txtF601.SetFocus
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
   cmdSelect.enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Sub cmdClose_Click()
On Error GoTo ErrHandle

   mblnCmdOK = False
   mORG_ID = ""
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

Private Sub cmdDateFrom_Click()
On Error GoTo ErrHandle

   Call ClickCalendar(mskDateFrom)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDateFrom_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDateTo_Click()
On Error GoTo ErrHandle

   Call ClickCalendar(mskDateTo)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDateTo_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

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

   frmEMSS_301.gFromSrh = True
   frmEMSS_301.show vbModal
   If frmEMSS_301.gConfirm Then
      mDOH_ID = frmEMSS_301.gDOH_ID
      mskMachineID.Text = frmEMSS_301.gDOH_NO
   Else
      mDOH_ID = ""
   End If
   Unload frmEMSS_301

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectDOH")
   err.Raise gErrhandler.LastErrNo, "SelectDOH", gErrhandler.LastErrMsg
End Function

Private Sub cmdSearch_Click()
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
      cmdSelect.enabled = False
      mCArray.Clear
      mCGridEx.Rebind
      txtF601.SetFocus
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
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearch_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
Dim obj As control
Dim sTemp  As String

   ValidateData = False

   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         If Len(Trim$(obj.Text)) > 0 Then
            ValidateData = True
         End If
      End If
   Next
   
   If mskDateFrom.Text = gConstMskDate And mskDateTo.Text <> gConstMskDate Then
      ValidateData = False
      MsgBox GetMsg(Missing_Data, "วันที่ให้บริการจาก"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.enabled = True
      If mskDateFrom.enabled And mskDateFrom.Visible Then
         mskDateFrom.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(mskDateFrom.Text) <> gConstMskDate Then
      If Not Validate_Date(mskDateFrom.Text, True, , "วันที่ให้บริการจาก", , False) Then
         ValidateData = False
         Me.enabled = True
         If mskDateFrom.enabled And mskDateFrom.Visible Then
            mskDateFrom.SetFocus
         End If
         GoTo BEFORE_EXIT
      Else
         ValidateData = True
      End If
   End If
   
   If Trim$(mskDateTo.Text) <> gConstMskDate Then
      If Not Validate_Date(mskDateTo.Text, True, , "ถึงวันที่", , False) Then
         ValidateData = False
         Me.enabled = True
         If mskDateTo.enabled And mskDateTo.Visible Then
            mskDateTo.SetFocus
         End If
         GoTo BEFORE_EXIT
      Else
         ValidateData = True
      End If
   End If
   
   If Not CheckDateFromTo(mskDateFrom.Text, mskDateTo.Text, "จากวันที่", "ถึงวันที่") Then
      ValidateData = False
      Me.enabled = True
      If mskDateFrom.enabled Then
         mskDateFrom.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If InStr(mskMachineID.Text, "_") = 0 Then
      ValidateData = True
   ElseIf Not Validate_MskMachine(mskMachineID, False, "หมายเลขเครื่องจักรกล") Then
      ValidateData = False
      Me.enabled = True
      If mskMachineID.enabled Then
         mskMachineID.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If ValidateData = False Then
      MsgBox GetMsg(Require_Condition), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      txtF601.SetFocus
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub cmdSelect_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If mCArray.ItemCount > 0 Then
      If Not FillData Then GoTo BEFORE_EXIT
      mblnCmdOK = True
      mORG_ID = ""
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

   mREPAIR_REQ_ID = mCArray.Data(grdData.RowIndex(grdData.row), CONST_REPAIR_REQ_ID)
   mDOC_NO = mCArray.Data(grdData.RowIndex(grdData.row), CONST_DOC_NO)
   mDOC_DATE = mCArray.Data(grdData.RowIndex(grdData.row), CONST_DOC_DATE)
   mDOH_NO = mCArray.Data(grdData.RowIndex(grdData.row), CONST_DOH_NO)
   mCREATE_USER = mCArray.Data(grdData.RowIndex(grdData.row), CONST_CREATE_USER)
   mCREATE_DATETIME = mCArray.Data(grdData.RowIndex(grdData.row), CONST_CREATE_DATETIME)
   mUPDATE_USER = mCArray.Data(grdData.RowIndex(grdData.row), CONST_UPDATE_USER)
   mUPDATE_DATETIME = mCArray.Data(grdData.RowIndex(grdData.row), CONST_UPDATE_DATETIME)
   mORG_ID = mCArray.Data(grdData.RowIndex(grdData.row), CONST_ORG_ID)
   mDOH_ID = mCArray.Data(grdData.RowIndex(grdData.row), CONST_DOH_ID)
   mEQUIP_NAME = mCArray.Data(grdData.RowIndex(grdData.row), CONST_EQUIP_NAME)
   mEQ_MAKE_CODE = mCArray.Data(grdData.RowIndex(grdData.row), CONST_EQ_MAKE_CODE)
   mEQ_MAKE_NAME = mCArray.Data(grdData.RowIndex(grdData.row), CONST_EQ_MAKE_NAME)
   mEQ_MODEL_CODE = mCArray.Data(grdData.RowIndex(grdData.row), CONST_EQ_MODEL_CODE)
   mEQ_MODEL_NAME = mCArray.Data(grdData.RowIndex(grdData.row), CONST_EQ_MODEL_NAME)
   mSP_ID = mCArray.Data(grdData.RowIndex(grdData.row), CONST_SP_ID)
   mSP_DESC = mCArray.Data(grdData.RowIndex(grdData.row), CONST_SP_DESC)
   mREPAIR_REQ_DOC_STATUS = mCArray.Data(grdData.RowIndex(grdData.row), CONST_REPAIR_REQ_DOC_STATUS)
   
FillData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillData")
   err.Raise gErrhandler.LastErrNo, "FillData", gErrhandler.LastErrMsg
End Function

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call InitForm_Style(Me, True, True, True)
   Call CenterForm(Me)
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   Call InitGrid
   If gCurrBudgetEquipType = gBudgetEquipType.Gov_Code Then
      mskMachineID.Mask = gConstMachineMask8
   ElseIf gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then
      mskMachineID.Mask = gConstMachineMask9
   End If
   
   mblnCmdOK = False
   Me.Caption = TITLE_NAME & space(1) & "[" & SCREEN_ID & "]"
   
   cmdDateFrom.Picture = LoadResPicture("CALENDAR", 0)
   cmdDateTo.Picture = LoadResPicture("CALENDAR", 0)
   cmdSelect.enabled = False
   Screen.MousePointer = vbDefault
   
   cboRepairType.Clear
   cboRepairType.AddItem "ทั้งหมด"
   cboRepairType.AddItem "การซ่อมทั่วไป"
   cboRepairType.AddItem "ซ่อมปรับปรุงสภาพ"
   cboRepairType.AddItem "การซ่อม Component"
   cboRepairType.listindex = 0
   
   Select Case mRepairReqType
      Case "R"
         cboRepairType.listindex = 1
         cboRepairType.enabled = False
      Case "O"
         cboRepairType.listindex = 2
         cboRepairType.enabled = False
      Case "C"
         cboRepairType.listindex = 3
         cboRepairType.enabled = False
         mStatus = "C"  'สำหรับหน้าส่ง component เข้าคลังพัสดุ
      Case Else
         cboRepairType.listindex = 0
         cboRepairType.enabled = True
   End Select
   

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

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ พ.6-01", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ พ.6-01", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "อนุมัติ", 1, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทการซ่อม", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้สร้าง", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่สร้าง", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้แก้ไข", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่แก้ไข", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)

   m_TotalWidth = 15

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 480)

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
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
   mskDateFrom.Text = gConstMskDate
   mskDateTo.Text = gConstMskDate
   grdData.ItemCount = 0

Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Function MySearchClick() As Boolean
On Error GoTo ErrHandle
   
   Dim lngSin As Long
   Dim lngSout As Long
   
   Dim i As Long
   Dim lngRowCount As Long
   Dim lngColCount As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String

   Dim strLike As String
   Dim pCode As Long
   Dim pMsg As String
   Dim pMsgThai As String
   Dim temp As String
   Dim blnOver As Boolean
   
   Dim pData() As String
   Dim aStart() As Long
   Dim aString() As String
   Dim aEof() As Boolean

   MySearchClick = False
   
   strServiceName = "E4_SrhRepairReq"
   
   mCArray.Clear
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If
   
   If mORG_ID <> "" Then
      temp = mORG_ID
   Else
      temp = gUser.ORG_ID
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", temp) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "DOC_NO", ReplaceStarWithPercent(Trim$(txtF601.Text), strLike)) Then
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(mskDateFrom.Text) <> gConstMskDate Then
      If Not SASDAddVar(gSASc, lngSin, "START_DOC_DATE", DateDMY2YMD(mskDateFrom.Text)) Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   
   If Trim$(mskDateTo.Text) <> gConstMskDate Then
      If Not SASDAddVar(gSASc, lngSin, "END_DOC_DATE", DateDMY2YMD(mskDateTo.Text)) Then
         GoTo BEFORE_EXIT
      End If
   Else
      If Trim$(mskDateFrom.Text) <> gConstMskDate Then
         If Not SASDAddVar(gSASc, lngSin, "END_DOC_DATE", DateDMY2YMD(mskDateFrom.Text)) Then
            GoTo BEFORE_EXIT
         End If
      End If
   End If
   
   If InStr(mskMachineID.Text, "_") = 0 Then
      If Not SASDAddVar(gSASc, lngSin, "DOH_NO", Replace$(Trim$(mskMachineID.Text), "-", "")) Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "DOC_NO_LIKE", strLike) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "DOC_STATUS", mStatus) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, lngSin, "REPAIR_REQ_TYPE", EncodeRepairReqType(cboRepairType.listindex)) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Get(gSASc, lngSout, pCode, pMsg, True) Then
      GoTo BEFORE_EXIT
   End If

   lngRowCount = val(gSASc.SASDGetValue(lngSout, "ROW_COUNT"))
   lngColCount = val(gSASc.SASDGetValue(lngSout, "COL_COUNT"))
   ReDim pData(CONST_COL_COUNT - 1) As String
   ReDim aStart(CONST_COL_COUNT - 1) As Long
   ReDim aString(CONST_COL_COUNT - 1) As String
   ReDim aEof(CONST_COL_COUNT - 1) As Boolean
   
   For i = 0 To CONST_COL_COUNT - 1
      aStart(i) = 1
   Next i
   
   aString(CONST_REPAIR_REQ_ID) = SASDGetValue(gSASc, lngSout, "REPAIR_REQ_ID")
   aString(CONST_DOC_DATE) = SASDGetValue(gSASc, lngSout, "DOC_DATE")
   aString(CONST_DOC_NO) = SASDGetValue(gSASc, lngSout, "DOC_NO")
   aString(CONST_DOH_NO) = SASDGetValue(gSASc, lngSout, "DOH_NO")
   aString(CONST_CREATE_USER) = SASDGetValue(gSASc, lngSout, "CREATE_USER")
   aString(CONST_CREATE_DATETIME) = SASDGetValue(gSASc, lngSout, "CREATE_DATETIME")
   aString(CONST_UPDATE_USER) = SASDGetValue(gSASc, lngSout, "UPDATE_USER")
   aString(CONST_UPDATE_DATETIME) = SASDGetValue(gSASc, lngSout, "UPDATE_DATETIME")
   aString(CONST_ORG_ID) = SASDGetValue(gSASc, lngSout, "ORG_ID")
   aString(CONST_DOH_ID) = SASDGetValue(gSASc, lngSout, "DOH_ID")
   aString(CONST_REPAIR_REQ_TYPE) = SASDGetValue(gSASc, lngSout, "REPAIR_REQ_TYPE")
   aString(CONST_EQUIP_NAME) = SASDGetValue(gSASc, lngSout, "EQUIP_NAME")
   aString(CONST_EQ_MAKE_CODE) = SASDGetValue(gSASc, lngSout, "EQ_MAKE_CODE")
   aString(CONST_EQ_MAKE_NAME) = SASDGetValue(gSASc, lngSout, "EQ_MAKE_NAME")
   aString(CONST_EQ_MODEL_CODE) = SASDGetValue(gSASc, lngSout, "EQ_MODEL_CODE")
   aString(CONST_EQ_MODEL_NAME) = SASDGetValue(gSASc, lngSout, "EQ_MODEL_NAME")
   aString(CONST_SP_ID) = SASDGetValue(gSASc, lngSout, "SP_ID")
   aString(CONST_SP_DESC) = SASDGetValue(gSASc, lngSout, "SP_DESC")
   aString(CONST_REPAIR_REQ_DOC_STATUS) = SASDGetValue(gSASc, lngSout, "REPAIR_REQ_DOC_STATUS")
   aString(CONST_FLAG_APPROVE) = SASDGetValue(gSASc, lngSout, "FLAG_APPROVE")
   
   For i = 0 To lngRowCount - 1
   
      pData(CONST_REPAIR_REQ_ID) = GetParam(aString(CONST_REPAIR_REQ_ID), aStart(CONST_REPAIR_REQ_ID), aEof(CONST_REPAIR_REQ_ID))
      pData(CONST_DOC_DATE) = GetParam(aString(CONST_DOC_DATE), aStart(CONST_DOC_DATE), aEof(CONST_DOC_DATE))
      pData(CONST_DOC_NO) = GetParam(aString(CONST_DOC_NO), aStart(CONST_DOC_NO), aEof(CONST_DOC_NO))
      pData(CONST_DOH_NO) = GetParam(aString(CONST_DOH_NO), aStart(CONST_DOH_NO), aEof(CONST_DOH_NO))
      pData(CONST_CREATE_USER) = GetParam(aString(CONST_CREATE_USER), aStart(CONST_CREATE_USER), aEof(CONST_CREATE_USER))
      pData(CONST_CREATE_DATETIME) = GetParam(aString(CONST_CREATE_DATETIME), aStart(CONST_CREATE_DATETIME), aEof(CONST_CREATE_DATETIME))
      pData(CONST_UPDATE_USER) = GetParam(aString(CONST_UPDATE_USER), aStart(CONST_UPDATE_USER), aEof(CONST_UPDATE_USER))
      pData(CONST_UPDATE_DATETIME) = GetParam(aString(CONST_UPDATE_DATETIME), aStart(CONST_UPDATE_DATETIME), aEof(CONST_UPDATE_DATETIME))
      pData(CONST_ORG_ID) = GetParam(aString(CONST_ORG_ID), aStart(CONST_ORG_ID), aEof(CONST_ORG_ID))
      pData(CONST_DOH_ID) = GetParam(aString(CONST_DOH_ID), aStart(CONST_DOH_ID), aEof(CONST_DOH_ID))
      pData(CONST_REPAIR_REQ_TYPE) = DecodeRepairReqType(GetParam(aString(CONST_REPAIR_REQ_TYPE), aStart(CONST_REPAIR_REQ_TYPE), aEof(CONST_REPAIR_REQ_TYPE)))
      pData(CONST_EQUIP_NAME) = GetParam(aString(CONST_EQUIP_NAME), aStart(CONST_EQUIP_NAME), aEof(CONST_EQUIP_NAME))
      pData(CONST_EQ_MAKE_CODE) = GetParam(aString(CONST_EQ_MAKE_CODE), aStart(CONST_EQ_MAKE_CODE), aEof(CONST_EQ_MAKE_CODE))
      pData(CONST_EQ_MAKE_NAME) = GetParam(aString(CONST_EQ_MAKE_NAME), aStart(CONST_EQ_MAKE_NAME), aEof(CONST_EQ_MAKE_NAME))
      pData(CONST_EQ_MODEL_CODE) = GetParam(aString(CONST_EQ_MODEL_CODE), aStart(CONST_EQ_MODEL_CODE), aEof(CONST_EQ_MODEL_CODE))
      pData(CONST_EQ_MODEL_NAME) = GetParam(aString(CONST_EQ_MODEL_NAME), aStart(CONST_EQ_MODEL_NAME), aEof(CONST_EQ_MODEL_NAME))
      pData(CONST_SP_ID) = GetParam(aString(CONST_SP_ID), aStart(CONST_SP_ID), aEof(CONST_SP_ID))
      pData(CONST_SP_DESC) = GetParam(aString(CONST_SP_DESC), aStart(CONST_SP_DESC), aEof(CONST_SP_DESC))
      
      temp = GetParam(aString(CONST_REPAIR_REQ_DOC_STATUS), aStart(CONST_REPAIR_REQ_DOC_STATUS), aEof(CONST_REPAIR_REQ_DOC_STATUS))
      Select Case temp
      Case gReqStatus.Approve
         pData(CONST_REPAIR_REQ_DOC_STATUS) = CONST_APPROVE
      Case gReqStatus.Open
         pData(CONST_REPAIR_REQ_DOC_STATUS) = CONST_OPEN
      Case gReqStatus.Close
         pData(CONST_REPAIR_REQ_DOC_STATUS) = CONST_CLOSE
      End Select
      
      temp = GetParam(aString(CONST_FLAG_APPROVE), aStart(CONST_FLAG_APPROVE), aEof(CONST_FLAG_APPROVE))
      Select Case temp
      Case gOrgStatus.Status_Y_Code
         pData(CONST_FLAG_APPROVE) = CONST_APPROVE
      Case gOrgStatus.Status_N_Code
         pData(CONST_FLAG_APPROVE) = ""
      End Select
      
      If pData(CONST_DOC_DATE) <> "" Then
         pData(CONST_DOC_DATE) = ThaiDate(pData(CONST_DOC_DATE))
      End If

      If pData(CONST_CREATE_DATETIME) <> "" Then
         pData(CONST_CREATE_DATETIME) = ThaiDate(pData(CONST_CREATE_DATETIME))
      End If
      
       If pData(CONST_UPDATE_DATETIME) <> "" Then
         pData(CONST_UPDATE_DATETIME) = ThaiDate(pData(CONST_UPDATE_DATETIME))
      End If
      
      If pData(CONST_DOH_NO) <> "" Then
         pData(CONST_DOH_NO) = Format_Machine(pData(CONST_DOH_NO))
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

Private Function EncodeRepairReqType(index As Integer) As String
On Error GoTo ErrHandle

   Select Case index
      Case 1 'ซ่อมทั่วไป
         EncodeRepairReqType = "R"
      Case 2 'ซ่อมปรับปรุงสภาพ
         EncodeRepairReqType = "O"
      Case 3 'ซ่อม Component
         EncodeRepairReqType = "C"
      Case Else
         EncodeRepairReqType = ""
   End Select

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EncodeRepairReqType")
   err.Raise gErrhandler.LastErrNo, "EncodeRepairReqType", gErrhandler.LastErrMsg
End Function

Private Function DecodeRepairReqType(rType As String)
On Error GoTo ErrHandle
   
   Select Case rType
      Case "R"
         DecodeRepairReqType = "การซ่อมทั่วไป"
      Case "O"
         DecodeRepairReqType = "ซ่อมปรับปรุงสภาพ"
      Case "C"
         DecodeRepairReqType = "การซ่อม Component"
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeRepairReqType")
   err.Raise gErrhandler.LastErrNo, "DecodeRepairReqType", gErrhandler.LastErrMsg
End Function

Private Sub grdData_DblClick()
On Error GoTo ErrHandle

   If mCArray.ItemCount > 0 Then
      If Not FillData Then GoTo BEFORE_EXIT
      mblnCmdOK = True
      Me.Hide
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

Private Sub mskDateFrom_Change()
On Error GoTo ErrHandle

   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDateFrom_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDateFrom_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskDateFrom)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDateFrom_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDateTo_Change()
On Error GoTo ErrHandle

   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDateTo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDateTo_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskDateTo)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDateTo_GotFocus")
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

Private Sub txtF601_Change()
On Error GoTo ErrHandle

   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtF601_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtF601_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtF601)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtF601_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
