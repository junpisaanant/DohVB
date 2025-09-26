VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS259_2 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Form1"
   ClientHeight    =   1485
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   6135
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1485
   ScaleWidth      =   6135
   StartUpPosition =   1  'CenterOwner
   Begin VB.OptionButton rdb2 
      BackColor       =   &H00FFFFFF&
      Caption         =   "นอกเงินทุนหมุนเวียน"
      Height          =   375
      Left            =   3240
      TabIndex        =   2
      Top             =   1710
      Width           =   1935
   End
   Begin VB.OptionButton rdb1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "งานเงินทุนหมุนเวียน"
      Height          =   375
      Left            =   1200
      TabIndex        =   1
      Top             =   1710
      Width           =   1815
   End
   Begin MSMask.MaskEdBox mskDohNo 
      Height          =   375
      Left            =   1920
      TabIndex        =   3
      Top             =   540
      Width           =   2415
      _ExtentX        =   4260
      _ExtentY        =   661
      _Version        =   393216
      Appearance      =   0
      PromptChar      =   "_"
   End
   Begin VB.CommandButton cmdDoh 
      Caption         =   "..."
      Height          =   330
      Left            =   4380
      TabIndex        =   4
      TabStop         =   0   'False
      Top             =   570
      Width           =   375
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "ตกลง"
      Height          =   375
      Left            =   1680
      TabIndex        =   5
      Top             =   990
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   3120
      TabIndex        =   6
      Top             =   990
      Width           =   1335
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackColor       =   &H80000014&
      Caption         =   "อัตราค่าเช่ากรมทางหลวง"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   2160
      TabIndex        =   7
      Top             =   240
      Width           =   1905
   End
   Begin VB.Label lblDohNo 
      Alignment       =   1  'Right Justify
      BackColor       =   &H80000014&
      Caption         =   "หมายเลขเครื่องจักรกล"
      ForeColor       =   &H00FF0000&
      Height          =   255
      Left            =   120
      TabIndex        =   0
      Top             =   540
      Width           =   1635
   End
End
Attribute VB_Name = "frmEMSS259_2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS259_2"
Private Const SCREEN_ID = "EMSS259_2"
Private Const TITLE_NAME = "เพิ่มอัตราค่าเช่า"
Private mOk As Boolean

Private ValidateEqTypeCodeFlag As Boolean
Private mDohId As String
Private mDohNo As String
Private mEqTypeName As String
Private mBudgetEquipType As String
Private mRateDohFlag As String

Private Const CONST_RATE_DOH_FLAH_I = "I"
Private Const CONST_RATE_DOH_FLAH_O = "O"

Private mIsInside As Boolean
Public Property Get OK() As Boolean
   OK = mOk
End Property

Public Property Get EQ_TYPE_NAME() As String
   EQ_TYPE_NAME = mEqTypeName
End Property
Public Property Get IsInSide() As Boolean
   IsInSide = mIsInside
End Property

Public Property Get gDOH_ID() As String
   gDOH_ID = mDohId
End Property

Public Property Get gDOH_NO() As String
   gDOH_NO = mDohNo
End Property

Public Property Let gRATE_DOH_FLAG(ByVal mVal As String)
   mRateDohFlag = mVal
End Property

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle

   mDohId = ""
   mDohNo = ""

   Unload Me
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub cmdDoh_Click()
On Error GoTo ErrHandle
Dim frm As frmEMSS297
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frm = New frmEMSS297

   If rdb1.value Then
      frm.gBUDGET_EQUIP_TYPE = gBudgetEquipType.NonGov_Code
   Else
      frm.gBUDGET_EQUIP_TYPE = gBudgetEquipType.Gov_Code
   End If

   Load frm
   If Not frm.LoadFormCancel Then
      frm.Show vbModal
      If Not frm.SelectCancel Then
         mDohId = frm.DOH_ID
         mDohNo = frm.DOH_NO
         mEqTypeName = frm.EQ_TYPE_NAME
         If Len(mDohNo) = 12 Then
            mskDohNo.Mask = gConstMachineMask9
            mBudgetEquipType = gBudgetType.NonGov_Code
            rdb1.value = True
            rdb2.value = False
         Else
            mskDohNo.Mask = gConstMachineMask8
            mBudgetEquipType = gBudgetType.Gov_Code
            rdb1.value = False
            rdb2.value = True
         End If
         
         mskDohNo.Text = mDohNo
         cmdOK.Enabled = True
         
      End If
   End If
   mLock.UnlockUI: If mskDohNo.Enabled Then mskDohNo.SetFocus
   Unload frm

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEqType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOk_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If mDohId <> "" Then
      mIsInside = False
      Unload Me
   Else
      ValidateAll
   End If
   
BEFORE_EXIT:
   'If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOK_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call InitForm_Style(Me)
   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
   mOk = False
   mIsInside = True
   cmdOK.Enabled = False
   
   rdb1.value = True
   rdb2.value = False
   mBudgetEquipType = gBudgetEquipType.NonGov_Code
   mskDohNo.MaxLength = 9
   mskDohNo.Mask = gConstMachineMask9
   Label3.Caption = "อัตราค่าเช่ากรมทางหลวง"

   rdb1.Visible = False
   rdb2.Visible = False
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

Private Sub ValidateAll()
On Error GoTo ErrHandle
Dim sEngName As String

   ValidateEqTypeCodeFlag = False
   
   If mDohId = "" Then
      mLock.UnlockUI: If mskDohNo.Enabled Then mskDohNo.SetFocus
      GoTo BEFORE_EXIT
   End If


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateAll")
   Err.Raise gErrhandler.LastErrNo, "ValidateAll", gErrhandler.LastErrMsg

End Sub

Private Sub mskDohNo_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   mDohId = ""
   cmdOK.Enabled = False
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskDohNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDohNo_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
         
   If KeyCode <> 13 Then GoTo BEFORE_EXIT
   
   cmdOK.Enabled = False

   If Trim$(mskDohNo.Text) = ClearMskEd(mskDohNo) Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblDohNo.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If mskDohNo.Enabled Then mskDohNo.SetFocus
      GoTo BEFORE_EXIT
   End If

   mDohId = ""
   
   If Not GetEquipForDohIDOnly Then
      mLock.UnlockUI: If mskDohNo.Enabled Then mskDohNo.SetFocus
      GoTo BEFORE_EXIT
   End If

   cmdOK.Enabled = True
   

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskDohNo_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Function GetEquipForDohIDOnly() As Boolean
On Error GoTo ErrHandle
   Dim pDohID As String
   Dim pDohNo As String

   GetEquipForDohIDOnly = False
   pDohNo = mskDohNo.Text
   
   
   If Not LoadDataE2_MskDoh_id(mskDohNo, "3", lblDohNo.Caption, mDohId) Then
      mLock.UnlockUI: If mskDohNo.Enabled Then mskDohNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   'If Not GetDOH(pDohNo, mBudgetEquipType, mDohId) Then GoTo BEFORE_EXIT

GetEquipForDohIDOnly = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetEquipForDohIDOnly")
   Err.Raise gErrhandler.LastErrNo, "GetEquipForDohIDOnly", gErrhandler.LastErrMsg
End Function

Private Sub rdb1_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If rdb1.value Then
      mskDohNo.MaxLength = 9
      mskDohNo.Mask = gConstMachineMask9
      mBudgetEquipType = gBudgetType.NonGov_Code
      rdb2.value = False
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   mskDohNo.SetFocus
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "rdb1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub rdb2_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If rdb2.value Then
      mskDohNo.MaxLength = 8
      mskDohNo.Mask = gConstMachineMask8
      mBudgetEquipType = gBudgetType.Gov_Code
      rdb1.value = False
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   mskDohNo.SetFocus
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "rdb2_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
