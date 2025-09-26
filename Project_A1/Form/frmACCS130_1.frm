VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS130_1 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "รายละเอียดวงเงินงบประมาณ [ACCS130_1]"
   ClientHeight    =   7545
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   8880
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7530.206
   ScaleMode       =   0  'User
   ScaleWidth      =   8880
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdEstimate 
      Caption         =   "ประมาณการรายจ่าย"
      Height          =   401
      Left            =   1500
      TabIndex        =   11
      Top             =   7065
      Width           =   1605
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   401
      Left            =   7580
      TabIndex        =   12
      Top             =   7065
      Width           =   1300
   End
   Begin VB.CommandButton cmdOk 
      Caption         =   "ตกลง"
      Height          =   401
      Left            =   60
      TabIndex        =   10
      Top             =   7065
      Width           =   1300
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   7080
      Left            =   30
      TabIndex        =   1
      Top             =   -60
      Width           =   8850
      Begin VB.CommandButton cmdSave 
         Caption         =   "บันทึกรายการ"
         Height          =   285
         Left            =   5790
         TabIndex        =   15
         Top             =   135
         Visible         =   0   'False
         Width           =   1335
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ยกเลิกรายการ"
         Height          =   285
         Left            =   7200
         TabIndex        =   16
         Top             =   135
         Visible         =   0   'False
         Width           =   1335
      End
      Begin EMS.SmartTextBox txtExpenseMny 
         Height          =   315
         Left            =   1420
         TabIndex        =   8
         Top             =   6660
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   2
         MaxValue        =   9999999999999.99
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
      Begin VB.CommandButton cmdEdit 
         Caption         =   "แก้ไขรายการ"
         Height          =   360
         Left            =   3010
         TabIndex        =   9
         Top             =   6630
         Width           =   1530
      End
      Begin VB.CommandButton cmdDelete 
         Caption         =   "ลบรายการ"
         Height          =   285
         Left            =   5805
         TabIndex        =   14
         Top             =   435
         Visible         =   0   'False
         Width           =   1335
      End
      Begin VB.CommandButton cmdAdd 
         Caption         =   "เพิ่มรายการ"
         Height          =   285
         Left            =   7230
         TabIndex        =   13
         Top             =   390
         Visible         =   0   'False
         Width           =   1335
      End
      Begin EMS.SmartTextBox txtSum_I 
         Height          =   315
         Left            =   7000
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   5550
         Width           =   1500
         _ExtentX        =   2646
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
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
      Begin EMS.SmartTextBox txtSum_O 
         Height          =   315
         Left            =   4475
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   5550
         Width           =   1500
         _ExtentX        =   2646
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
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
      Begin EMS.SmartTextBox txtSum_P 
         Height          =   315
         Left            =   1420
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   5550
         Width           =   1500
         _ExtentX        =   2646
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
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
         Height          =   4860
         Left            =   270
         TabIndex        =   2
         Top             =   600
         Width           =   8265
         _ExtentX        =   14579
         _ExtentY        =   8573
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
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmACCS130_1.frx":0000
         FormatStyle(2)  =   "frmACCS130_1.frx":015C
         FormatStyle(3)  =   "frmACCS130_1.frx":020C
         FormatStyle(4)  =   "frmACCS130_1.frx":02C0
         FormatStyle(5)  =   "frmACCS130_1.frx":0398
         FormatStyle(6)  =   "frmACCS130_1.frx":0450
         FormatStyle(7)  =   "frmACCS130_1.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS130_1.frx":0550
      End
      Begin EMS.SmartTextBox txtExpenseName 
         Height          =   315
         Left            =   1425
         TabIndex        =   7
         TabStop         =   0   'False
         Top             =   6270
         Width           =   5505
         _ExtentX        =   9710
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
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
      Begin EMS.ComboSelect cboExpenseGroup 
         Height          =   315
         Left            =   810
         TabIndex        =   22
         Top             =   180
         Visible         =   0   'False
         Width           =   2295
         _ExtentX        =   4048
         _ExtentY        =   556
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin EMS.SmartTextBox txtSum_E 
         Height          =   315
         Left            =   4475
         TabIndex        =   6
         TabStop         =   0   'False
         Top             =   5910
         Width           =   1500
         _ExtentX        =   2646
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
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
      Begin EMS.SmartTextBox txtSum_H 
         Height          =   315
         Left            =   1420
         TabIndex        =   24
         TabStop         =   0   'False
         Top             =   5910
         Width           =   1500
         _ExtentX        =   2646
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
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
      Begin VB.Label lblOthINV 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "รวมงบลงทุน"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   460
         TabIndex        =   25
         Top             =   5970
         Width           =   855
      End
      Begin VB.Label lblOth 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "รวมงบรายจ่ายอื่น"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3170
         TabIndex        =   23
         Top             =   5970
         Width           =   1215
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "รายการค่าใช้จ่าย"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   130
         TabIndex        =   21
         Top             =   6330
         Width           =   1185
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "จำนวนเงิน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   550
         TabIndex        =   20
         Top             =   6720
         Width           =   765
      End
      Begin VB.Label lblPer 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "รวมงบบุคลากร"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   295
         TabIndex        =   19
         Top             =   5610
         Width           =   1035
      End
      Begin VB.Label lblOpr 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "รวมงบดำเนินงาน"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3140
         TabIndex        =   18
         Top             =   5610
         Width           =   1230
      End
      Begin VB.Label lblInv 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "รวมงบลงทุน"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   6080
         TabIndex        =   17
         Top             =   5610
         Width           =   855
      End
      Begin VB.Label Label3 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ปีงบประมาณ"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   3750
         TabIndex        =   0
         Top             =   210
         Width           =   1155
      End
   End
End
Attribute VB_Name = "frmACCS130_1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mLock As clsLockUI

Private Const MODULE_NAME = "frmACCS130_1"
Private Const SCREEN_ID = "ACCS130_1"
Private Const TITLE_NAME = "รายละเอียดวงเงินงบประมาณ"
Private Const ESTIMATE_DESC = "จำนวนเงิน (ประมาณการ)"
Private Const APPROVE_DESC = "จำนวนเงิน (อนุมัติ)"

Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Private mCExpCbo As clsExpense

Private mYear As String
Private mReceiveNo As String
Private mReceiveName As String

Private mMode As Enum_ScrMode
Private mActiveMode As Enum_ScrMode

Private Flag_cboExpenseGroup_Focus As Boolean

Private mRefreshData As Boolean

Private EnabledButton As Boolean
Private gEstimate_id As String

Dim mSum_p As Double
Dim mSum_o As Double
Dim mSum_i As Double
Dim mSum_h As Double
Dim mSum_e As Double


 Public Enum COL
    C_BUDGET_TYPE_NAME = 0
    C_EXP_NAME
    C_ESTIMATE_AMT
    C_BUDGET_AMT
    C_BUDGET_TYPE
    C_EXP_ID
    C_ESTIMATE_ID
    C_COUNT
End Enum

Public Property Get COL_BUDGET_TYPE_NAME() As Integer
    COL_BUDGET_TYPE_NAME = COL.C_BUDGET_TYPE_NAME
End Property

Public Property Get COL_ESTIMATE_AMT() As Integer
    COL_ESTIMATE_AMT = COL.C_ESTIMATE_AMT
End Property

Public Property Get COL_BUDGET_AMT() As Integer
    COL_BUDGET_AMT = COL.C_BUDGET_AMT
End Property

Public Property Get COL_BUDGET_TYPE() As Integer
    COL_BUDGET_TYPE = COL.C_BUDGET_TYPE
End Property

Public Property Get COL_EXP_ID() As Integer
    COL_EXP_ID = COL.C_EXP_ID
End Property

Public Property Get COL_EXP_NAME() As Integer
    COL_EXP_NAME = COL.C_EXP_NAME
End Property

Public Property Get COL_ESTIMATE_ID() As Integer
    COL_ESTIMATE_ID = COL.C_ESTIMATE_ID
End Property

Public Property Get COL_COUNT() As Integer
    COL_COUNT = COL.C_COUNT
End Property

Public Property Let P_ESTIMATE_ID(sEstimateID As String)
   gEstimate_id = sEstimateID
End Property

Public Property Let P_YEAR(sYear As String)
   mYear = sYear
End Property
Public Property Let P_RECEIVE_NO(sReceiveNo As String)
   mReceiveNo = sReceiveNo
End Property
Public Property Let P_RECEIVE_Name(sReceiveName As String)
   mReceiveName = sReceiveName
End Property
Public Property Let P_Mode(smode As Enum_ScrMode)
   mMode = smode
End Property

Public Property Let ExpenseGroupData(pData As CgrdArray)
   Set mCArray = pData
End Property

Public Property Get ExpenseGroupData() As CgrdArray
   Set ExpenseGroupData = mCArray
End Property

Public Property Get RefreshNow() As Boolean
   RefreshNow = mRefreshData
End Property

Public Property Get EstimateId()
   EstimateId = gEstimate_id
End Property

Public Property Get SumP() As Double
   SumP = mSum_p
End Property

Public Property Get SumO() As Double
   SumO = mSum_o
End Property

Public Property Get SumI() As Double
   SumI = mSum_i
End Property

Public Property Get SumH() As Double
   SumH = mSum_h
End Property

Public Property Get SumE() As Double
   SumE = mSum_e
End Property

Public Function Get_mCArray(mCRx As CgrdArray) As Boolean
On Error GoTo ErrHandle

   Call CloneCGridArray(mCArray, mCRx)

Get_mCArray = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Get_mCArray")
   Err.Raise gErrhandler.LastErrNo, "Get_mCArray", gErrhandler.LastErrMsg
End Function

Public Function Set_mCArray(mCRx As CgrdArray) As Boolean
On Error GoTo ErrHandle

   Call CloneCGridArray(mCRx, mCArray)

Set_mCArray = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Set_mCArray")
   Err.Raise gErrhandler.LastErrNo, "Set_mCArray", gErrhandler.LastErrMsg
End Function

Private Sub cboExpenseGroup_Changed()
    If Flag_cboExpenseGroup_Focus = False Then Exit Sub
     txtExpenseMny.text = "0.00"
End Sub

Private Sub cboExpenseGroup_Click()
    If Flag_cboExpenseGroup_Focus = False Then Exit Sub
     txtExpenseMny.text = "0.00"
End Sub

Private Sub cboExpenseGroup_GotFocus()
        Flag_cboExpenseGroup_Focus = True
End Sub
Private Sub cboExpenseGroup_LostFocus()
        Flag_cboExpenseGroup_Focus = False
End Sub

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle

   mActiveMode = Add
   cmdAdd.Enabled = False
   cmdEdit.Visible = False
   cmdDelete.Visible = False
   cmdSave.Visible = True
   cmdCancel.Visible = True
   
    cboExpenseGroup.Enabled = True
    txtExpenseMny.Enabled = True
    cboExpenseGroup.text = ""
    txtExpenseMny.text = ""
    cboExpenseGroup.SetFocus
    grdData.Enabled = False
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle

   If grdData.Rowcount = 0 Then
    cboExpenseGroup.text = ""
    txtExpenseMny.text = "0.00"
Else
   grdData_SelectionChange
End If

    mActiveMode = Ready

    If grdData.Rowcount > 0 Then
        cmdAdd.Enabled = EnabledButton
        cmdEdit.Enabled = EnabledButton
        cmdDelete.Enabled = EnabledButton
    Else
        cmdAdd.Enabled = EnabledButton
        cmdEdit.Enabled = False
        cmdDelete.Enabled = False
    End If

    cmdAdd.Visible = True
    cmdEdit.Visible = True
    cmdDelete.Visible = True

   cmdSave.Visible = False
   cmdCancel.Visible = False

    cboExpenseGroup.Enabled = False
    txtExpenseMny.Enabled = False
    grdData.Enabled = True
        
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
    If grdData.row < 0 Then GoTo BEFORE_EXIT
    If mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT
       
   mCArray.Remove (grdData.row)
   mRefreshData = True
   mCGridEX.Rebind
   SumTotal
   If mCArray.ItemCount = 0 Then
        cboExpenseGroup.text = ""
       txtExpenseMny.text = ""
   End If
   
    If grdData.Rowcount > 0 Then
        cmdAdd.Enabled = EnabledButton
        cmdEdit.Enabled = EnabledButton
        cmdDelete.Enabled = EnabledButton
    Else
        cmdAdd.Enabled = EnabledButton
        cmdEdit.Enabled = False
        cmdDelete.Enabled = False
    End If
   
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboSort_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEdit_Click()
Dim tmpGridRow As Integer
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not ValidateDetail Then GoTo BEFORE_EXIT
      mMode = edit
      tmpGridRow = grdData.row
      mCArray(grdData.row, COL.C_BUDGET_AMT) = Format_Money(txtExpenseMny.text)
      mCGridEX.Rebind
      grdData.row = tmpGridRow
      txtExpenseMny.Enabled = True
      txtExpenseMny.SetFocus
      Call SumTotal
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEditDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Sub cmdEstimate_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim frm As frmACCS134s
   Dim sOrgCode As String
   
   Set frm = New frmACCS134s
   frm.L_BUDGET_YEAR = mYear
   frm.Show vbModal

   If Not frm.SelectCancel Then
      gEstimate_id = frm.P_ESTIMATE_ID
     If Not LoadGetEstimate() Then GoTo BEFORE_EXIT
      Call SumTotal
      cmdEdit.Enabled = True
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEstimate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
   mRefreshData = False
   
   Unload Me
End Sub

Private Sub cmdOk_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not grdData.row > 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, "รายละเอียดวงเงินงบประมาณ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT:
   End If
   
   mRefreshData = True
   Unload Me

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOK_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not ValidateData Then GoTo BEFORE_EXIT
   
   Call SaveData
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboSort_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
    On Error GoTo ErrHandle
    
    Set mLock = New clsLockUI
    Screen.MousePointer = vbDefault
    Set mCExpCbo = New clsExpense
    

    mRefreshData = False
    mActiveMode = Ready
      
   Call InitForm_Style(Me, True, True)
   Call initGrid
   Call SetTabIndex
   
   'txtExpenseMny.Enabled = False
   If mMode <> Add And mMode <> edit Then
      EnabledButton = False
   Else
      EnabledButton = True
   End If
   If mMode = Add And mReceiveNo > 0 Then cmdEstimate.Visible = True Else cmdEstimate.Visible = False
   Label3.Caption = "ปีงบประมาณ " + mYear + "  งบประมาณ " + mReceiveName
   
   If Not mCExpCbo.init("", IIf(mYear <> "", mYear, gUser.Default_Budget_Year), Exp_Group) Then GoTo BEFORE_EXIT
   Call mCExpCbo.LoadData_CboExpenseGroupName(cboExpenseGroup, False)
   
   If Not mCArray Is Nothing Then
      If mCArray.ItemCount > 0 Then
         mCGridEX.Rebind
         Call SumTotal
      End If
   Else
   End If
   
   cmdOk.Visible = EnabledButton
   If grdData.Rowcount > 0 Then
      cmdEdit.Enabled = EnabledButton
   Else
      cmdEdit.Enabled = False
   End If
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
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
   Set mCGridEX = New CGridEX

   
   If mCArray Is Nothing Then
      Set mCArray = New CgrdArray
      Call mCArray.init(COL.C_COUNT)
   End If
   

   Call Grid_Init_Default(grdData, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "งบ", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายการค่าใช้จ่าย", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, ESTIMATE_DESC, 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, APPROVE_DESC, 2, jgexAlignRight)
   m_TotalWidth = 9
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   Call mCGridEX.InitObject(grdData, mCArray, , False)
   
   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "initGrid")
   Err.Raise gErrhandler.LastErrNo, "initGrid", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()

   Dim Index As Integer
   
   Index = 0
'   txtYear.TabIndex = index
'   index = index + 1
'   grdData.TabIndex = index
'   index = index + 1
'   txtPer.TabIndex = index
'   index = index + 1
'   txtOpr.TabIndex = index
'   index = index + 1
'   txtInv.TabIndex = index
'   index = index + 1
'   mskDate(0).TabIndex = index
'   index = index + 1
'   cmdCalen(0).TabIndex = index
'   index = index + 1
'   txtDocNo.TabIndex = index
'   index = index + 1
'   mskDate(1).TabIndex = index
'   index = index + 1
'   cmdCalen(1).TabIndex = index
'   index = index + 1
'   cmdAdd.TabIndex = index
'   index = index + 1
'   cmdEdit.TabIndex = index
'   index = index + 1
'   cmdDelete.TabIndex = index
'   index = index + 1
'   cmdSearch.TabIndex = index
'   index = index + 1
'   cmdExit.TabIndex = index
'   index = index + 1
'   cmdSave.TabIndex = index
'   index = index + 1
'   cmdCancel.TabIndex = index

End Sub

Private Sub grdData_SelectionChange()
    On Error GoTo ErrHandle
            
   If Not grdData.row > 0 Then GoTo BEFORE_EXIT
   If Not mCArray.ItemCount > 0 Then GoTo BEFORE_EXIT
   
  
   txtExpenseName.text = mCArray(grdData.row, COL.C_EXP_NAME)
   txtExpenseMny.text = IIf(mCArray(grdData.row, COL.C_BUDGET_AMT) = "-", "0", mCArray(grdData.row, COL.C_BUDGET_AMT))
   txtExpenseMny.Enabled = EnabledButton
   txtExpenseMny.Locked = Not EnabledButton

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

ValidateData = False

   If cboExpenseGroup.text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ประเภทค่าใช้จ่าย"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      cboExpenseGroup.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If val(UnFormat_Number(txtExpenseMny.text)) = 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, "จำนวนเงิน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
        txtExpenseMny.SetFocus
      GoTo BEFORE_EXIT
   End If

ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function SaveData() As Boolean
On Error GoTo ErrHandle
    
   Dim pData(COL.C_COUNT) As String
   SaveData = False

   If mActiveMode = Add Then
      'If CheckDuplicateData(mCExpCbo.EXP_GROUP_ID(cboExpenseGroup.listindex)) Then GoTo BEFORE_EXIT
      
      pData(COL.C_BUDGET_TYPE) = mCExpCbo.EXP_BUDGET_TYPE(cboExpenseGroup.listindex)
      pData(COL.C_BUDGET_TYPE_NAME) = mCExpCbo.EXP_BUDGET_TYPE_NAME(cboExpenseGroup.listindex)
      'pData(COL.C_EXP_GROUP_ID) = mCExpCbo.EXP_GROUP_ID(cboExpenseGroup.listindex)
      'pData(COL.C_EXP_GROUP_NAME) = cboExpenseGroup.text
      pData(COL.C_BUDGET_AMT) = txtExpenseMny.text
      
      mCArray.Add pData
      mRefreshData = True
      
      mCGridEX.Rebind
      Call SumTotal
      mCGridEX.MoveLast
   Else
      If grdData.row < 0 Then GoTo BEFORE_EXIT
      
      'If CheckDuplicateData(mCExpCbo.EXP_GROUP_ID(cboExpenseGroup.listindex), grdData.row) Then GoTo BEFORE_EXIT
         
      mCArray(grdData.row, COL.C_BUDGET_TYPE) = mCExpCbo.EXP_BUDGET_TYPE(cboExpenseGroup.listindex)
      mCArray(grdData.row, COL.C_BUDGET_TYPE_NAME) = mCExpCbo.EXP_BUDGET_TYPE_NAME(cboExpenseGroup.listindex)
      'mCArray(grdData.row, COL.C_EXP_GROUP_ID) = mCExpCbo.EXP_GROUP_ID(cboExpenseGroup.listindex)
      'mCArray(grdData.row, COL.C_EXP_GROUP_NAME) = cboExpenseGroup.text
      mCArray(grdData.row, COL.C_BUDGET_AMT) = txtExpenseMny.text
      mRefreshData = True
      mCGridEX.RefreshRowIndex (grdData.row)
      Call SumTotal
   End If
   
   SaveData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

'Private Function CheckDuplicateData(ExpGroupId As String, Optional currRow As Integer = -1) As Boolean
'    On Error GoTo ErrHandle
'
'    Dim X As Integer
'    CheckDuplicateData = True
'
'    For X = 1 To mCArray.ItemCount
'        If X <> currRow Then
'            If mCArray(X, COL.C_EXP_GROUP_ID) = ExpGroupId Then
'                   Call GetResMsg(0, GetMsg(Duplicate_Data, "ประเภทค่าใช้จ่าย"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'                   GoTo BEFORE_EXIT
'            End If
'        End If
'    Next X
'
'CheckDuplicateData = False
'
'BEFORE_EXIT:
'   Exit Function
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
'   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
'End Function

Private Sub SumTotal()
On Error GoTo ErrHandle
   Dim X As Integer

   mSum_p = 0
   mSum_o = 0
   mSum_i = 0
   mSum_h = 0
   mSum_e = 0
   For X = 1 To mCArray.ItemCount
      Select Case mCArray(X, COL.C_BUDGET_TYPE)
         Case Is = CONST_BUDGET_TYPE_P
            mSum_p = mSum_p + CDbl(Unformat_Money(mCArray(X, COL.C_BUDGET_AMT)))
         Case Is = CONST_BUDGET_TYPE_O
            mSum_o = mSum_o + CDbl(Unformat_Money(mCArray(X, COL.C_BUDGET_AMT)))
         Case Is = CONST_BUDGET_TYPE_I
            mSum_i = mSum_i + CDbl(Unformat_Money(mCArray(X, COL.C_BUDGET_AMT)))
         Case Is = CONST_BUDGET_TYPE_H
            mSum_h = mSum_h + CDbl(Unformat_Money(mCArray(X, COL.C_BUDGET_AMT)))
         Case Is = CONST_BUDGET_TYPE_E
            mSum_e = mSum_e + CDbl(Unformat_Money(mCArray(X, COL.C_BUDGET_AMT)))
      End Select
   Next X
    
   txtSum_P.text = Format_Money(str(mSum_p), , , False, "0.00")
   txtSum_O.text = Format_Money(str(mSum_o), , , False, "0.00")
   txtSum_I.text = Format_Money(str(mSum_i), , , False, "0.00")
   txtSum_H.text = Format_Money(str(mSum_h), , , False, "0.00")
   txtSum_E.text = Format_Money(str(mSum_e), , , False, "0.00")
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SumTotal")
   Err.Raise gErrhandler.LastErrNo, "SumTotal", gErrhandler.LastErrMsg
End Sub

Private Function LoadGetEstimate() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim pData(COL.C_COUNT) As String
   Dim i As Long
   Dim sBudgetYear As String
   Dim dbl_AMT As Double
   Dim dbl_PerAmt As Double
   Dim dbl_OprAmt As Double
   Dim dbl_InvAmt As Double
   Dim cls As clsPipeData

   LoadGetEstimate = False

   mCArray.Clear

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "ESTIMATE_ID", gEstimate_id) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "A1_LstEstimateExp", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode, , , False) Then GoTo BEFORE_EXIT
   
   Rowcount = val(SASDGetValue(gSaSc, rcode, row_count))
   
   Set cls = New clsPipeData
   Call cls.init(gSaSc, ColumnPipe, Rowcount, COL.C_COUNT, rcode)
   
   Call cls.SetValue(COL.C_BUDGET_TYPE_NAME, "BUDGET_TYPE_NAME")
   Call cls.SetValue(COL.C_EXP_ID, "EXP_ID")
   Call cls.SetValue(COL.C_EXP_NAME, "EXP_NAME")
   Call cls.SetValue(COL.C_ESTIMATE_AMT, "ESTIMATE_AMT")
   Call cls.SetValue(COL.C_BUDGET_TYPE, "BUDGET_TYPE")
   Call cls.SetValue(COL.C_ESTIMATE_ID, "ESTIMATE_ID")
   For i = 0 To Rowcount - 1
      pData(COL.C_BUDGET_TYPE_NAME) = cls.GetValue(COL.C_BUDGET_TYPE_NAME)
      pData(COL.C_EXP_ID) = cls.GetValue(COL.C_EXP_ID)
      pData(COL.C_EXP_NAME) = cls.GetValue(COL.C_EXP_NAME)
      pData(COL.C_ESTIMATE_AMT) = Format_Money(cls.GetValue(COL.C_ESTIMATE_AMT))
      pData(COL.C_BUDGET_AMT) = Format_Money(pData(COL.C_ESTIMATE_AMT))
      pData(COL.C_BUDGET_TYPE) = cls.GetValue(COL.C_BUDGET_TYPE)
      pData(COL.C_ESTIMATE_ID) = cls.GetValue(COL.C_ESTIMATE_ID)
      mCArray.Add pData
   Next i
   
   mCGridEX.Rebind
   LoadGetEstimate = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadGetEstimate")
   Err.Raise gErrhandler.LastErrNo, "LoadGetEstimate", gErrhandler.LastErrMsg
End Function

Private Function ValidateDetail() As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim estimateAmt As Double
   ValidateDetail = False
   
   estimateAmt = CDbl(Unformat_Money(mCArray(grdData.row, COL.C_ESTIMATE_AMT)))
   If txtExpenseMny.text <> "" Then
      If estimateAmt < CDbl(Unformat_Money(txtExpenseMny.text)) Then
            Call GetResMsg(0, "ข้อมูล" & APPROVE_DESC & " ต้องน้อยกว่าหรือเท่ากับ " & ESTIMATE_DESC & " โปรดระบุใหม่" _
                     , , vbExclamation, MSG_TITLE_EXCLAMATION)
           mLock.UnlockUI
         If txtExpenseMny.Enabled And txtExpenseMny.Visible Then txtExpenseMny.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   ValidateDetail = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateDetail")
   Err.Raise gErrhandler.LastErrNo, "ValidateDetail", gErrhandler.LastErrMsg
End Function


