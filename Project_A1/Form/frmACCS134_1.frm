VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS134_1 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "รายละเอียดประมาณการรายจ่าย [ACCS134_1]"
   ClientHeight    =   7635
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   8880
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7635
   ScaleWidth      =   8880
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   465
      Left            =   7230
      TabIndex        =   15
      Top             =   7050
      Width           =   1335
   End
   Begin VB.CommandButton cmdOk 
      Caption         =   "ตกลง"
      Height          =   465
      Left            =   330
      TabIndex        =   14
      Top             =   7050
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6945
      Left            =   10
      TabIndex        =   0
      Top             =   0
      Width           =   8835
      Begin EMS.ComboSelect cboExpense 
         Height          =   315
         Left            =   2400
         TabIndex        =   7
         Top             =   6120
         Width           =   3675
         _ExtentX        =   6482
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
      Begin VB.CommandButton cmdSave 
         Caption         =   "บันทึกรายการ"
         Height          =   285
         Left            =   5760
         TabIndex        =   12
         Top             =   6510
         Visible         =   0   'False
         Width           =   1335
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ยกเลิกรายการ"
         Height          =   285
         Left            =   7170
         TabIndex        =   13
         Top             =   6510
         Visible         =   0   'False
         Width           =   1335
      End
      Begin EMS.SmartTextBox txtEstimateAmt 
         Height          =   315
         Left            =   7140
         TabIndex        =   8
         Top             =   6120
         Width           =   1500
         _ExtentX        =   2646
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
         Height          =   285
         Left            =   1680
         TabIndex        =   10
         Top             =   6510
         Width           =   1335
      End
      Begin VB.CommandButton cmdDelete 
         Caption         =   "ลบรายการ"
         Height          =   285
         Left            =   3090
         TabIndex        =   11
         Top             =   6510
         Width           =   1335
      End
      Begin VB.CommandButton cmdAdd 
         Caption         =   "เพิ่มรายการ"
         Height          =   285
         Left            =   270
         TabIndex        =   9
         Top             =   6510
         Width           =   1335
      End
      Begin EMS.SmartTextBox txtSum_I 
         Height          =   315
         Left            =   7140
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   5340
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
         Left            =   4560
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   5340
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
         Left            =   1320
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   5340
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
         Height          =   4665
         Left            =   150
         TabIndex        =   2
         Top             =   600
         Width           =   8505
         _ExtentX        =   15002
         _ExtentY        =   8229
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
         FormatStyle(1)  =   "frmACCS134_1.frx":0000
         FormatStyle(2)  =   "frmACCS134_1.frx":015C
         FormatStyle(3)  =   "frmACCS134_1.frx":020C
         FormatStyle(4)  =   "frmACCS134_1.frx":02C0
         FormatStyle(5)  =   "frmACCS134_1.frx":0398
         FormatStyle(6)  =   "frmACCS134_1.frx":0450
         FormatStyle(7)  =   "frmACCS134_1.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS134_1.frx":0550
      End
      Begin EMS.SmartTextBox txtSumOth 
         Height          =   315
         Left            =   4560
         TabIndex        =   6
         TabStop         =   0   'False
         Top             =   5730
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
         Left            =   1320
         TabIndex        =   22
         TabStop         =   0   'False
         Top             =   5730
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
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "รวมงบลงทุนอื่น"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   180
         TabIndex        =   23
         Top             =   5760
         Width           =   1065
      End
      Begin VB.Label lblSumOth 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "รวมงบรายจ่ายอื่น"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3250
         TabIndex        =   21
         Top             =   5790
         Width           =   1215
      End
      Begin VB.Label lblExpenseName 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "รายการค่าใช้จ่าย"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1080
         TabIndex        =   20
         Top             =   6180
         Width           =   1185
      End
      Begin VB.Label lblEstimateAmt 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "จำนวนเงิน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   6300
         TabIndex        =   19
         Top             =   6165
         Width           =   765
      End
      Begin VB.Label lblPer 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "รวมงบบุคลากร"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   200
         TabIndex        =   18
         Top             =   5400
         Width           =   1035
      End
      Begin VB.Label lblOpr 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "รวมงบดำเนินงาน"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3240
         TabIndex        =   17
         Top             =   5400
         Width           =   1230
      End
      Begin VB.Label lblInv 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "รวมงบลงทุน"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   6200
         TabIndex        =   16
         Top             =   5400
         Width           =   855
      End
      Begin VB.Label lblInformation 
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
         TabIndex        =   1
         Top             =   210
         Width           =   1155
      End
   End
End
Attribute VB_Name = "frmACCS134_1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mLock As clsLockUI

Private Const MODULE_NAME = "frmACCS134_1"
Private Const SCREEN_ID = "ACCS134_1"
Private Const TITLE_NAME = "รายละเอียดประมาณการรายจ่าย"

Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Private mCExpCbo As clsExpense

Private mYear As String
Private mReceiveNo As String
Private mReceiveName As String

Private mMode As Enum_ScrMode
Private mActiveMode As Enum_ScrMode

Private Flag_cboExpense_Focus As Boolean
Private mRefreshData As Boolean
Private EnabledButton As Boolean

Private mOK As Boolean
Private OwnerScrMode As Enum_ScrMode
Private iMode As Enum_ScrMode
Private iDMode As Enum_ScrMode

Private mBudgetYear As String
Private mYearlyFlag As String
Private mEstimateNo As String

Private mEstimateID As String
Private mExpID As String

Dim mSum_p As Double
Dim mSum_o As Double
Dim mSum_i As Double
Dim mSum_e As Double
Dim mSum_h As Double

Private Enum COL
   C_BUDGET_TYPE_NAME = 0
   C_EXP_NAME
   C_AMOUNT
   
   C_EXP_ID
   C_BUDGET_TYPE
   
   C_COUNT
End Enum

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

Public Property Get RefreshNow() As Boolean
   RefreshNow = mRefreshData
End Property

Public Property Let P_OwnerScrMode(ScrMode As Enum_ScrMode)
   OwnerScrMode = ScrMode
End Property

Public Property Get P_SumP() As Double
   P_SumP = mSum_p
End Property

Public Property Get P_SumO() As Double
   P_SumO = mSum_o
End Property

Public Property Get P_SumI() As Double
   P_SumI = mSum_i
End Property

Public Property Get P_SumE() As Double
   P_SumE = mSum_e
End Property

Public Property Get P_SumH() As Double
   P_SumH = mSum_h
End Property

Public Property Get P_OK() As Boolean
   P_OK = mOK
End Property

Public Property Let P_YEARLY_FLAG(Val As String)
   mYearlyFlag = Val
End Property

Public Property Let P_BUDGET_YEAR(Val As String)
   mBudgetYear = Val
End Property

Public Property Let P_ESTIMATE_NO(Val As String)
   mEstimateNo = Val
End Property

Public Property Let P_ESTIMATE_ID(Val As String)
   mEstimateID = Val
End Property

Public Property Let P_EXP_ID(Val As String)
   mExpID = Val
End Property

'-------------------- Initializtion function --------------------

Private Sub InitCtrlProperty()
On Error GoTo ErrHandle
Dim i As Integer

   Call SetCtrlProperty(lblInformation, i)
   Call SetCtrlProperty(grdData, i)
   
   Call SetSmartTextBoxProperty(txtSum_P, i, True, eCurrency)
   Call SetSmartTextBoxProperty(txtSum_O, i, True, eCurrency)
   Call SetSmartTextBoxProperty(txtSum_I, i, True, eCurrency)
   Call SetSmartTextBoxProperty(txtSum_H, i, True, eCurrency)
   Call SetSmartTextBoxProperty(txtSumOth, i, True, eCurrency)
   
   Call SetCtrlProperty(cboExpense, i)
   Call SetSmartTextBoxProperty(txtEstimateAmt, i, False, eCurrency)
   
   Call SetCtrlProperty(cmdAdd, i)
   Call SetCtrlProperty(cmdEdit, i)
   Call SetCtrlProperty(cmdDelete, i)
   
   Call SetCtrlProperty(cmdSave, i)
   Call SetCtrlProperty(cmdCancel, i)
   
   Call SetCtrlProperty(cmdOk, i)
   Call SetCtrlProperty(cmdExit, i)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitCtrlProperty")
   Err.Raise gErrhandler.LastErrNo, "InitCtrlProperty", gErrhandler.LastErrMsg
End Sub

'-------------------- Screen Funtion -------------------

Private Sub ClearScreen()

End Sub

Private Sub ClearDetail()
On Error GoTo ErrHandle
   
   If cboExpense.ListCount > 0 Then
      cboExpense.listindex = 0
   End If
   
   txtEstimateAmt.text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearDetail")
   Err.Raise gErrhandler.LastErrNo, "ClearDetail", gErrhandler.LastErrMsg
End Sub

Private Sub cboExpense_Click()
On Error GoTo ErrHandle
   If iDMode = Ready Then
      'Do Nothing
   ElseIf iDMode = Add Then
      txtEstimateAmt.text = "0.00"
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboExpense_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'-------------------- MainButton --------------------

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   ClearDetail
   
   iDMode = Add
   Call SetMode(Me, iDMode)
   Call SetDetailMode(iDMode)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim CurrentGridRow As Long

   If Not ValidateData Then GoTo BEFORE_EXIT

      CurrentGridRow = grdData.row
      If Not EditGridData Then GoTo BEFORE_EXIT

   grdData.row = CurrentGridRow
   Call Calculate_Sum_Budget
   Call Fill_Detail_Data
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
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
Dim CurrentGridRow As Long

   If Not mCArray.ItemCount > 0 Then GoTo BEFORE_EXIT

   CurrentGridRow = grdData.row
   mCArray.Remove (CurrentGridRow)
   mCGridEX.Rebind
   
   If mCArray.ItemCount > 0 Then
      iDMode = Ready
   ElseIf mCArray.ItemCount = 0 Then
      'Call ClearDetail
      iDMode = initial
   End If
   
   Call Fill_Detail_Data
   Call Calculate_Sum_Budget
   Call SetMode(Me, iDMode)
   Call SetDetailMode(iDMode)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDelete_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   If cboExpense.listindex = -1 Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblExpenseName.Caption, "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboExpense.Visible And cboExpense.Enabled Then cboExpense.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Number(txtEstimateAmt.text, lblEstimateAmt.Caption, True) Then
      mLock.UnlockUI
      If txtEstimateAmt.Visible And txtEstimateAmt.Enabled Then
         txtEstimateAmt.SetFocus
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

Private Function AddGridData() As Boolean
On Error GoTo ErrHandle
Dim pData() As String
ReDim pData(mCArray.ColumnCount) As String
Dim CurrentCboIndex As Long

   CurrentCboIndex = cboExpense.listindex
   
   If Not ChkDupGridData(mCArray, mCExpCbo.EXP_ID(CurrentCboIndex), mCArray.ItemCount + 1, COL.C_EXP_ID, "รายการค่าใช้จ่าย") Then
      GoTo BEFORE_EXIT
   End If
   
   pData(COL.C_AMOUNT) = Format_Money(txtEstimateAmt.text)
   pData(COL.C_BUDGET_TYPE) = mCExpCbo.EXP_USE_BUDGET_TYPE(CurrentCboIndex)
   
   If pData(COL.C_BUDGET_TYPE) = CONST_BUDGET_TYPE_P Then
      pData(COL.C_BUDGET_TYPE_NAME) = CONST_TEXT_BUDGET_TYPE_P
   ElseIf pData(COL.C_BUDGET_TYPE) = CONST_BUDGET_TYPE_O Then
      pData(COL.C_BUDGET_TYPE_NAME) = CONST_TEXT_BUDGET_TYPE_O
   ElseIf pData(COL.C_BUDGET_TYPE) = CONST_BUDGET_TYPE_I Then
      pData(COL.C_BUDGET_TYPE_NAME) = CONST_TEXT_BUDGET_TYPE_I
   ElseIf pData(COL.C_BUDGET_TYPE) = CONST_BUDGET_TYPE_E Then
      pData(COL.C_BUDGET_TYPE_NAME) = CONST_TEXT_BUDGET_TYPE_E
   ElseIf pData(COL.C_BUDGET_TYPE) = CONST_BUDGET_TYPE_H Then
      pData(COL.C_BUDGET_TYPE_NAME) = CONST_TEXT_BUDGET_TYPE_H
   End If
   
   pData(COL.C_EXP_ID) = mCExpCbo.EXP_ID(CurrentCboIndex)
   pData(COL.C_EXP_NAME) = mCExpCbo.EXP_NAME(CurrentCboIndex)
   
   mCArray.Add pData
   mCGridEX.Rebind

AddGridData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddGridData")
   Err.Raise gErrhandler.LastErrNo, "AddGridData", gErrhandler.LastErrMsg
End Function

Private Function EditGridData() As Boolean
On Error GoTo ErrHandle
Dim CurrentCboIndex As Long
Dim CurrentGridRow As Long

CurrentCboIndex = cboExpense.listindex
CurrentGridRow = grdData.row

   If Not ChkDupGridData(mCArray, mCExpCbo.EXP_ID(CurrentCboIndex), CurrentGridRow, COL.C_EXP_ID, "รายการค่าใช้จ่าย") Then
      GoTo BEFORE_EXIT
   End If

   CurrentGridRow = grdData.row
   mCArray(CurrentGridRow, COL.C_AMOUNT) = Format_Money(txtEstimateAmt.text)
   mCArray(CurrentGridRow, COL.C_BUDGET_TYPE) = mCExpCbo.EXP_USE_BUDGET_TYPE(CurrentCboIndex)
   
   If mCArray(CurrentGridRow, COL.C_BUDGET_TYPE) = CONST_BUDGET_TYPE_P Then
      mCArray(CurrentGridRow, COL.C_BUDGET_TYPE_NAME) = CONST_TEXT_BUDGET_TYPE_P
   ElseIf mCArray(CurrentGridRow, COL.C_BUDGET_TYPE) = CONST_BUDGET_TYPE_O Then
      mCArray(CurrentGridRow, COL.C_BUDGET_TYPE_NAME) = CONST_TEXT_BUDGET_TYPE_O
   ElseIf mCArray(CurrentGridRow, COL.C_BUDGET_TYPE) = CONST_BUDGET_TYPE_I Then
      mCArray(CurrentGridRow, COL.C_BUDGET_TYPE_NAME) = CONST_TEXT_BUDGET_TYPE_I
   ElseIf mCArray(CurrentGridRow, COL.C_BUDGET_TYPE) = CONST_BUDGET_TYPE_E Then
      mCArray(CurrentGridRow, COL.C_BUDGET_TYPE_NAME) = CONST_TEXT_BUDGET_TYPE_E
   ElseIf mCArray(CurrentGridRow, COL.C_BUDGET_TYPE) = CONST_BUDGET_TYPE_H Then
      mCArray(CurrentGridRow, COL.C_BUDGET_TYPE_NAME) = CONST_TEXT_BUDGET_TYPE_H
   End If
   
   mCArray(CurrentGridRow, COL.C_EXP_ID) = mCExpCbo.EXP_ID(CurrentCboIndex)
   mCArray(CurrentGridRow, COL.C_EXP_NAME) = mCExpCbo.EXP_NAME(CurrentCboIndex)
   
   mCGridEX.Rebind

EditGridData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EditGridData")
   Err.Raise gErrhandler.LastErrNo, "EditGridData", gErrhandler.LastErrMsg
End Function

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim CurrentGridRow As Long

   If Not ValidateData Then GoTo BEFORE_EXIT
   
   If iDMode = Add Then
      If Not AddGridData Then GoTo BEFORE_EXIT
      CurrentGridRow = mCArray.ItemCount
   ElseIf iDMode = edit Then
      CurrentGridRow = grdData.row
      If Not EditGridData Then GoTo BEFORE_EXIT
   End If
   
   grdData.row = CurrentGridRow
   Call Calculate_Sum_Budget
   Call Fill_Detail_Data

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSave_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim CurrentGridRow As Long
   
   CurrentGridRow = grdData.row
   If iDMode = Add Then
      Call ClearDetail
      grdData.row = 1
   ElseIf iDMode = edit Then
      Call ClearDetail
      grdData.row = CurrentGridRow
   End If
   
   If mCArray.ItemCount > 0 Then
      iDMode = Ready
   Else
      iDMode = initial
   End If
   
   iMode = Ready
   
   Call Fill_Detail_Data
   'Call SetLocalMode(iMode)
   Call SetMode(Me, iDMode)
   Call SetDetailMode(iDMode)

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

' -------------------- -------------------- --------------------

'+++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++

Private Sub cmdExit_Click()
   Unload Me
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   Set mCGridEX = New CGridEX

   If mCArray Is Nothing Then
      Set mCArray = New CgrdArray
      Call mCArray.Init(COL.C_COUNT)
   End If
   
   Call Grid_Init_Default(grdData, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "งบ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายการค่าใช้จ่าย", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 3, jgexAlignRight)
   
   m_TotalWidth = 10
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   Call mCGridEX.InitObject(grdData, mCArray, , False)
   
   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
    
   Set mLock = New clsLockUI
   Screen.MousePointer = vbDefault
   Set mCExpCbo = New clsExpense

   mRefreshData = False
   mActiveMode = Ready
   
   Call InitForm_Style(Me, True, True)
   Call InitCtrlProperty
   Call initGrid
  
   cboExpense.Enabled = False
   txtEstimateAmt.Enabled = False
   
   lblInformation.Caption = "ปีงบประมาณ " + mBudgetYear + "  ประมาณการรายจ่าย " + _
                              IIf(mYearlyFlag = "Y", "ประจำปี", _
                                                     "ครั้งที่" + mEstimateNo)
                                              
   If Not mCExpCbo.Init("", IIf(mBudgetYear <> "", mBudgetYear, gUser.Default_Budget_Year)) Then GoTo BEFORE_EXIT
   Call mCExpCbo.LoadData_CboExpenseName(cboExpense, False)
   
   If OwnerScrMode = initial Or OwnerScrMode = Ready Then
      EnabledButton = False
      iMode = initial
   ElseIf OwnerScrMode = Add Or OwnerScrMode = edit Then
      EnabledButton = True
      iMode = Ready
   End If
   
   If Not mCArray Is Nothing Then
      If mCArray.ItemCount > 0 Then
         iDMode = Ready
         mCGridEX.Rebind
      Else
         iDMode = initial
      End If
   Else
      iDMode = initial
   End If
   
   Call Calculate_Sum_Budget
   Call Fill_Detail_Data
   Call SetMode(Me, iDMode)
   Call SetLocalMode(iMode)
   Call SetDetailMode(iDMode)
   If OwnerScrMode = initial Or OwnerScrMode = Ready Then
      cmdAdd.Visible = False
      cmdEdit.Visible = False
      cmdDelete.Visible = False
      cboExpense.Enabled = False
      txtEstimateAmt.Enabled = False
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

Private Sub SetLocalMode(ScrMode As Enum_ScrMode)
On Error GoTo ErrHandle

   Select Case ScrMode
      Case initial
         cmdOk.Visible = False: cmdOk.Enabled = False
         
      Case Ready
         cmdOk.Visible = True: cmdOk.Enabled = True
         
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Sub SetDetailMode(ScrMode As Enum_ScrMode)
On Error GoTo ErrHandle

   Select Case ScrMode
      Case initial
         cboExpense.Enabled = False
         txtEstimateAmt.Enabled = False
         
         grdData.Enabled = False
      
'         cmdAdd.Visible = True: cmdAdd.Enabled = EnabledButton
'         cmdEdit.Visible = False: cmdEdit.Enabled = False
'         cmdDelete.Visible = False: cmdDelete.Enabled = False
'
'         cmdSave.Visible = False: cmdSave.Enabled = False
'         cmdCancel.Visible = False: cmdCancel.Enabled = False
         
      Case Ready
         cboExpense.Enabled = True 'false
         txtEstimateAmt.Enabled = True 'false
         
         grdData.Enabled = True
'
'         cmdAdd.Visible = True: cmdAdd.Enabled = EnabledButton
'         cmdEdit.Visible = True: cmdEdit.Enabled = EnabledButton
'         cmdDelete.Visible = True: cmdDelete.Enabled = EnabledButton
'
'         cmdSave.Visible = False: cmdSave.Enabled = False
'         cmdCancel.Visible = False: cmdCancel.Enabled = False
'
      Case Add
         cboExpense.Enabled = True
         txtEstimateAmt.Enabled = True
         
         grdData.Enabled = False
         
'         cmdAdd.Visible = False: cmdAdd.Enabled = False
'         cmdEdit.Visible = False: cmdEdit.Enabled = False
'         cmdDelete.Visible = False: cmdDelete.Enabled = False
'
'         cmdSave.Visible = True: cmdSave.Enabled = True
'         cmdCancel.Visible = True: cmdCancel.Enabled = True
'
'         cmdOk.Visible = False: cmdOk.Enabled = False
         
      Case edit
         cboExpense.Enabled = True
         txtEstimateAmt.Enabled = True

         grdData.Enabled = False
      
'         cmdAdd.Visible = False: cmdAdd.Enabled = False
'         cmdEdit.Visible = False: cmdEdit.Enabled = False
'         cmdDelete.Visible = False: cmdDelete.Enabled = False
'
'         cmdSave.Visible = True: cmdSave.Enabled = True
'         cmdCancel.Visible = True: cmdCancel.Enabled = True
'
'         cmdOk.Visible = False: cmdOk.Enabled = False

'      Case Else
'         cboExpense.Enabled = False
'         txtEstimateAmt.Enabled = False
'
'         grdData.Enabled = False
      
'         cmdAdd.Visible = True: cmdAdd.Enabled = False
'         cmdEdit.Visible = True: cmdEdit.Enabled = False
'         cmdDelete.Visible = True: cmdDelete.Enabled = False
'
'         cmdSave.Visible = False: cmdSave.Enabled = False
'         cmdCancel.Visible = False: cmdCancel.Enabled = False
'
'         cmdOk.Visible = False: cmdOk.Enabled = False
     
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetDetailMode")
   Err.Raise gErrhandler.LastErrNo, "SetDetailMode", gErrhandler.LastErrMsg
End Sub

Private Sub cmdOk_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not grdData.row > 0 Then
        Call GetResMsg(0, GetMsg(Missing_Data, "รายละเอียดประมาณการรายจ่าย"), , vbExclamation, MSG_TITLE_EXCLAMATION)
        GoTo BEFORE_EXIT:
   End If
   
   mOK = True
   Unload Me

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOk_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Calculate_Sum_Budget()
On Error GoTo ErrHandle

Dim dblSum_P As Double
Dim dblSum_O As Double
Dim dblSum_I As Double
Dim dblSum_E As Double
Dim dblSum_H As Double

Dim i As Long

   For i = 0 To mCArray.ItemCount
      Select Case mCArray(i, COL.C_BUDGET_TYPE)
         Case "P"
            dblSum_P = dblSum_P + CDbl(UnFormat_Number(mCArray(i, COL.C_AMOUNT)))
         Case "O"
            dblSum_O = dblSum_O + CDbl(UnFormat_Number(mCArray(i, COL.C_AMOUNT)))
         Case "I"
            dblSum_I = dblSum_I + CDbl(UnFormat_Number(mCArray(i, COL.C_AMOUNT)))
         Case "E"
            dblSum_E = dblSum_E + CDbl(UnFormat_Number(mCArray(i, COL.C_AMOUNT)))
         Case "H"
            dblSum_H = dblSum_H + CDbl(UnFormat_Number(mCArray(i, COL.C_AMOUNT)))
      End Select
   Next i
   
   txtSum_P.text = CStr(dblSum_P): mSum_p = dblSum_P
   txtSum_O.text = CStr(dblSum_O): mSum_o = dblSum_O
   txtSum_I.text = CStr(dblSum_I): mSum_i = dblSum_I
   txtSum_H.text = CStr(dblSum_H): mSum_h = dblSum_H
   txtSumOth.text = CStr(dblSum_E): mSum_e = dblSum_E
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Calculate_Sum_Budget")
   Err.Raise gErrhandler.LastErrNo, "Calculate_Sum_Budget", gErrhandler.LastErrMsg
End Sub

Private Sub Fill_Detail_Data()
On Error GoTo ErrHandle

Dim GrdIndex As Integer

   GrdIndex = grdData.row

   cboExpense.text = mCArray(GrdIndex, COL.C_EXP_NAME)
   txtEstimateAmt.text = UnFormat_Number(mCArray(GrdIndex, COL.C_AMOUNT))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Fill_Detail_Data")
   Err.Raise gErrhandler.LastErrNo, "Fill_Detail_Data", gErrhandler.LastErrMsg
End Sub




Private Sub grdData_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not grdData.row > 0 Then GoTo BEFORE_EXIT
   If Not mCArray.ItemCount > 0 Then GoTo BEFORE_EXIT

   Call Fill_Detail_Data

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
