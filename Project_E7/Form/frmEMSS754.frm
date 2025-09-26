VERSION 5.00
Begin VB.Form frmEMSS754 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "แก้ไขยอดยกมา"
   ClientHeight    =   2010
   ClientLeft      =   2985
   ClientTop       =   2220
   ClientWidth     =   7830
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2010
   ScaleWidth      =   7830
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame fraMain 
      BackColor       =   &H00FFFFFF&
      Height          =   1395
      Left            =   70
      TabIndex        =   2
      Top             =   60
      Width           =   7680
      Begin EMS.SmartTextBox txtBalForward 
         Height          =   315
         Left            =   960
         TabIndex        =   3
         Top             =   330
         Width           =   900
         _ExtentX        =   1588
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin EMS.SmartTextBox txtInQty 
         Height          =   315
         Left            =   2565
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   330
         Width           =   900
         _ExtentX        =   1588
         _ExtentY        =   556
         Alignment       =   1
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
      Begin EMS.SmartTextBox txtOutQty 
         Height          =   315
         Left            =   4275
         TabIndex        =   7
         TabStop         =   0   'False
         Top             =   330
         Width           =   900
         _ExtentX        =   1588
         _ExtentY        =   556
         Alignment       =   1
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
      Begin EMS.SmartTextBox txtRemainQty 
         Height          =   315
         Left            =   6375
         TabIndex        =   9
         TabStop         =   0   'False
         Top             =   330
         Width           =   1100
         _ExtentX        =   1931
         _ExtentY        =   556
         Alignment       =   1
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
      Begin EMS.SmartTextBox txtBalForwardS 
         Height          =   315
         Left            =   960
         TabIndex        =   11
         Top             =   840
         Width           =   900
         _ExtentX        =   1588
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin EMS.SmartTextBox txtInQtyS 
         Height          =   315
         Left            =   2565
         TabIndex        =   12
         TabStop         =   0   'False
         Top             =   840
         Width           =   900
         _ExtentX        =   1588
         _ExtentY        =   556
         Alignment       =   1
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
      Begin EMS.SmartTextBox txtOutQtyS 
         Height          =   315
         Left            =   4275
         TabIndex        =   13
         TabStop         =   0   'False
         Top             =   840
         Width           =   900
         _ExtentX        =   1588
         _ExtentY        =   556
         Alignment       =   1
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
      Begin EMS.SmartTextBox txtRemainQtyS 
         Height          =   315
         Left            =   6375
         TabIndex        =   14
         TabStop         =   0   'False
         Top             =   840
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   556
         Alignment       =   1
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
      Begin VB.Label lblBalForwardS 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   $"frmEMSS754.frx":0000
         ForeColor       =   &H00000000&
         Height          =   390
         Left            =   165
         TabIndex        =   18
         Top             =   780
         Width           =   735
      End
      Begin VB.Label lblInQtyS 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "รับมา"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   2130
         TabIndex        =   17
         Top             =   870
         Width           =   375
      End
      Begin VB.Label lblOutQtyS 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "จ่ายไป"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3750
         TabIndex        =   16
         Top             =   870
         Width           =   465
      End
      Begin VB.Label lblRemainQtyS 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "ยอดคงเหลือ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   5475
         TabIndex        =   15
         Top             =   870
         Width           =   840
      End
      Begin VB.Label lblRemainQty 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "ยอดคงเหลือ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   5475
         TabIndex        =   10
         Top             =   360
         Width           =   840
      End
      Begin VB.Label lblOutQty 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "จ่ายไป"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3750
         TabIndex        =   8
         Top             =   360
         Width           =   465
      End
      Begin VB.Label lblInQty 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "รับมา"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   2130
         TabIndex        =   6
         Top             =   360
         Width           =   375
      End
      Begin VB.Label lblBalForward 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "ยอดยกมา"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   210
         TabIndex        =   4
         Top             =   360
         Width           =   690
      End
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   70
      TabIndex        =   0
      Top             =   1545
      Width           =   1300
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   6450
      TabIndex        =   1
      Top             =   1545
      Width           =   1300
   End
End
Attribute VB_Name = "frmEMSS754"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS754"
Private Const TITLE_NAME = "แก้ไขยอดยกมา"
Private Const SCREEN_ID = "EMSS754"

Private mPartSumDID As String
Private mBalForward As String
Private mInQty As String
Private mOutQty As String
Private mBalForwardStock As String
Private mInQtyStock As String
Private mOutQtyStock As String
Private mUpdated As Boolean


'###############################################
'##                                              Property                                                    ##
'###############################################

Public Property Let P_PART_SUM_D_ID(value As String)
   mPartSumDID = value
End Property

Public Property Let P_BAL_FORWARD(value As String)
   mBalForward = value
End Property

Public Property Let P_IN_QTY(value As String)
   mInQty = value
End Property

Public Property Let P_OUT_QTY(value As String)
   mOutQty = value
End Property

Public Property Let P_BAL_FORWARD_S(value As String)
   mBalForwardStock = value
End Property

Public Property Let P_IN_QTY_S(value As String)
   mInQtyStock = value
End Property

Public Property Let P_OUT_QTY_S(value As String)
   mOutQtyStock = value
End Property

Public Property Get P_UPDATED() As Boolean
   P_UPDATED = mUpdated
End Property

Public Property Get P_BAL_FORWARD() As String
   P_BAL_FORWARD = mBalForward
End Property

Public Property Get P_BAL_FORWARD_S() As String
   P_BAL_FORWARD_S = mBalForwardStock
End Property

'###############################################
'##                                          Form Event                                                  ##
'###############################################

Private Sub Form_Load()
On Error GoTo ErrHandle
   
   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Call InitForm_Style(Me, frmSearch:=False)
   Call SetControlProperty
   Call SetTabIndex
   Call InitialData
   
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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Set mLock = Nothing
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


'###############################################
'##                                Command Button Event                                    ##
'###############################################

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If Not ValidateData Then
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateDataStock Then
      GoTo BEFORE_EXIT
   End If
   
   If Not UpdateSummaryBalForward Then
      GoTo BEFORE_EXIT
   End If
   
   mUpdated = True
   mBalForward = txtBalForward.Text
   mBalForwardStock = txtBalForwardS.Text
   
   Me.Hide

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

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   
   Me.Hide

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


'###############################################
'##                                     Common Event                                               ##
'###############################################

Private Sub txtBalForward_Change()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Call CalculateRemainQty

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtBalForward_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtBalForwardS_Change()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call CalculateRemainQtyStock
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtBalForwardS_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


'###############################################
'##                                         Sub & Function                                            ##
'###############################################

Private Sub SetControlProperty()
On Error GoTo ErrHandle
   
   Dim obj As control
   
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.InputStyle = eNormal
         obj.maxLength = 0
         obj.MaxValue = 0
         obj.TabStop = True
         obj.Locked = False
         obj.BackColor = &HFFFFFF
         obj.ForeColor = &H0&
         obj.DisableBackColor = &HE0E0E0
         obj.DisableForeColor = &H0&
      ElseIf TypeOf obj Is MaskEdBox Then
         obj.TabStop = True
      ElseIf TypeOf obj Is CommandButton Then
         obj.TabStop = True
      ElseIf TypeOf obj Is ComboBox Then
         obj.TabStop = True
      ElseIf TypeOf obj Is OptionButton Then
         obj.TabStop = True
      ElseIf TypeOf obj Is CheckBox Then
         obj.TabStop = True
      ElseIf TypeOf obj Is ComboSelect Then
         obj.TabStop = True
      End If
   Next
   
   txtBalForward.InputStyle = eNumberHasComma
   txtBalForward.MaxValue = 999999
   
   txtBalForwardS.InputStyle = eNumberHasComma
   txtBalForwardS.MaxValue = 999999
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetControlProperty")
   Err.Raise gErrhandler.LastErrNo, "SetControlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle
   
   Dim index As Integer
   
   index = 0
   txtBalForward.TabIndex = index
   index = index + 1
   txtInQty.TabIndex = index
   index = index + 1
   txtOutQty.TabIndex = index
   index = index + 1
   txtRemainQty.TabIndex = index
   index = index + 1
   txtBalForwardS.TabIndex = index
   index = index + 1
   txtInQtyS.TabIndex = index
   index = index + 1
   txtOutQtyS.TabIndex = index
   index = index + 1
   txtRemainQtyS.TabIndex = index
   index = index + 1
   cmdSave.TabIndex = index
   index = index + 1
   cmdExit.TabIndex = index
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   Err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub InitialData()
On Error GoTo ErrHandle
   
   Me.Caption = TITLE_NAME & " [" & SCREEN_ID & "]"
   
   mUpdated = False
   
   txtBalForward.Text = mBalForward
   txtInQty.Text = mInQty
   txtOutQty.Text = mOutQty
   txtBalForwardS.Text = mBalForwardStock
   txtInQtyS.Text = mInQtyStock
   txtOutQtyS.Text = mOutQtyStock
   Call CalculateRemainQty
   Call CalculateRemainQtyStock
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitialData")
   Err.Raise gErrhandler.LastErrNo, "InitialData", gErrhandler.LastErrMsg
End Sub

Private Sub CalculateRemainQty()
On Error GoTo ErrHandle
   
   If Len(txtBalForward.Text) = 0 Then
      txtRemainQty.Text = ""
      GoTo BEFORE_EXIT
   ElseIf Not IsNumeric(txtBalForward.Text) Then
      txtRemainQty.Text = ""
      GoTo BEFORE_EXIT
   End If
   
   txtRemainQty.Text = Format_Number(CLng(txtBalForward.Text) + CLng(txtInQty.Text) - CLng(txtOutQty.Text), 0, True)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CalculateRemainQty")
   Err.Raise gErrhandler.LastErrNo, "CalculateRemainQty", gErrhandler.LastErrMsg
End Sub

Private Sub CalculateRemainQtyStock()
On Error GoTo ErrHandle
   
   If Len(txtBalForwardS.Text) = 0 Then
      txtRemainQtyS.Text = ""
      GoTo BEFORE_EXIT
   ElseIf Not IsNumeric(txtBalForwardS.Text) Then
      txtRemainQtyS.Text = ""
      GoTo BEFORE_EXIT
   End If
   
   txtRemainQtyS.Text = Format_Number(CLng(txtBalForwardS.Text) + CLng(txtInQtyS.Text) - CLng(txtOutQtyS.Text), 0, True)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CalculateRemainQtyStock")
   Err.Raise gErrhandler.LastErrNo, "CalculateRemainQtyStock", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
   
   ValidateData = False
   
   If Len(txtBalForward.Text) = 0 Then
      MsgBox GetMsg(Missing_Data, lblBalForward.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtBalForward.Enabled And txtBalForward.Visible Then
         txtBalForward.SetFocus
      End If
      GoTo BEFORE_EXIT
   ElseIf Not IsNumeric(txtBalForward.Text) Then
      MsgBox GetMsg(Invalid_Data, lblBalForward.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtBalForward.Enabled And txtBalForward.Visible Then
         txtBalForward.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If CLng(txtBalForward.Text) + CLng(txtInQty.Text) - CLng(txtOutQty.Text) < 0 Then
      MsgBox GetMsg(Invalid_Data, lblRemainQty.Caption, " ยอดคงเหลือต้องไม่น้อยกว่าศูนย์"), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtBalForward.Enabled And txtBalForward.Visible Then
         txtBalForward.SetFocus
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

Private Function ValidateDataStock() As Boolean
On Error GoTo ErrHandle
   
   ValidateDataStock = False
   
   If Len(txtBalForwardS.Text) = 0 Then
      MsgBox GetMsg(Missing_Data, lblBalForwardS.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtBalForwardS.Enabled And txtBalForwardS.Visible Then
         txtBalForwardS.SetFocus
      End If
      GoTo BEFORE_EXIT
   ElseIf Not IsNumeric(txtBalForwardS.Text) Then
      MsgBox GetMsg(Invalid_Data, lblBalForwardS.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtBalForwardS.Enabled And txtBalForwardS.Visible Then
         txtBalForwardS.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If CLng(txtBalForwardS.Text) + CLng(txtInQtyS.Text) - CLng(txtOutQtyS.Text) < 0 Then
      MsgBox GetMsg(Invalid_Data, lblRemainQtyS.Caption, " ยอดคงเหลือต้องไม่น้อยกว่าศูนย์"), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtBalForwardS.Enabled And txtBalForwardS.Visible Then
         txtBalForwardS.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If CLng(txtBalForwardS.Text) > CLng(txtBalForward.Text) Then
      MsgBox GetMsg(Invalid_Data, , " ยอดยกมาใน พ.2-03 ต้องไม่มากกว่าข้อมูลยอดยกมา"), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtBalForwardS.Enabled And txtBalForwardS.Visible Then
         txtBalForwardS.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   ValidateDataStock = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateDataStock")
   Err.Raise gErrhandler.LastErrNo, "ValidateDataStock", gErrhandler.LastErrMsg
End Function

Private Function UpdateSummaryBalForward() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim i As Long
   
   Dim strPartSumDID As String
   Dim strBalForward As String
   Dim strBalForwardStock As String
   
   UpdateSummaryBalForward = False
   
   strServiceName = "E7_UpdSummaryBalForward"

   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strPartSumDID = mPartSumDID
   strBalForward = Format_Number(txtBalForward.Text, 0, False)
   strBalForwardStock = Format_Number(txtBalForwardS.Text, 0, False)
   
   If Not SASDAddVar(gSASc, lngSin, "PART_SUM_D_ID", strPartSumDID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "BAL_FORWARD", strBalForward) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "BAL_FORWARD_S", strBalForwardStock) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Update(gSASc, lngSout, lngRetCode, strRetMsg) Then
      GoTo BEFORE_EXIT
   End If
   
   UpdateSummaryBalForward = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateSummaryBalForward")
   Err.Raise gErrhandler.LastErrNo, "UpdateSummaryBalForward", gErrhandler.LastErrMsg
End Function
