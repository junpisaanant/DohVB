VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS607 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7560
   ClientLeft      =   165
   ClientTop       =   2460
   ClientWidth     =   11880
   LinkTopic       =   "Form3"
   LockControls    =   -1  'True
   ScaleHeight     =   7560
   ScaleWidth      =   11880
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10200
      TabIndex        =   15
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   120
      TabIndex        =   9
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1560
      TabIndex        =   10
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   3000
      TabIndex        =   11
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   8775
      TabIndex        =   13
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4455
      TabIndex        =   12
      Top             =   6720
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "การซ่อมกรณีเร่งด่วน"
      Height          =   6675
      Left            =   0
      TabIndex        =   16
      Top             =   0
      Width           =   11655
      Begin VB.CommandButton cmdView1 
         Caption         =   "..."
         Height          =   300
         Left            =   6480
         TabIndex        =   33
         TabStop         =   0   'False
         Top             =   990
         Width           =   315
      End
      Begin EMS.SmartTextBox txtAmount 
         Height          =   315
         Left            =   2940
         TabIndex        =   6
         Top             =   2220
         Width           =   1125
         _ExtentX        =   1984
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   2
         MaxValue        =   99999999.99
         MaxLength       =   13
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
      Begin EMS.SmartTextBox txtDocNo 
         Height          =   315
         Left            =   2940
         TabIndex        =   0
         Top             =   990
         Width           =   3495
         _ExtentX        =   6165
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxLength       =   40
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
      Begin VB.CommandButton cmdView 
         Caption         =   "..."
         Height          =   315
         Left            =   4110
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   1815
         Width           =   365
      End
      Begin EMS.SmartTextBox txtDesc 
         Height          =   1695
         Left            =   2940
         TabIndex        =   7
         Top             =   2655
         Width           =   6870
         _ExtentX        =   12118
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   250
         MultiLine       =   -1  'True
         ScrollBars      =   2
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
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Left            =   8415
         Style           =   1  'Graphical
         TabIndex        =   2
         Top             =   990
         Width           =   375
      End
      Begin EMS.SmartTextBox txtRepairTypeName 
         Height          =   315
         Left            =   2940
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   1395
         Width           =   1755
         _ExtentX        =   3096
         _ExtentY        =   556
         BackColor       =   14737632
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
      Begin EMS.SmartTextBox txtDateModify 
         Height          =   315
         Left            =   9650
         TabIndex        =   17
         TabStop         =   0   'False
         Top             =   6300
         Width           =   1800
         _ExtentX        =   3175
         _ExtentY        =   556
         Alignment       =   2
         BackColor       =   14936298
         BorderStyle     =   0
         BorderColor     =   14737632
         DisableForeColor=   0
         Enabled         =   0   'False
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
      Begin EMS.SmartTextBox txtUserModify 
         Height          =   315
         Left            =   6350
         TabIndex        =   18
         TabStop         =   0   'False
         Top             =   6300
         Width           =   2200
         _ExtentX        =   3889
         _ExtentY        =   556
         BackColor       =   14936298
         BorderStyle     =   0
         BorderColor     =   14737632
         DisableForeColor=   0
         Enabled         =   0   'False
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
      Begin EMS.SmartTextBox txtDateCreate 
         Height          =   315
         Left            =   3700
         TabIndex        =   19
         TabStop         =   0   'False
         Top             =   6300
         Width           =   1800
         _ExtentX        =   3175
         _ExtentY        =   556
         Alignment       =   2
         BackColor       =   14936298
         BorderStyle     =   0
         BorderColor     =   14737632
         DisableForeColor=   0
         Enabled         =   0   'False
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
      Begin EMS.SmartTextBox txtUserCreate 
         Height          =   315
         Left            =   650
         TabIndex        =   20
         TabStop         =   0   'False
         Top             =   6300
         Width           =   2200
         _ExtentX        =   3889
         _ExtentY        =   556
         BackColor       =   14936298
         BorderStyle     =   0
         BorderColor     =   14737632
         DisableForeColor=   0
         Enabled         =   0   'False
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
      Begin EMS.SmartTextBox txtRemark 
         Height          =   315
         Left            =   2940
         TabIndex        =   8
         Top             =   4485
         Width           =   6870
         _ExtentX        =   12118
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   250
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
      Begin MSMask.MaskEdBox txtDohNO 
         Height          =   315
         Left            =   2940
         TabIndex        =   4
         Top             =   1815
         Width           =   1125
         _ExtentX        =   1984
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         PromptInclude   =   0   'False
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox dateData 
         Height          =   300
         Left            =   7290
         TabIndex        =   1
         Top             =   990
         Width           =   1110
         _ExtentX        =   1958
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "หมายเหตุ"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   7
         Left            =   2160
         TabIndex        =   32
         Top             =   4500
         Width           =   675
      End
      Begin VB.Label lblData 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "บาท"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   5
         Left            =   4110
         TabIndex        =   31
         Top             =   2280
         Width           =   285
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "วันที่"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   1
         Left            =   6900
         TabIndex        =   30
         Top             =   1050
         Width           =   315
      End
      Begin VB.Label lblData 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เอกสารเลขที่"
         ForeColor       =   &H000000FF&
         Height          =   195
         Index           =   0
         Left            =   1950
         TabIndex        =   29
         Top             =   1050
         Width           =   885
      End
      Begin VB.Label lblData 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "รายละเอียดการซ่อม"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   6
         Left            =   1500
         TabIndex        =   28
         Top             =   2655
         Width           =   1380
      End
      Begin VB.Label lblData 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "จำนวนเงิน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   4
         Left            =   2100
         TabIndex        =   27
         Top             =   2280
         Width           =   765
      End
      Begin VB.Label lblData 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "รหัสการซ่อม"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   2
         Left            =   1980
         TabIndex        =   26
         Top             =   1455
         Width           =   855
      End
      Begin VB.Label lblData 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "หมายเลขเครื่องจักรกล"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   3
         Left            =   1335
         TabIndex        =   25
         Top             =   1875
         Width           =   1560
      End
      Begin VB.Label lblData 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้ปรับปรุง"
         Height          =   195
         Index           =   10
         Left            =   5600
         TabIndex        =   24
         Top             =   6360
         Width           =   675
      End
      Begin VB.Label lblData 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ปรับปรุง"
         Height          =   195
         Index           =   11
         Left            =   8700
         TabIndex        =   23
         Top             =   6360
         Width           =   885
      End
      Begin VB.Label lblData 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่สร้าง"
         Height          =   195
         Index           =   9
         Left            =   3000
         TabIndex        =   22
         Top             =   6360
         Width           =   645
      End
      Begin VB.Label lblData 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้สร้าง"
         Height          =   195
         Index           =   8
         Left            =   120
         TabIndex        =   21
         Top             =   6360
         Width           =   435
      End
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10200
      TabIndex        =   14
      Top             =   6720
      Width           =   1335
   End
   Begin VB.Image ImgBorderRight 
      Height          =   8250
      Left            =   11940
      Top             =   360
      Width           =   75
   End
End
Attribute VB_Name = "frmEMSS607"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public mLogin As Boolean
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS607"
Private Const FORM_TITLE = "การซ่อมกรณีเร่งด่วน"
Private Const SCREEN_ID = "EMSS607"
Private mSCREEN_NO As String

Private iMode As Enum_ScrMode
Private iModeOld As Enum_ScrMode
Private on_first_load As Boolean

Private Type TypeInput_Stack
   EM_REPAIR_ID As Long
   Org_ID As Long
   BUDGET_TYPE As String
   DOH_ID As String
   DOH_NO As String
   REPAIR_TYPE_ID As Long
   REPAIR_TYPE_CODE As String
   REPAIR_TYPE_NAME As String
   DOC_NO As String
   doc_date As String
   amount As String
   DESCRIPTION As String
   REMARK As String
   CREATE_USER As String
   CREATE_DATETIME As String
   UPDATE_USER As String
   UPDATE_DATETIME As String
End Type
Private mEmRepair As TypeInput_Stack
Private mEmRepairOld As TypeInput_Stack

Private OldtxtDesc As String

Private m_strDohNO As String

Private m_colClsEmRepair As Collection
Private m_colClsEmRepairOld As Collection
Private m_dosposal_date As String
Private lost_focus_doh_no As String
Private lost_focus_doc_no As String
Private mOld_Doc_no As String


'##################################################################################################
'### Property #### Property #### Property #### Property #### Property #### Property #### Property #
'##################################################################################################

Public Property Let Mode(pData As Enum_ScrMode)
   iMode = pData
End Property

'#################################################################################################
'##########  InterFace  ##########  InterFace  ##########  InterFace  ###########  InterFace  ####
'#################################################################################################
'-------------------------------------------------------------------------------------------------
'                                           Command_Button_Event
'-------------------------------------------------------------------------------------------------
Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   iModeOld = iMode
   iMode = Add
   Set m_colClsEmRepairOld = m_colClsEmRepair
   mEmRepairOld.REPAIR_TYPE_NAME = Trim$(txtRepairTypeName.Text)
   Call Set_mEmRepair_Old
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   lost_focus_doc_no = ""
   lost_focus_doh_no = ""
   Call ClearField
   'txtRepairTypeName.Text = "[G]" & mEmRepair.REPAIR_TYPE_NAME
   
   If txtDocNo.Enabled And txtDocNo.Visible Then
      mLock.UnlockUI
      txtDocNo.SetFocus
   End If
   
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
   Call MyCancelClick

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MyCancelClick()
On Error GoTo ErrHandle
   
   
   If iMode = Add Then
      Call ClearField
      txtRepairTypeName.Text = mEmRepairOld.REPAIR_TYPE_NAME
      iModeOld = Initial
   ElseIf iMode = edit Then
      Call ClearField
      Call Get_mEmRepair_Old
   End If
   
   iMode = iModeOld
   
'   If mEmRepairOld.REPAIR_TYPE_NAME <> "" Then
'      txtRepairTypeName.Text = mEmRepairOld.REPAIR_TYPE_NAME
'      mEmRepairOld.REPAIR_TYPE_NAME = ""
'   End If
   
   
   
'   Set m_colClsEmRepair = m_colClsEmRepairOld
'   If m_colClsEmRepair Is Nothing Then
'      iMode = Initial
'      GoTo BEFORE_EXIT
'   Else
'      If Not m_colClsEmRepair.count > 0 Then
'         iMode = Initial
'         GoTo BEFORE_EXIT
'      Else
'         iMode = Ready
'      End If
'   End If
   
'   Call LoadAll
'   If Not GetData Then
'      GoTo BEFORE_EXIT
'   End If
'   Call LoadAll
BEFORE_EXIT:
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyCancelClick")
   Err.Raise gErrhandler.LastErrNo, "MyCancelClick", gErrhandler.LastErrMsg
End Sub

Private Sub cmdDate_Click()
On Error GoTo ErrHandle
   
   Call ClickCalendar(dateData)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   If Not MyDeleteClick Then
      GoTo BEFORE_EXIT
   End If
   Call ClearData
   Call ClearField
   iMode = Initial
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDelete_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function MyDeleteClick() As Boolean
On Error GoTo ErrHandle
Dim sDetail As String
   MyDeleteClick = False
   'sDetail = Replace(TITLE_NAME, "ข้อมูล", "")
   If MsgBox(GetMsg(Delete_Data_Confirm), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
      If Not DeleteData Then
         GoTo BEFORE_EXIT
      End If
   
   MyDeleteClick = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyDeleteClick")
   Err.Raise gErrhandler.LastErrNo, "MyDeleteClick", gErrhandler.LastErrMsg
End Function

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle

   iModeOld = iMode
   iMode = edit
   Call Set_mEmRepair_Old
   Set m_colClsEmRepairOld = m_colClsEmRepair
   Call SetMode(Me, iMode)
   Call SetButton(iMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   Me.Hide
   Unload Me
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrint_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If Not Validate Then GoTo BEFORE_EXIT
   
   If Not MySaveClick Then
      GoTo BEFORE_EXIT
   End If
   If iMode = Add Then
      Call ClearField
      If txtDocNo.Enabled Then
         mLock.UnlockUI
         txtDocNo.SetFocus
      End If
      txtRepairTypeName.Text = mEmRepairOld.REPAIR_TYPE_NAME
   End If
'   If iMode <> Add Then
'      iMode = Ready
'   Else
'      Call ClearField
'   End If
   'iMode = Ready
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSave_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function MySaveClick() As Boolean
On Error GoTo ErrHandle
   MySaveClick = False
   Set m_colClsEmRepairOld = m_colClsEmRepair
   Set m_colClsEmRepair = Nothing
   Set m_colClsEmRepair = New Collection
   If Not ValidateData Then GoTo BEFORE_EXIT
   Select Case iMode
      Case Add
         If Not AddData Then
            Set m_colClsEmRepair = m_colClsEmRepairOld
            GoTo BEFORE_EXIT
         End If
      Case edit
         If Not EditData Then
            Set m_colClsEmRepair = m_colClsEmRepairOld
            GoTo BEFORE_EXIT
         End If
         iMode = Ready
   End Select
   Set m_colClsEmRepairOld = m_colClsEmRepair
   MySaveClick = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MySaveClick")
   Err.Raise gErrhandler.LastErrNo, "MySaveClick", gErrhandler.LastErrMsg
End Function

Private Function Validate() As Boolean
On Error GoTo ErrHandle
   Validate = False
      
   If Trim$(txtDocNo.Text) = "" Then
      Call MsgBox(GetMsg(Missing_Data, lblData(0).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtDocNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(dateData.Text) = "" Or Trim$(dateData.Text) = gConstMskDate Then
      Call MsgBox(GetMsg(Missing_Data, lblData(1).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      dateData.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If mEmRepair.DOH_ID = "" Then
      Call MsgBox("กรุณาเลือก หมายเลขเครื่องจักรกล", vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtDohNO.Enabled And txtDohNO.Visible Then
          txtDohNO.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then
      If Trim$(txtDohNO.Text) = gConstMachineFormat9 Then
         Call MsgBox(GetMsg(Missing_Data, lblData(3).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtDohNO.SetFocus
         GoTo BEFORE_EXIT
      End If
   Else
      If Trim$(txtDohNO.Text) = gConstMachineFormat8 Then
         Call MsgBox(GetMsg(Missing_Data, lblData(3).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtDohNO.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Trim$(txtAmount.Text) = "" Then
      Call MsgBox(GetMsg(Missing_Data, lblData(4).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtAmount.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtDesc.Text) = "" Then
      Call MsgBox(GetMsg(Missing_Data, lblData(6).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtDesc.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   Validate = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function


Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   Call MySeachClick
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

Private Sub MySeachClick()
On Error GoTo ErrHandle

Dim frm As frmEMSS626
Set frm = New frmEMSS626

   iModeOld = iMode
   iMode = Ready
   Screen.MousePointer = vbHourglass
   frmEMSS626.ModeOld = iModeOld
   
   Load frm
   If frm.gCanCelLoadForm Then Unload frm: GoTo BEFORE_EXIT
   frm.Show vbModal, Me
   If frm.Choose Then
      'getdata[
      
      mEmRepair.EM_REPAIR_ID = frm.gEM_REPAIR_ID
      mEmRepair.REPAIR_TYPE_NAME = frm.gREPAIR_TYPE_NAME
      mEmRepair.DOH_ID = frm.gDOH_ID
      mEmRepair.DOH_NO = frm.gDOH_NO
      mEmRepair.DOC_NO = frm.gDOC_NO
      mEmRepair.doc_date = frm.gDOC_DATE
                      
      If Not txtDocNo.Enabled Then
         txtDocNo.Enabled = True
      End If
      
      lost_focus_doc_no = ""
      txtDocNo.Text = mEmRepair.DOC_NO
      lost_focus_doc_no = Trim$(txtDocNo.Text)
      Call GetData
                      
      ']
      Call SetMode(Me, iMode)
      Call SetButton(iMode)
      Call LoadAll
   Else
      'iMode = frmEMSS626.ModeOld
   End If
   Call Unload(frm)
   Set frm = Nothing
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MySeachClick")
   Err.Raise gErrhandler.LastErrNo, "MySeachClick", gErrhandler.LastErrMsg
End Sub

Private Sub cmdView_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   Call MyViewClick
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdView1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MyViewClick()
On Error GoTo ErrHandle
       
'   If gBudget_Type = gBudgetType.NonGov_Code Then
'          gSelectBudget = gBudgetEquipType.NonGov_Code
'   ElseIf gBudget_Type = gBudgetType.Gov_Code Then
'          gSelectBudget = gBudgetEquipType.Gov_Code
'   End If
   
'   frmEMSS128.Show vbModal, Me
'
''getdata[
'
'   If Not frmEMSS128.SelectCancel Then
'      If frmEMSS128.DOH_ID <> "" Then
'         mEmRepair.DOH_ID = CLng(frmEMSS128.DOH_ID)
'      End If
'      txtDohNO.Text = CStr(mEmRepair.DOH_ID)
'      mEmRepair.DOH_NO = frmEMSS128.DOH_NO
'      txtDohNO.Text = mEmRepair.DOH_NO
'   End If
'
'   Call Unload(frmEMSS128)
'   Set frmEMSS128 = Nothing
   
   Dim frm As frmEMSS128
   Set frm = New frmEMSS128
   Load frm
   frm.Show vbModal
   If Not frm.SelectCancel Then
      If frm.DOH_ID <> "" Then
         mEmRepair.DOH_ID = CLng(frm.DOH_ID)
         m_dosposal_date = ThaiDate(frm.DISPOSAL_DATE)
      End If
      mEmRepair.DOH_NO = frm.DOH_NO
      lost_focus_doh_no = ""
      txtDohNO.Text = mEmRepair.DOH_NO
      lost_focus_doh_no = txtDohNO.Text
   End If
   
       ']
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyViewClick")
   Err.Raise gErrhandler.LastErrNo, "MyViewClick", gErrhandler.LastErrMsg
End Sub


Private Sub cmdView1_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   Call MySeachClick
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdView1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub dateData_GotFocus()
On Error GoTo ErrHandle
   If dateData.Text <> gConstMskDate Then
      mLock.UnlockUI
      Call SetHighLightMaskEdBox(dateData)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "dateData_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'-------------------------------------------------------------------------------------------------
'                                           Form_Event
'-------------------------------------------------------------------------------------------------
Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If


   frmMain.cStatusBar1.FormNo = mSCREEN_NO
   frmMain.lblScreenName.Caption = FORM_TITLE

   If on_first_load Then
'      mLock.UnlockUI
'      txtDocNo.SetFocus
      on_first_load = False
      If Not GetEmRepairType Then
         cmdAdd.Enabled = False
         cmdSearch.Enabled = False
         txtDocNo.Enabled = False
         mLock.UnlockUI
         cmdExit.SetFocus
         Exit Sub
      End If
      mEmRepairOld.REPAIR_TYPE_NAME = txtRepairTypeName.Text
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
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
  
   on_first_load = True
   
   mSCREEN_NO = SCREEN_ID & "-" & gCurrBudgetEquipType
   Me.tag = mSCREEN_NO
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   cmdView.tag = "ADD"
   cmdView1.tag = "SEARCH"
      
   Call InitForm_Style(Me, True, True)
   cmdDate.Picture = LoadResPicture("CALENDAR", 0)
   Set m_colClsEmRepair = New Collection
   iMode = Initial
   KeyPreview = True
   
   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then
      txtDohNO.Mask = gConstMachineMask9
   Else
      txtDohNO.Mask = gConstMachineMask8
   End If
  
   mOld_Doc_no = ""
  
   Call InitForm_Style(Me, , True)
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   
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

Private Sub Form_Unload(CANCEL As Integer)
On Error GoTo ErrHandle
   Set mLock = Nothing
   Set m_colClsEmRepair = Nothing
   Set m_colClsEmRepairOld = Nothing
   Set frmEMSS607 = Nothing
   frmMainMenu.Show
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAmount_GotFocus()
On Error GoTo ErrHandle
   If txtAmount.Text <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtAmount)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAmount_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAmount_LostFocus()
On Error GoTo ErrHandle
Dim strTemp As String

'   If Trim$(txtAmount.Text) <> "" Then
'      If Not CheckNumberFloating(txtAmount.Text, "9999999999999999.99") Then
'         Call MsgBox(GetMsg(Invalid_Data, lblData(4).Caption, "[ตัวเลขทศนิยม 16,2]"), vbExclamation, MSG_TITLE_EXCLAMATION)
'         mLock.UnlockUI
'         txtAmount.SetFocus
'         GoTo BEFORE_EXIT
'      Else
'         txtAmount.Text = Format_Number(Trim$(txtAmount.Text), 2, True)
'      End If
'   End If

'    If Not IsNumeric(txtAmount.Text) Then
'      Call GetResMsg(0, GetMsg(Invalid_Data, "จำนวนเงิน", "กรุณาระบุแต่ตัวเลข"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'      mLock.UnlockUI
'      txtAmount.Enabled = True
'      txtAmount.SetFocus
'      GoTo BEFORE_EXIT
'   End If
'
   strTemp = Trim$(txtAmount.Text)
   strTemp = Format_Number(strTemp, 2, True)
   If Len(strTemp) <= 12 Then
      txtAmount.Text = Format_Number(Trim$(txtAmount.Text), 2, True)
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAmount_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Sub txtDesc_GotFocus()
On Error GoTo ErrHandle
   If txtDesc.Text <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtDesc)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDesc_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocNo_Change()
On Error GoTo ErrHandle
   If (lost_focus_doc_no <> "" And (iMode <> Add And iMode <> edit)) Then
      lost_focus_doc_no = ""
      mOld_Doc_no = ""
      'Call ClearField
      Call ClearField_Except("txtDocNo")
      mEmRepair.DOC_NO = ""
      mEmRepair.DOH_ID = ""
      iMode = Initial
      Call SetMode(Me, iMode)
      Call SetButton(iMode)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocNo_GotFocus()
On Error GoTo ErrHandle
   If txtDocNo.Text <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtDocNo)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'------------------------------------------------------------------------------------------------
'                                           Textbox_Event
'------------------------------------------------------------------------------------------------
Private Sub txtDocNo_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If KeyAscii = 13 And iMode <> Add And iMode <> edit Then
   
      If Not CheckKeyPress_Permission(cmdView1.tag, KeyAscii) Then
         GoTo BEFORE_EXIT
      End If
   
      If Trim$(txtDocNo.Text) = "" Then
            iMode = Initial
            Call SetMode(Me, iMode)
            Call SetButton(iMode)
            Call ClearField
            Call ClearData
            mLock.UnlockUI
            If txtDocNo.Enabled And txtDocNo.Visible Then
               txtDocNo.SetFocus
            End If
            GoTo BEFORE_EXIT
      Else
            If Trim$(mOld_Doc_no) <> Trim$(txtDocNo.Text) Then
                If Not GetData() Then
                   iMode = Initial
                   Call SetMode(Me, iMode)
                   Call SetButton(iMode)
                   Call ClearField_Except("txtDocNo")
                   Call ClearData
                   mLock.UnlockUI
                   If txtDocNo.Enabled And txtDocNo.Visible Then
                      txtDocNo.SetFocus
                   End If
                   mOld_Doc_no = ""
                   GoTo BEFORE_EXIT
                Else
                   Call LoadAll
                   iMode = Ready
                   Call SetMode(Me, iMode)
                   Call SetButton(iMode)
                   mOld_Doc_no = Trim$(txtDocNo.Text)
                End If
            End If
      End If
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'##################################################################################################
'#####  Process Function  #####  Process Function  #####  Process Function  #####  Process Function
'##################################################################################################
Private Sub ClearData()
On Error GoTo ErrHandle
   Set m_colClsEmRepair = Nothing
   Set m_colClsEmRepairOld = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearData")
   Err.Raise gErrhandler.LastErrNo, "ClearData", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control
   lost_focus_doc_no = ""
   lost_focus_doh_no = ""
   For Each obj In Me
      If (TypeOf obj Is SmartTextBox) Then
         obj.Text = ""
      End If
   Next obj
   dateData.Text = "__/__/____"
   txtAmount.Text = ""
   txtRepairTypeName.Text = mEmRepairOld.REPAIR_TYPE_NAME
   txtDohNO.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField_Except(TEMP_TEXT As String)
On Error GoTo ErrHandle
Dim obj As control
   lost_focus_doc_no = ""
   lost_focus_doh_no = ""
   For Each obj In Me
      If (TypeOf obj Is SmartTextBox) And obj.Name <> TEMP_TEXT Then
         obj.Text = ""
      End If
   Next obj
   dateData.Text = "__/__/____"
   txtAmount.Text = ""
   txtRepairTypeName.Text = mEmRepairOld.REPAIR_TYPE_NAME
   txtDohNO.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField_Except")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub LoadAll()
On Error GoTo ErrHandle
'   If m_colClsEmRepair Is Nothing Then
'      GoTo BEFORE_EXIT
'   Else
'      If Not m_colClsEmRepair.count > 0 Then
'         GoTo BEFORE_EXIT
'      End If
'   End If
   lost_focus_doc_no = ""
   txtDocNo.Text = mEmRepair.DOC_NO
   lost_focus_doc_no = txtDocNo.Text
   dateData.Text = mEmRepair.doc_date
   txtRepairTypeName.Text = "[" & mEmRepair.REPAIR_TYPE_CODE & "]" & mEmRepair.REPAIR_TYPE_NAME
   lost_focus_doh_no = ""
   txtDohNO.Text = mEmRepair.DOH_NO
   lost_focus_doh_no = txtDohNO.Text
   txtAmount.Text = CStr(Format(mEmRepair.amount, "#,###.00"))
   txtDesc.Text = mEmRepair.DESCRIPTION
   txtRemark.Text = mEmRepair.REMARK
   txtUserCreate.Text = mEmRepair.CREATE_USER
   txtDateCreate.Text = mEmRepair.CREATE_DATETIME
   txtUserModify.Text = mEmRepair.UPDATE_USER
   txtDateModify.Text = mEmRepair.UPDATE_DATETIME
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadAll")
   Err.Raise gErrhandler.LastErrNo, "LoadAll", gErrhandler.LastErrMsg
End Sub

Private Sub SetButton(p_iActMode As Enum_ScrMode)
On Error GoTo ErrHandle
Dim obj As control
   Select Case p_iActMode
      Case Initial
         'CommandButton
         cmdView.Enabled = False
         cmdDate.Enabled = False
         'Textbox
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               obj.Locked = True
            End If
         Next obj
         txtDocNo.Locked = False
         txtDohNO.Enabled = False
         'Date
         dateData.Enabled = False
         cmdView1.Enabled = cBoolTag(cmdSearch.tag)
      Case Add
         'CommandButton
         cmdView.Enabled = cBoolTag(cmdView.tag)
         cmdDate.Enabled = True
         'Textbox
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               obj.Locked = False
            End If
         Next obj
         txtDohNO.Enabled = True
         txtRepairTypeName.Locked = True
'         If Not txtDocNo.Locked And txtDocNo.Visible Then
'            txtDocNo.SetFocus
'         End If
         
         'Date
         dateData.Enabled = True
         cmdView1.Enabled = False
      Case edit
         'CommandButton
         cmdView.Enabled = cBoolTag(cmdView.tag)
         cmdDate.Enabled = True
         'Textbox
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               obj.Locked = False
            End If
         Next obj
         txtDohNO.Enabled = True
         txtRepairTypeName.Locked = True
         txtDocNo.Locked = False
         txtAmount.Locked = False
         txtRemark.Locked = False
'         If Not txtDocNo.Locked And txtDocNo.Visible Then
'            txtDocNo.SetFocus
'         End If
         'Date
         dateData.Enabled = True
         txtRemark.Enabled = True
         cmdView1.Enabled = False
      Case Ready
         cmdView.Enabled = False
         cmdDate.Enabled = False
         'Textbox
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               obj.Locked = True
            End If
         Next obj
         
         txtDocNo.Locked = False
         txtDohNO.Enabled = False
         'Date
         dateData.Enabled = False
         cmdView1.Enabled = cBoolTag(cmdSearch.tag)
   End Select
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetButton")
   Err.Raise gErrhandler.LastErrNo, "SetButton", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
Dim o_EmRepair As clsEmergencyRepair
Dim strTemp As String
'   Set o_EmRepair = New clsEmergencyRepair
   ValidateData = False
'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@
'@@@@@  Check Null  @@@@@  Check Null  @@@@@  Check Null  @@@@@  Check Null  @@@@@  Check Null  @
'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@
   If Trim$(txtDocNo.Text) = "" Then
      Call MsgBox(GetMsg(Missing_Data, lblData(0).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtDocNo.SetFocus
      GoTo BEFORE_EXIT
   End If
     
   If Trim$(dateData.Text) = gConstMskDate Then
      Call MsgBox(GetMsg(Missing_Data, lblData(1).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If dateData.Enabled Then
         dateData.SetFocus
      End If
      GoTo BEFORE_EXIT
   Else
      If Not Validate_Date_MaskEd(dateData, lblData(1).Caption, True) Then
         mLock.UnlockUI
         If dateData.Enabled Then
            dateData.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      If m_dosposal_date <> "" Then
         If DateCompare(dateData.Text, m_dosposal_date) <= 0 Then
            Call GetResMsg(0, "ข้อมูล  วันที่เอกสาร ต้อง น้อยกว่า วันที่จำหน่าย โปรดระบุใหม่", , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If dateData.Enabled Then
               dateData.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      End If
   End If
   
'   If Trim$(txtRepairTypeName.Text) = "" Then
'      Call MsgBox(GetMsg(Missing_Data, lblData(2).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
'      GoTo BEFORE_EXIT
'   End If
   If Trim$(txtDohNO.Text) = "" Then
      Call MsgBox(GetMsg(Missing_Data, lblData(3).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtDohNO.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(mEmRepair.DOH_ID) = "" Then
      Call MsgBox(GetMsg(Missing_Data, "DOH_ID"), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtDohNO.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(txtAmount.Text) = "" Then
      Call MsgBox(GetMsg(Missing_Data, lblData(4).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtAmount.SetFocus
      GoTo BEFORE_EXIT
   ElseIf Not IsNumeric(txtAmount.Text) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "จำนวนเงิน", "กรุณาระบุแต่ตัวเลข"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtAmount.Enabled = True
      txtAmount.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   strTemp = Trim$(txtAmount.Text)
   strTemp = Format_Number(strTemp, 2, True)
   If Len(strTemp) > 12 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "จำนวนเงิน", " [ตัวเลขทศนิยม 7,2]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtAmount.Enabled = True
      txtAmount.SetFocus
      GoTo BEFORE_EXIT
   End If
      
'   If Not CheckNumberFloating(txtAmount.Text, gConstFormat_16Digit) Then
'         Call GetResMsg(0, GetMsg(Invalid_Data, "จำนวนเงิน", " [ตัวเลขทศนิยม 14,2]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'         mLock.UnlockUI
'         txtAmount.SetFocus
'         GoTo BEFORE_EXIT
'   End If
   
   If Trim$(txtDesc.Text) = "" Then
      Call MsgBox(GetMsg(Missing_Data, lblData(6).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtDesc.SetFocus
      GoTo BEFORE_EXIT
   End If
'   If Len(txtDohNO.Text) <> 9 Then
'      Call MsgBox(GetMsg(Missing_Data, lblData(3).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
'      GoTo BEFORE_EXIT
'   End If
'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@
'@@@@@  Store Data  @@@@@  Store Data  @@@@@  Store Data  @@@@@  Store Data  @@@@@  Store Data  @
'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@
'   If iMode = Edit Then
'      o_EmRepair.EmRepairID = m_colClsEmRepairOld.Item(1).EmRepairID
'   End If
'   o_EmRepair.BudgetType = gBudget_Type
'   o_EmRepair.DOHNO = Trim$(txtDohNO.Text)
'   o_EmRepair.RepairTypeID = Trim$(txtRepairTypeID.Text)
'   o_EmRepair.DocNo = Trim$(txtDocNo.Text)
'   o_EmRepair.DocDate = Trim$(dateData.Text)
'   o_EmRepair.AMOUNT = Trim$(txtAmount.Text)
'   o_EmRepair.Desc = Trim$(txtDesc.Text)
'   o_EmRepair.REMARK = Trim$(txtRemark.Text)
'   m_colClsEmRepair.Add o_EmRepair
'------------------------------------------------------------------------------------------------
   ValidateData = True
BEFORE_EXIT:
   Set o_EmRepair = Nothing
   Exit Function
ErrHandle:
   Set o_EmRepair = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

''################################################################################################
''#####  Call Service Function  #####  Call Service Function  #####  Call Service Function  ######
''################################################################################################
Private Function AddData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim lngOutCode As Long
Dim sType As String, sDOH As String, sRTypeID As String, sDocNo As String
Dim sDocDate As String, sAmount As String, sDesc As String
Dim sMark As String
Dim sData As String
   AddData = False

   sType = gCurrBudgetType
   sDOH = mEmRepair.DOH_ID
   sRTypeID = mEmRepair.REPAIR_TYPE_ID
   sDocNo = Trim$(txtDocNo.Text)
   sDocDate = DateDMY2YMD(dateData.Text)
   sAmount = Format_Number(Trim$(txtAmount.Text), 2, False)
   sDesc = Trim$(txtDesc.Text)
   sMark = Trim$(txtRemark.Text)

   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", sType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DOH_ID", sDOH) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "REPAIR_TYPE_ID", sRTypeID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DOC_NO", sDocNo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DOC_DATE", sDocDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "AMOUNT", sAmount) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DESCRIPTION", sDesc) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "REMARK", sMark) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
      
'    If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   lngOutCode = gSASc.CallService("E6_InsEmRepair", pSASD, CALL_SERVICE_TIMEOUT)
'   If lngOutCode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E6_InsEmRepair" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSASc, "E6_InsEmRepair", pSASD, lngOutCode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Insert(gSASc, lngOutCode) Then GoTo BEFORE_EXIT
   
   
   AddData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddData")
   Err.Raise gErrhandler.LastErrNo, "AddData", gErrhandler.LastErrMsg
End Function

Private Function EditData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim lngOutCode As Long
Dim sDOH As String, sDocNo As String
Dim sDocDate As String, sAmount As String, sDesc As String
Dim sMark As String
Dim sID As String
Dim sData As String
Dim sRepairTypeID As String
Dim pCode As String
Dim pMsg As String
Dim pMsgDetail As String


   EditData = False
   
'   sID = mEmRepair.EM_REPAIR_ID
'   sDOH = mEmRepair.DOH_ID
'   sDocNo = mEmRepair.DOC_NO
'   sDocDate = mEmRepair.DOC_DATE
'   sAmount = mEmRepair.AMOUNT
'   sDesc = mEmRepair.DESCRIPTION
'   sMark = mEmRepair.REMARK

   sID = mEmRepair.EM_REPAIR_ID
   sDOH = mEmRepair.DOH_ID
   sDocNo = Trim$(txtDocNo.Text)
   sDocDate = DateDMY2YMD(dateData.Text)
   sAmount = Format_Number(Trim$(txtAmount.Text), 2, False)
   sDesc = Trim$(txtDesc.Text)
   sMark = Trim$(txtRemark.Text)
   sRepairTypeID = mEmRepair.REPAIR_TYPE_ID
   
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "EM_REPAIR_ID", sID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DOH_ID", sDOH) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DOC_NO", sDocNo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DOC_DATE", sDocDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "AMOUNT", sAmount) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DESCRIPTION", sDesc) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "REMARK", sMark) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "REPAIR_TYPE_ID", sRepairTypeID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
'    If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   If Not CallService(gSASc, "E6_UpdEmRepair", pSASD, lngOutCode, CALL_SERVICE_TIMEOUT) Then
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSASc, "E6_UpdEmRepair", pSASD, lngOutCode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT
   
   pCode = gSASc.SASDGetValue(lngOutCode, "RET_CODE")
   pMsg = gSASc.SASDGetValue(lngOutCode, "RET_MSG")
   pMsgDetail = gSASc.SASDGetValue(lngOutCode, "RET_MSG_TH")
   If pCode = RET_DUPLICATE_DATA Then
      gDetail = pMsg
      MsgBox GetMsg(Duplicate_Data, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL
      GoTo BEFORE_EXIT
   Else
      If Not SASDShow_Return_Update(gSASc, lngOutCode) Then GoTo BEFORE_EXIT
   End If
   
   txtUserModify.Text = gSASc.SASDGetValue(lngOutCode, "UPDATE_USER")
   txtDateModify.Text = ThaiDate(gSASc.SASDGetValue(lngOutCode, "UPDATE_DATETIME"))
   
   EditData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EditData")
   Err.Raise gErrhandler.LastErrNo, "EditData", gErrhandler.LastErrMsg
End Function

Private Function DeleteData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim lngOutCode As Long
   Dim sID As String
   Dim sOrgID As String
   Dim sBudgetEquipType As String
   Dim sDocDate As String
   Dim sData As String

   DeleteData = False
   
   sID = mEmRepair.EM_REPAIR_ID
   sOrgID = gUser.Org_ID
   sBudgetEquipType = gCurrBudgetEquipType
   sDocDate = DateDMY2YMD(dateData.Text)
   
   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "EM_REPAIR_ID", sID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", sOrgID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", sBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DOC_DATE", sDocDate) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSASc, "E6_DelEmRepair", pSASD, lngOutCode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Delete(gSASc, lngOutCode) Then
      GoTo BEFORE_EXIT
   End If
   DeleteData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   Err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function


Private Function GetData() As Boolean
On Error GoTo ErrHandle

Dim pSASD As Long
Dim o_EmRepair As clsEmergencyRepair
Dim lngOutCode As Long
Dim sDocNo As String
Dim sBudget_Type As String
Dim sOrg_ID As String


   GetData = False
   
   sDocNo = Trim$(txtDocNo.Text)
   sBudget_Type = gCurrBudgetEquipType
   sOrg_ID = gUser.Org_ID
   
   pSASD = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DOC_NO", sDocNo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", sBudget_Type) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", sOrg_ID) Then GoTo BEFORE_EXIT
'    If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   If Not CallService(gSASc, "E6_GetEmRepair", pSASD, lngOutCode, CALL_SERVICE_TIMEOUT) Then
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSASc, "E6_GetEmRepair", pSASD, lngOutCode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Get(gSASc, lngOutCode) Then
      GoTo BEFORE_EXIT
   End If
   
   'Output Data
'   Set o_EmRepair = New clsEmergencyRepair
'   Set m_colClsEmRepair = Nothing
'   Set m_colClsEmRepair = New Collection
   
   mEmRepair.EM_REPAIR_ID = gSASc.SASDGetValue(lngOutCode, "EM_REPAIR_ID[0]")
   mEmRepair.Org_ID = gSASc.SASDGetValue(lngOutCode, "ORG_ID[0]")
   mEmRepair.BUDGET_TYPE = gSASc.SASDGetValue(lngOutCode, "BUDGET_TYPE[0]")
   mEmRepair.DOH_ID = gSASc.SASDGetValue(lngOutCode, "DOH_ID[0]")
   mEmRepair.DOH_NO = gSASc.SASDGetValue(lngOutCode, "DOH_NO[0]")
   
   mEmRepair.REPAIR_TYPE_ID = gSASc.SASDGetValue(lngOutCode, "REPAIR_TYPE_ID[0]")
   mEmRepair.REPAIR_TYPE_CODE = gSASc.SASDGetValue(lngOutCode, "REPAIR_TYPE_CODE[0]")
   mEmRepair.REPAIR_TYPE_NAME = gSASc.SASDGetValue(lngOutCode, "REPAIR_TYPE_NAME[0]")
   mEmRepair.DOC_NO = gSASc.SASDGetValue(lngOutCode, "DOC_NO[0]")
   mEmRepair.doc_date = UserDateToThai(gSASc.SASDGetValue(lngOutCode, "DOC_DATE[0]"))
   mEmRepair.amount = gSASc.SASDGetValue(lngOutCode, "AMOUNT[0]")
   mEmRepair.DESCRIPTION = gSASc.SASDGetValue(lngOutCode, "DESCRIPTION[0]")
   
   mEmRepair.REMARK = gSASc.SASDGetValue(lngOutCode, "REMARK[0]")
   mEmRepair.CREATE_USER = gSASc.SASDGetValue(lngOutCode, "CREATE_USER[0]")
   mEmRepair.CREATE_DATETIME = UserDateToThai(gSASc.SASDGetValue(lngOutCode, "CREATE_DATETIME[0]"))
   mEmRepair.UPDATE_USER = gSASc.SASDGetValue(lngOutCode, "UPDATE_USER[0]")
   mEmRepair.UPDATE_DATETIME = UserDateToThai(gSASc.SASDGetValue(lngOutCode, "UPDATE_DATETIME[0]"))
     
'   o_EmRepair.EmRepairID = gSASc.SASDGetValue(lngOutCode, "EM_REPAIR_ID[0]")
'   o_EmRepair.OrgID = gSASc.SASDGetValue(lngOutCode, "ORG_ID[0]")
'   o_EmRepair.BudgetType = gSASc.SASDGetValue(lngOutCode, "BUDGET_TYPE[0]")
'   o_EmRepair.DOHNO = gSASc.SASDGetValue(lngOutCode, "DOH_NO[0]")
'   o_EmRepair.RepairTypeID = gSASc.SASDGetValue(lngOutCode, "REPAIR_TYPE_NAME[0]")
'   o_EmRepair.DocNo = gSASc.SASDGetValue(lngOutCode, "DOC_NO[0]")
'   o_EmRepair.DocDate = gSASc.SASDGetValue(lngOutCode, "DOC_DATE[0]")
'   o_EmRepair.AMOUNT = gSASc.SASDGetValue(lngOutCode, "AMOUNT[0]")
'   o_EmRepair.Desc = gSASc.SASDGetValue(lngOutCode, "DESCRIPTION[0]")
'   o_EmRepair.REMARK = gSASc.SASDGetValue(lngOutCode, "REMARK[0]")
'   o_EmRepair.CrUser = gSASc.SASDGetValue(lngOutCode, "CREATE_USER[0]")
'   o_EmRepair.CrDate = gSASc.SASDGetValue(lngOutCode, "CREATE_DATETIME[0]")
'   o_EmRepair.UUser = gSASc.SASDGetValue(lngOutCode, "UPDATE_USER[0]")
'   o_EmRepair.UDate = gSASc.SASDGetValue(lngOutCode, "UPDATE_DATETIME[0]")
'   Call m_colClsEmRepair.Add(o_EmRepair)

   GetData = True
   Call gSASc.SASDFree(pSASD)
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Function GetEmRepairType() As Boolean
On Error GoTo ErrHandle


Dim pSASD As Long
Dim lngOutCode As Long


   GetEmRepairType = False
  
   pSASD = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   If Not CallService(gSASc, "E6_GetEmRepairType", pSASD, lngOutCode, CALL_SERVICE_TIMEOUT) Then
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSASc, "E6_GetEmRepairType", pSASD, lngOutCode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Get(gSASc, lngOutCode) Then
      GoTo BEFORE_EXIT
   End If
   
   mEmRepair.REPAIR_TYPE_ID = gSASc.SASDGetValue(lngOutCode, "REPAIR_TYPE_ID[0]")
   mEmRepair.REPAIR_TYPE_CODE = gSASc.SASDGetValue(lngOutCode, "REPAIR_TYPE_CODE[0]")
   mEmRepair.REPAIR_TYPE_NAME = gSASc.SASDGetValue(lngOutCode, "REPAIR_TYPE_NAME[0]")
   
   txtRepairTypeName.Text = "[" & mEmRepair.REPAIR_TYPE_CODE & "]" & mEmRepair.REPAIR_TYPE_NAME
       
   GetEmRepairType = True
   Call gSASc.SASDFree(pSASD)
   

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetEmRepairType")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Sub Set_mEmRepair_Old()
On Error GoTo ErrHandle

   mEmRepairOld.EM_REPAIR_ID = mEmRepair.EM_REPAIR_ID
   mEmRepairOld.Org_ID = mEmRepair.Org_ID
   mEmRepairOld.BUDGET_TYPE = mEmRepair.BUDGET_TYPE
   mEmRepairOld.DOH_ID = mEmRepair.DOH_ID
   mEmRepairOld.DOH_NO = txtDohNO.Text
   mEmRepairOld.REPAIR_TYPE_ID = mEmRepair.REPAIR_TYPE_ID
   mEmRepairOld.REPAIR_TYPE_CODE = mEmRepair.REPAIR_TYPE_CODE
   mEmRepairOld.REPAIR_TYPE_NAME = Trim$(txtRepairTypeName.Text)
   mEmRepairOld.DOC_NO = txtDocNo.Text
   mEmRepairOld.doc_date = dateData.Text
   mEmRepairOld.amount = txtAmount.Text
   mEmRepairOld.DESCRIPTION = mEmRepair.DESCRIPTION
   mEmRepairOld.REMARK = txtRemark.Text
   mEmRepairOld.CREATE_USER = txtUserCreate.Text
   mEmRepairOld.CREATE_DATETIME = txtDateCreate.Text
   mEmRepairOld.UPDATE_USER = txtDateCreate.Text
   mEmRepairOld.UPDATE_DATETIME = txtDateModify.Text
   OldtxtDesc = txtDesc.Text

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Set_mEmRepair_Old")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub Get_mEmRepair_Old()
On Error GoTo ErrHandle


   mEmRepair.EM_REPAIR_ID = mEmRepairOld.EM_REPAIR_ID
   mEmRepair.Org_ID = mEmRepairOld.Org_ID
   mEmRepair.BUDGET_TYPE = mEmRepairOld.BUDGET_TYPE
   mEmRepair.DOH_ID = mEmRepairOld.DOH_ID
   txtDohNO.Text = mEmRepairOld.DOH_NO
   mEmRepair.REPAIR_TYPE_ID = mEmRepairOld.REPAIR_TYPE_ID
   mEmRepair.REPAIR_TYPE_CODE = mEmRepairOld.REPAIR_TYPE_CODE
   txtRepairTypeName.Text = mEmRepairOld.REPAIR_TYPE_NAME
   txtDocNo.Text = mEmRepairOld.DOC_NO
   If mEmRepairOld.doc_date = "" Then
      dateData.Text = "__/__/____"
   Else
      dateData.Text = mEmRepairOld.doc_date
   End If
   txtAmount.Text = mEmRepairOld.amount
   mEmRepair.DESCRIPTION = mEmRepairOld.DESCRIPTION
   txtRemark.Text = mEmRepairOld.REMARK
   txtUserCreate.Text = mEmRepairOld.CREATE_USER
   txtDateCreate.Text = mEmRepairOld.CREATE_DATETIME
   txtUserModify.Text = mEmRepairOld.UPDATE_USER
   txtDateModify.Text = mEmRepairOld.UPDATE_DATETIME
   txtDesc.Text = OldtxtDesc

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Get_mEmRepair_Old")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtDohNO_Change()
On Error GoTo ErrHandle
   If lost_focus_doh_no <> "" Then
      lost_focus_doh_no = ""
      If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then
         txtDohNO.Text = gConstMachineFormat9
      Else
         txtDohNO.Text = gConstMachineFormat8
      End If
      mEmRepair.DOH_ID = ""
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDohNO_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDohNO_GotFocus()
On Error GoTo ErrHandle
'   If txtDohNO.Text <> "" Then
'      mLock.UnlockUI
'      Call SetHighLightTextBox(txtDohNO)
'   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDohNO_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtDohNO_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle

   If KeyAscii = 13 Then
      If Trim$(txtDohNO.Text) <> "" Then
         If Not Get_DOH_NO Then
            GoTo BEFORE_EXIT
         End If
      End If
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDohNO_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function Get_DOH_NO() As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim sDOH_NO As String
Dim pCode As String
Dim pMsg As String
Dim pSASD As Long
Dim pMsgDetail As String
Dim rcode As Long

   Get_DOH_NO = False
      
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
      
   sDOH_NO = Trim$(txtDohNO.Text)
   
'###################################  CALL SERVICE  ####################################'
   If Not SASDAddVar(gSASc, pSASD, "DOH_NO", sDOH_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   
'    If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSASc, "E1_GetEquipNum", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSASc, rcode, , , True) Then
      GoTo BEFORE_EXIT
   End If
   
   'OUTPUT
   
   lost_focus_doh_no = ""
   mEmRepair.DOH_ID = gSASc.SASDGetValue(rcode, "DOH_ID")
   lost_focus_doh_no = Trim$(txtDohNO.Text)
   
   Get_DOH_NO = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Get_DOH_NO")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Sub txtRemark_GotFocus()
On Error GoTo ErrHandle
   If txtRemark.Text <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtRemark)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRemark_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub




