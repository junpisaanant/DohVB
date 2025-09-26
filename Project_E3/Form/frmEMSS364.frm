VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS364 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาใบสั่งจ่ายน้ำมัน พ.1-03 (จากคลังพัสดุ)"
   ClientHeight    =   5925
   ClientLeft      =   2985
   ClientTop       =   2220
   ClientWidth     =   10995
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5925
   ScaleWidth      =   10995
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   2205
      Left            =   70
      TabIndex        =   5
      Top             =   60
      Width           =   10800
      Begin VB.ComboBox cboStatus 
         Height          =   315
         Left            =   1305
         Style           =   2  'Dropdown List
         TabIndex        =   32
         Top             =   1800
         Width           =   2535
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   3
         Left            =   8205
         Style           =   1  'Graphical
         TabIndex        =   25
         Top             =   1440
         Width           =   315
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   2
         Left            =   6285
         Style           =   1  'Graphical
         TabIndex        =   24
         Top             =   1440
         Width           =   315
      End
      Begin VB.CommandButton cmdMachineNo 
         Caption         =   "..."
         Height          =   300
         Left            =   6645
         TabIndex        =   19
         Top             =   720
         Width           =   315
      End
      Begin VB.ComboBox cboReqType 
         Height          =   315
         Left            =   1320
         Style           =   2  'Dropdown List
         TabIndex        =   14
         Top             =   720
         Width           =   2205
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   0
         Left            =   6285
         Style           =   1  'Graphical
         TabIndex        =   7
         Top             =   360
         Width           =   315
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   1
         Left            =   8205
         Style           =   1  'Graphical
         TabIndex        =   6
         Top             =   360
         Width           =   315
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   9330
         TabIndex        =   1
         Top             =   600
         Width           =   1335
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   9330
         TabIndex        =   0
         Top             =   240
         Width           =   1335
      End
      Begin EMS.SmartTextBox txt05 
         Height          =   315
         Left            =   2130
         TabIndex        =   8
         Top             =   2265
         Width           =   4215
         _ExtentX        =   7435
         _ExtentY        =   556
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
      Begin EMS.SmartTextBox txtDocNo 
         Height          =   315
         Left            =   1320
         TabIndex        =   12
         Top             =   360
         Width           =   1905
         _ExtentX        =   3360
         _ExtentY        =   556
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
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   0
         Left            =   5130
         TabIndex        =   16
         Top             =   360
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
         Left            =   7050
         TabIndex        =   17
         Top             =   360
         Width           =   1125
         _ExtentX        =   1984
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtFrom 
         Height          =   315
         Left            =   1320
         TabIndex        =   22
         Top             =   1080
         Width           =   1905
         _ExtentX        =   3360
         _ExtentY        =   556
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
      Begin EMS.SmartTextBox txtTo 
         Height          =   315
         Left            =   5130
         TabIndex        =   23
         Top             =   1080
         Width           =   2025
         _ExtentX        =   3572
         _ExtentY        =   556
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
      Begin EMS.SmartTextBox txtF103No 
         Height          =   315
         Left            =   1320
         TabIndex        =   26
         Top             =   1470
         Width           =   1905
         _ExtentX        =   3360
         _ExtentY        =   556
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
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   2
         Left            =   5130
         TabIndex        =   27
         Top             =   1440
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
         Left            =   7050
         TabIndex        =   28
         Top             =   1440
         Width           =   1125
         _ExtentX        =   1984
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskMachineNo 
         Height          =   300
         Left            =   5130
         TabIndex        =   34
         Top             =   720
         Width           =   1485
         _ExtentX        =   2619
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   12
         Mask            =   "##-####-##-#"
         PromptChar      =   "_"
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "สถานะ"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   11
         Left            =   750
         TabIndex        =   33
         Top             =   1860
         Width           =   465
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   10
         Left            =   6810
         TabIndex        =   31
         Top             =   1440
         Width           =   180
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่จ่าย จาก"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   9
         Left            =   4140
         TabIndex        =   30
         Top             =   1440
         Width           =   900
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "ใบสั่งจ่ายเลขที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   7
         Left            =   270
         TabIndex        =   29
         Top             =   1440
         Width           =   990
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   6
         Left            =   4860
         TabIndex        =   21
         Top             =   1080
         Width           =   180
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "จาก"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   5
         Left            =   960
         TabIndex        =   20
         Top             =   1080
         Width           =   270
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเลขเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   2
         Left            =   3540
         TabIndex        =   18
         Top             =   720
         Width           =   1560
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "ประเภทการเบิก"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   8
         Left            =   150
         TabIndex        =   15
         Top             =   720
         Width           =   1110
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "ใบขอเบิกเลขที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   1
         Left            =   240
         TabIndex        =   13
         Top             =   353
         Width           =   1020
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่จัดทำ จาก"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   0
         Left            =   4020
         TabIndex        =   11
         Top             =   360
         Width           =   1005
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   3
         Left            =   6810
         TabIndex        =   10
         Top             =   360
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
         TabIndex        =   9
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
      Left            =   9660
      TabIndex        =   4
      Top             =   5445
      Width           =   1230
   End
   Begin GridEX20.GridEX grdData 
      Height          =   3030
      Left            =   60
      TabIndex        =   2
      Top             =   2325
      Width           =   10815
      _ExtentX        =   19076
      _ExtentY        =   5345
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
      FormatStyle(1)  =   "frmEMSS364.frx":0000
      FormatStyle(2)  =   "frmEMSS364.frx":015C
      FormatStyle(3)  =   "frmEMSS364.frx":020C
      FormatStyle(4)  =   "frmEMSS364.frx":02C0
      FormatStyle(5)  =   "frmEMSS364.frx":0398
      FormatStyle(6)  =   "frmEMSS364.frx":0450
      FormatStyle(7)  =   "frmEMSS364.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmEMSS364.frx":0550
   End
End
Attribute VB_Name = "frmEMSS364"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS364"
Private Const TITLE_NAME = "ค้นหาใบสั่งจ่ายน้ำมัน พ.1-03 (จากคลังพัสดุ)"
Private Const SCREEN_ID = "EMSS364"

Private Const CONST_COL_COUNT = 10

Private Const CONST_PETROL_REQ_ID = 0
Private Const CONST_DOC_NO = 1
Private Const CONST_DOC_DATE = 2
Private Const CONST_F103_NO = 3
Private Const CONST_F103_DATE = 4
Private Const CONST_REQ_TYPE = 5
Private Const CONST_DOH_NO = 6
Private Const CONST_FROM_ORG = 7
Private Const CONST_TO_USER = 8
Private Const CONST_CREATER_FLAG = 9

Private Const CONST_CREATER_FLAG_L = "L"
Private Const CONST_CREATER_FLAG_S = "S"

Private Const CONST_SERVICE_TYPE_A = "A"   'หน่วยบริการ
Private Const CONST_SERVICE_TYPE_B = "B"   'รถบริการ

Private mCArray As CGrdArray
Private mCGridEx As CGridEX

Private mDocNO As String
Private mDohId As String
Private mFlagSelected As Boolean
Private mLockStatusC As Boolean
Private mServiceType As String
Private mCreaterFlag As String
Private mF103No As String
Private mCarID As String

'###############################################
'##                                               Property                                                  ##
'###############################################

Public Property Get GetDocNo()
   GetDocNo = mDocNO
End Property

Public Property Get GetF103No()
   GetF103No = mF103No
End Property

Public Property Get GetFlagSelected()
   GetFlagSelected = mFlagSelected
End Property

Public Property Let LockStatusC(Flag As Boolean)
   mLockStatusC = Flag
End Property

Public Property Let servicetype(sType As String)
   mServiceType = sType
End Property

Public Property Let CreaterFlag(cFlag As String)
   mCreaterFlag = cFlag
End Property

Public Property Let CarID(id As String)
   mCarID = id
End Property

'###############################################
'##                                          Form Event                                                  ##
'###############################################

Private Sub Form_Load()
On Error GoTo ErrHandle

   Set mLock = New clsLockUI
   Call mLock.init(Me)
   
   Me.Caption = TITLE_NAME & " [" & SCREEN_ID & "]"
   mskMachineNo.Mask = GetDohMask
   Call InitForm_Style(Me, True, True)
   Call InitGrid
   Call SetTabIndex
   Call InitData
   
   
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
   Screen.MousePointer = vbDefault
   Set frmEMSS364 = Nothing
   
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

Private Sub cmdClear_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearField
   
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
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   mDocNO = mCArray(grdData.row, CONST_DOC_NO)
   mF103No = mCArray(grdData.row, CONST_F103_NO)
   mFlagSelected = True
   Unload Me
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdChoose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClose_Click()
On Error GoTo ErrHandle

   mFlagSelected = False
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

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle

    Call ClickCalendar(mskDate(Index))
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Click")
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdMachineNo_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim Frm As frmEMSS_301
   Set Frm = New frmEMSS_301
   Frm.show vbModal
   
   If Frm.gConfirm Then
      mDohId = Frm.gDOH_ID
      mskMachineNo.Text = Frm.gDOH_NO
   End If
   
   Unload Frm
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdMachineNo_Click")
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
   If Not SearchPetrolReq Then
      GoTo BEFORE_EXIT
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

'###############################################
'##                                     Common Event                                               ##
'###############################################

Private Sub grdData_DblClick()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If mCArray.ItemCount = 0 Then
      GoTo BEFORE_EXIT
   End If
   
   mDocNO = mCArray(grdData.row, CONST_DOC_NO)
   mF103No = mCArray(grdData.row, CONST_F103_NO)
   mFlagSelected = True
   Unload Me
   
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

'###############################################
'##                                         Sub & Function                                            ##
'###############################################

Private Sub InitData()
On Error GoTo ErrHandle
   
   Dim i As Integer
   
   cmdChoose.Enabled = False
   Screen.MousePointer = vbDefault
   
   For i = 0 To cmdDate.count - 1
       cmdDate(i).Picture = LoadResPicture("CALENDAR", 0)
   Next i
   
   cboReqType.Clear
   cboReqType.AddItem "ทั้งหมด"
   cboReqType.AddItem "เบิกลงเครื่องจักรกล"
   cboReqType.AddItem "เบิกเข้าหน่วยบริการหล่อลื่น"
   cboReqType.AddItem "เบิกเข้ารถบริการหล่อลื่น"
   cboReqType.listindex = 0
    
   If mServiceType = CONST_SERVICE_TYPE_A Then
      cboReqType.listindex = 2
      cboReqType.Enabled = False
   ElseIf mServiceType = CONST_SERVICE_TYPE_B Then
      cboReqType.listindex = 3
      cboReqType.Enabled = False
   End If
   
   cboStatus.Clear
   cboStatus.AddItem "ทั้งหมด"
   cboStatus.AddItem "จัดทำเอกสาร"
   cboStatus.AddItem "ส่งเบิกคลัง"
   cboStatus.AddItem "จ่ายแล้ว"
   cboStatus.AddItem "รับเข้าหน่วย/รถบริการหล่อลื่นแล้ว"
   cboStatus.listindex = 0
   
   If mLockStatusC Then
     cboStatus.listindex = 3
     cboStatus.Enabled = False
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitData")
   err.Raise gErrhandler.LastErrNo, "InitData", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle

   Dim Index As Integer
   Dim obj As control
   
   For Each obj In Me
      If Not TypeOf obj Is Label And Not TypeOf obj Is Frame Then
         obj.TabStop = True
      End If
   Next
   
   Index = 0
   txtDocNo.TabIndex = Index
   Index = Index + 1
   mskDate(0).TabIndex = Index
   Index = Index + 1
   cmdDate(0).TabIndex = Index
   Index = Index + 1
   mskDate(1).TabIndex = Index
   Index = Index + 1
   cmdDate(1).TabIndex = Index
   Index = Index + 1
   cboReqType.TabIndex = Index
   Index = Index + 1
   mskMachineNo.TabIndex = Index
   Index = Index + 1
   cmdMachineNo.TabIndex = Index
   Index = Index + 1
   txtFrom.TabIndex = Index
   Index = Index + 1
   txtTo.TabIndex = Index
   Index = Index + 1
   txtF103No.TabIndex = Index
   Index = Index + 1
   mskDate(2).TabIndex = Index
   Index = Index + 1
   cmdDate(2).TabIndex = Index
   Index = Index + 1
   mskDate(3).TabIndex = Index
   Index = Index + 1
   cmdDate(3).TabIndex = Index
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
   err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Function SearchPetrolReq() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim i As Integer
   Dim lngRowCount As Long
   Dim lngColCount As Long
   Dim strDOH_NO As String
   
   Dim pData() As String
   Dim aStart() As Long
   Dim aString() As String
   Dim aEof() As Boolean

   SearchPetrolReq = False
   
   strServiceName = "E7_LstPetrolReq"
   
   mCArray.Clear
   mCGridEx.Rebind

   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   'Add Var
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", gCurrBudgetType) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "DOC_NO", Trim$(txtDocNo.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Trim$(mskDate(0).Text) <> gConstMskDate Then
      If Not SASDAddVar(gSASc, lngSin, "F_DOC_DATE", DateDMY2YMD(mskDate(0).Text)) Then
         GoTo BEFORE_EXIT
      End If
   End If
   If Trim$(mskDate(1).Text) <> gConstMskDate Then
      If Not SASDAddVar(gSASc, lngSin, "T_DOC_DATE", DateDMY2YMD(mskDate(1).Text)) Then
         GoTo BEFORE_EXIT
      End If
   End If
   If Not SASDAddVar(gSASc, lngSin, "REQ_TYPE", EncodeReqType(cboReqType.listindex)) Then
      GoTo BEFORE_EXIT
   End If
   
   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then
      If Trim$(mskMachineNo.Text) <> gConstMachineFormat9 And mDohId <> "" Then
         If Not SASDAddVar(gSASc, lngSin, "DOH_ID", Trim$(mDohId)) Then
            GoTo BEFORE_EXIT
         End If
      End If
   Else
      If Trim$(mskMachineNo.Text) <> gConstMachineFormat8 And mDohId <> "" Then
         If Not SASDAddVar(gSASc, lngSin, "DOH_ID", Trim$(mDohId)) Then
            GoTo BEFORE_EXIT
         End If
      End If
   End If
   

   If Not SASDAddVar(gSASc, lngSin, "FROM_ORG", Trim$(txtFrom.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "TO_USER", Trim$(txtTo.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "F103_NO", Trim$(txtF103No.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Trim$(mskDate(2).Text) <> gConstMskDate Then
      If Not SASDAddVar(gSASc, lngSin, "F_F103_DATE", DateDMY2YMD(mskDate(2).Text)) Then
         GoTo BEFORE_EXIT
      End If
   End If
   If Trim$(mskDate(3).Text) <> gConstMskDate Then
      If Not SASDAddVar(gSASc, lngSin, "T_F103_DATE", DateDMY2YMD(mskDate(3).Text)) Then
         GoTo BEFORE_EXIT
      End If
   End If
   If Not SASDAddVar(gSASc, lngSin, "STATUS", EncodeStatus(cboStatus.listindex)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "CREATER_FLAG", mCreaterFlag) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "CAR_ID", mCarID) Then
      GoTo BEFORE_EXIT
   End If

   
   'Call Service
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_List(gSASc, lngSout, lngRetCode, strRetMsg, True) Then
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
   
   aString(CONST_PETROL_REQ_ID) = SASDGetValue(gSASc, lngSout, "PETROL_REQ_ID")
   aString(CONST_DOC_NO) = SASDGetValue(gSASc, lngSout, "DOC_NO")
   aString(CONST_DOC_DATE) = SASDGetValue(gSASc, lngSout, "DOC_DATE")
   aString(CONST_F103_NO) = SASDGetValue(gSASc, lngSout, "F103_NO")
   aString(CONST_F103_DATE) = SASDGetValue(gSASc, lngSout, "F103_DATE")
   aString(CONST_REQ_TYPE) = SASDGetValue(gSASc, lngSout, "REQ_TYPE")
   aString(CONST_DOH_NO) = SASDGetValue(gSASc, lngSout, "DOH_NO")
   aString(CONST_FROM_ORG) = SASDGetValue(gSASc, lngSout, "FROM_ORG")
   aString(CONST_TO_USER) = SASDGetValue(gSASc, lngSout, "TO_USER")
   aString(CONST_CREATER_FLAG) = SASDGetValue(gSASc, lngSout, "CREATER_FLAG")
   
   For i = 0 To lngRowCount - 1
   
      pData(CONST_PETROL_REQ_ID) = GetParam(aString(CONST_PETROL_REQ_ID), aStart(CONST_PETROL_REQ_ID), aEof(CONST_PETROL_REQ_ID))
      pData(CONST_DOC_NO) = GetParam(aString(CONST_DOC_NO), aStart(CONST_DOC_NO), aEof(CONST_DOC_NO))
      pData(CONST_DOC_DATE) = UserDateToThai(GetParam(aString(CONST_DOC_DATE), aStart(CONST_DOC_DATE), aEof(CONST_DOC_DATE)))
      pData(CONST_F103_NO) = GetParam(aString(CONST_F103_NO), aStart(CONST_F103_NO), aEof(CONST_F103_NO))
      pData(CONST_F103_DATE) = UserDateToThai(GetParam(aString(CONST_F103_DATE), aStart(CONST_F103_DATE), aEof(CONST_F103_DATE)))
      pData(CONST_REQ_TYPE) = GetParam(aString(CONST_REQ_TYPE), aStart(CONST_REQ_TYPE), aEof(CONST_REQ_TYPE))
      strDOH_NO = GetParam(aString(CONST_DOH_NO), aStart(CONST_DOH_NO), aEof(CONST_DOH_NO))
      If strDOH_NO = "" Then
         pData(CONST_DOH_NO) = ""
      Else
         pData(CONST_DOH_NO) = Format_Machine(strDOH_NO)
      End If
      pData(CONST_FROM_ORG) = GetParam(aString(CONST_FROM_ORG), aStart(CONST_FROM_ORG), aEof(CONST_FROM_ORG))
      pData(CONST_TO_USER) = GetParam(aString(CONST_TO_USER), aStart(CONST_TO_USER), aEof(CONST_TO_USER))
      pData(CONST_CREATER_FLAG) = GetParam(aString(CONST_CREATER_FLAG), aStart(CONST_CREATER_FLAG), aEof(CONST_CREATER_FLAG))

      If Not mCArray.Add(pData) Then
         GoTo BEFORE_EXIT
      End If
   Next i
   
   mCGridEx.Rebind
   
   If mCArray.ItemCount > 0 Then
      cmdChoose.Enabled = True
   Else
      cmdChoose.Enabled = False
   End If
   
   SearchPetrolReq = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "SearchPetrolReq")
   err.Raise gErrhandler.LastErrNo, "SearchPetrolReq", gErrhandler.LastErrMsg
End Function

Private Sub ClearField()
On Error GoTo ErrHandle

   Dim obj As control
            
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      End If
      If TypeOf obj Is MaskEdBox Then
         If obj.name = "mskMachineNo" Then
            If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then
                obj.Text = gConstMachineFormat9
            Else
                obj.Text = gConstMachineFormat8
            End If
         Else
            obj.Text = gConstMskDate
         End If
      End If
   Next
   
   mCArray.Clear
   mCGridEx.Rebind
   
   cmdChoose.Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub InitGrid()
On Error GoTo ErrHandle
   Dim i As Long
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   Set mCGridEx = New CGridEX
   Set mCArray = New CGrdArray
   
   Call Grid_Init_Default(grdData, False, False, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PETROL_REQ_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ขอเบิก", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จัดทำ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบสั่งจ่าย", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จ่าย", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทการเบิก", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จาก", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ถึง", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้จัดทำเอกสาร", 3, jgexAlignCenter)

   m_TotalWidth = 20

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)

   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   Call mCGridEx.Rebind

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True

BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
    err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function EncodeReqType(listindex As Integer) As String
On Error GoTo ErrHandle
  
   Select Case listindex
      Case 0
         'ทั้งหมด
         EncodeReqType = ""
      Case 1
         'เบิกลงเครื่องจักรกล
         EncodeReqType = "E"
      Case 2
         'เบิกเข้าหน่วยบริการ
         EncodeReqType = "L"
      Case 3
         'เบิกเข้ารถบริการฯ
         EncodeReqType = "C"
      Case Else
         EncodeReqType = ""
   End Select
  
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EncodeReqType")
   err.Raise gErrhandler.LastErrNo, "EncodeReqType", gErrhandler.LastErrMsg
End Function

Private Function EncodeStatus(listindex As Integer) As String
On Error GoTo ErrHandle
  
   Select Case listindex
      Case 0
         'ทั้งหมด
         EncodeStatus = ""
      Case 1
         'จัดทำเอกสาร
         EncodeStatus = "O"
      Case 2
         'ส่งเบิกคลัง
         EncodeStatus = "S"
      Case 3
         'จ่ายแล้ว
         EncodeStatus = "C"
      Case 4
         'รับเข้าหน่วย/รถบริการหล่อลื่นแล้ว
         EncodeStatus = "R"
      Case Else
         EncodeStatus = ""
   End Select
  
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EncodeReqType")
   err.Raise gErrhandler.LastErrNo, "EncodeReqType", gErrhandler.LastErrMsg
End Function

Private Function EncodeCreaterFlag(Index As Integer) As String
On Error GoTo ErrHandle

   Select Case Index
      Case 0
         'ทั้งหมด
         EncodeCreaterFlag = ""
      Case 1
         'หน่วยหล่อลื่น
         EncodeCreaterFlag = CONST_CREATER_FLAG_L
      Case 2
         'คลังพัสดุ
         EncodeCreaterFlag = CONST_CREATER_FLAG_S
      Case Else
         EncodeCreaterFlag = ""
   End Select

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeCreaterFlag")
   err.Raise gErrhandler.LastErrNo, "DecodeCreaterFlag", gErrhandler.LastErrMsg
End Function

Private Function DecodeCreaterFlag(code As String) As String
On Error GoTo ErrHandle

   Select Case code
      Case CONST_CREATER_FLAG_L
         DecodeCreaterFlag = "หน่วยหล่อลื่น"
      Case CONST_CREATER_FLAG_S
         DecodeCreaterFlag = "คลังพัสดุ"
      Case Else
         DecodeCreaterFlag = ""
   End Select

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeCreaterFlag")
   err.Raise gErrhandler.LastErrNo, "DecodeCreaterFlag", gErrhandler.LastErrMsg
End Function

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
   
   Dim obj As Object
   Dim blnRequireCondition As Boolean
   
   ValidateData = False
   
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         If Len(Trim$(obj.Text)) > 0 Then
            blnRequireCondition = True
         End If
      ElseIf TypeOf obj Is MaskEdBox Then
         If obj.name = "mskMachineNo" Then
            If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then
               If obj.Text <> gConstMachineFormat9 Then
                  blnRequireCondition = True
               End If
            Else
               If obj.Text <> gConstMachineFormat8 Then
                  blnRequireCondition = True
               End If
            End If
         Else
            If obj.Text <> gConstMskDate Then
               blnRequireCondition = True
            End If
         End If
      End If
   Next
   
   If Not blnRequireCondition Then
      MsgBox GetMsg(Require_Condition), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtDocNo.Enabled Then
         txtDocNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateMaskedDate(mskDate(0), "วันที่จัดทำ (จาก) ", False) Then
      GoTo BEFORE_EXIT
   End If
   
  If Not ValidateMaskedDate(mskDate(1), "วันที่จัดทำ (ถึง) ", False) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CheckDateFromTo(mskDate(0).Text, mskDate(1).Text, "วันที่จัดทำ (จาก)", "วันที่จัดทำ (ถึง)") Then
      Me.Enabled = True
      If mskDate(0).Enabled Then
         mskDate(0).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateMaskedDate(mskDate(2), "วันที่จ่าย (จาก) ", False) Then
      GoTo BEFORE_EXIT
   End If
   
  If Not ValidateMaskedDate(mskDate(3), "วันที่จ่าย (ถึง) ", False) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CheckDateFromTo(mskDate(2).Text, mskDate(3).Text, "วันที่จ่าย (จาก)", "วันที่จ่าย (ถึง)") Then
      Me.Enabled = True
      If mskDate(2).Enabled Then
         mskDate(2).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function ValidateMaskedDate(obj As MaskEdBox, name As String, Optional isRequire As Boolean = True) As Boolean
On Error GoTo ErrHandle
   
   ValidateMaskedDate = False
   
   If Not Validate_Date(obj.Text, isRequire, , name, , False) Then
      Me.Enabled = True
      If obj.Enabled And obj.Visible Then
         obj.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   ValidateMaskedDate = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateMaskedDate")
   err.Raise gErrhandler.LastErrNo, "ValidateMaskedDate", gErrhandler.LastErrMsg
End Function
