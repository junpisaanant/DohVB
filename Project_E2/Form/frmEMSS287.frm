VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS287 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "AWE"
   ClientHeight    =   8400
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   15360
   LinkTopic       =   "Form1"
   ScaleHeight     =   8400
   ScaleWidth      =   15360
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6795
      Left            =   0
      TabIndex        =   15
      Top             =   -90
      Width           =   11715
      Begin VB.CheckBox chkStatus 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ใช้งาน"
         ForeColor       =   &H00404040&
         Height          =   375
         Left            =   2400
         MaskColor       =   &H00FFFFFF&
         TabIndex        =   25
         Top             =   5880
         Width           =   1215
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   495
         Left            =   60
         TabIndex        =   16
         Top             =   6240
         Width           =   11535
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Index           =   0
            Left            =   600
            TabIndex        =   4
            TabStop         =   0   'False
            Top             =   135
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
            MaxValue        =   0
            MaxLength       =   32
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
         Begin EMS.SmartTextBox txtCreateDate 
            Height          =   315
            Left            =   3300
            TabIndex        =   5
            TabStop         =   0   'False
            Top             =   135
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   556
            Alignment       =   2
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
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
         Begin EMS.SmartTextBox txtUpdateUser 
            Height          =   315
            Left            =   6240
            TabIndex        =   6
            TabStop         =   0   'False
            Top             =   135
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
            MaxValue        =   0
            MaxLength       =   32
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
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9300
            TabIndex        =   7
            TabStop         =   0   'False
            Top             =   135
            Width           =   2175
            _ExtentX        =   3836
            _ExtentY        =   556
            Alignment       =   2
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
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
         Begin VB.Label Label6 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   255
            Left            =   5520
            TabIndex        =   20
            Top             =   180
            Width           =   735
         End
         Begin VB.Label Label5 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8340
            TabIndex        =   19
            Top             =   180
            Width           =   915
         End
         Begin VB.Label Label4 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2640
            TabIndex        =   18
            Top             =   180
            Width           =   855
         End
         Begin VB.Label Label2 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   255
            Left            =   60
            TabIndex        =   17
            Top             =   180
            Width           =   555
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   4335
         Left            =   240
         TabIndex        =   0
         Top             =   360
         Width           =   11175
         _ExtentX        =   19711
         _ExtentY        =   7646
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         PreviewRowLines =   3
         TabKeyBehavior  =   1
         HideSelection   =   2
         HeaderStyle     =   3
         MethodHoldFields=   -1  'True
         SelectionStyle  =   1
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         ColumnsCount    =   5
         Column(1)       =   "frmEMSS287.frx":0000
         Column(2)       =   "frmEMSS287.frx":013C
         Column(3)       =   "frmEMSS287.frx":0294
         Column(4)       =   "frmEMSS287.frx":03EC
         Column(5)       =   "frmEMSS287.frx":0538
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmEMSS287.frx":067C
         FormatStyle(2)  =   "frmEMSS287.frx":075C
         FormatStyle(3)  =   "frmEMSS287.frx":08B8
         FormatStyle(4)  =   "frmEMSS287.frx":0968
         FormatStyle(5)  =   "frmEMSS287.frx":0A1C
         FormatStyle(6)  =   "frmEMSS287.frx":0AF4
         FormatStyle(7)  =   "frmEMSS287.frx":0BAC
         ImageCount      =   0
         PrinterProperties=   "frmEMSS287.frx":0BCC
      End
      Begin EMS.SmartTextBox txtDrvPosCode 
         Height          =   315
         Left            =   2400
         TabIndex        =   1
         Top             =   4800
         Width           =   525
         _ExtentX        =   926
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   2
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
      Begin EMS.SmartTextBox txtDrvPosName 
         Height          =   315
         Left            =   2400
         TabIndex        =   2
         Top             =   5160
         Width           =   8655
         _ExtentX        =   15266
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   50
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
      Begin EMS.SmartTextBox txtRemark 
         Height          =   315
         Left            =   2400
         TabIndex        =   3
         Top             =   5520
         Width           =   8655
         _ExtentX        =   15266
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
      Begin VB.Label lblStatus 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "สถานะ"
         Height          =   375
         Left            =   1605
         TabIndex        =   24
         Top             =   5940
         Width           =   735
      End
      Begin VB.Label lblRemark 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "หมายเหตุ"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   1620
         TabIndex        =   23
         Top             =   5520
         Width           =   735
      End
      Begin VB.Label lblDrvPosName 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ชื่อตำแหน่งพนักงานขับ/ควบคุม"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   165
         TabIndex        =   22
         Top             =   5160
         Width           =   2190
      End
      Begin VB.Label lblDrvPosCode 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "รหัสตำแหน่ง"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   720
         TabIndex        =   21
         Top             =   4800
         Width           =   1635
      End
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4140
      TabIndex        =   11
      Top             =   7695
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10380
      TabIndex        =   13
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   8940
      TabIndex        =   12
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2760
      TabIndex        =   10
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1380
      TabIndex        =   9
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   8
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   14
      Top             =   6740
      Width           =   1335
   End
End
Attribute VB_Name = "frmEMSS287"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS287"
Private Const SCREEN_ID = "EMSS287"
Private Const TITLE_NAME = "ข้อมูลชื่อตำแหน่งพนักงานขับ/ควบคุม"
Private iMode As Enum_ScrMode
Private iModeOld As Enum_ScrMode
Private CountAct As Long

Private Const CONST_COL_COUNT = 10

Private Const CONST_SEQ_NUMBER = 0
Private Const CONST_DRV_POS_CODE = 1
Private Const CONST_DRV_POS_NAME = 2
Private Const CONST_REMARK = 3
Private Const CONST_STATUS = 4
Private Const CONST_CREATE_USER = 5
Private Const CONST_CREATE_DATE = 6
Private Const CONST_UPDATE_USER = 7
Private Const CONST_UPDATE_DATE = 8
Private Const CONST_STATUS_TMP = 9


Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Private engine As String
Private bFromLoad As Boolean

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   iModeOld = iMode
   iMode = Add
   Call SaveOld
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   Call ClearField
   chkStatus.value = Checked
   cmdSearch.Visible = False
   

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

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If iMode = Add Or iMode = edit Then
      Call StoreOld
   End If
   If grdData.ItemCount = 0 Then
      iMode = Initial
      mLock.UnlockUI
      cmdAdd.SetFocus
   Else
      iMode = Ready
   End If
   Call SetMode(Me, iMode)
   Call SetButton(iMode)

   cmdSearch.Visible = False
   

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

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim sRow As String

   sRow = grdData.row
   Screen.MousePointer = vbHourglass
   Call MyDeleteClick
   Me.Enabled = True
   Call ClearField
   If Not grdData.ItemCount > 0 Then
      Call ClearField
      iMode = Initial
      mLock.UnlockUI
      cmdAdd.Enabled = cBoolTag(cmdAdd.tag)
      cmdAdd.SetFocus
   Else
      grdData.row = sRow
      Call grdData_RowColChange(grdData.row, 1)
      iMode = Ready
   End If
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   cmdSearch.Visible = False
   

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

Private Function MyDeleteClick() As Boolean
On Error GoTo ErrHandle
Dim sDetail As String

   MyDeleteClick = False
   sDetail = Replace(TITLE_NAME, "ข้อมูล", "")
   If MsgBox(GetMsg(Delete_Data_Confirm, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   Screen.MousePointer = vbHourglass
   If Not DeleteData Then
      Call LoadData
      GoTo BEFORE_EXIT
   End If
   bFromLoad = True
   Call LoadData
   bFromLoad = False
   Call ClearField

   Screen.MousePointer = vbDefault
   MyDeleteClick = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyDeleteClick")
   Err.Raise gErrhandler.LastErrNo, "MyDeleteClick", gErrhandler.LastErrMsg
End Function

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   iModeOld = iMode
   iMode = edit
   Call SaveOld
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   cmdEdit.Enabled = False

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

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

   Call DoExit
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
Dim sData As String
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Screen.MousePointer = vbHourglass
   sData = Trim$(txtDrvPosCode.Text)
   
   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not MySaveClick Then GoTo BEFORE_EXIT '
   
   Call LoadData
   txtDrvPosCode.Text = sData
   grdData.row = mCArray.FindPattern(0, txtDrvPosCode.Text)
   If iMode <> Add Then
      iMode = Ready
      Call grdData_RowColChange(grdData.row, 1)
   Else
      Call ClearField
      
   End If
   Me.Enabled = True
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   grdData.row = mCArray.FindPattern(CONST_DRV_POS_CODE, sData)
   
  Screen.MousePointer = vbDefault
   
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

Private Function MySaveClick() As Boolean
On Error GoTo ErrHandle
   MySaveClick = False
   
   Select Case iMode
      Case Add
         If Not AddData Then
            GoTo BEFORE_EXIT
         Else
            Call SaveOld
            If grdData.row = 1 Then
               grdData.RowSelected(0) = True
            End If
         End If
      Case edit
         If Not EditData Then
            GoTo BEFORE_EXIT
         Else
            Call SaveOld
            If grdData.row = 1 Then
               grdData.RowSelected(0) = True
            End If
         End If
   End Select
   MySaveClick = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MySaveClick")
   Err.Raise gErrhandler.LastErrNo, "MySaveClick", gErrhandler.LastErrMsg
End Function

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
   ValidateData = False
'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@
'@@@@@  Check Null  @@@@@  Check Null  @@@@@  Check Null  @@@@@  Check Null  @@@@@  Check Null  @
'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@
   
   If Trim$(txtDrvPosCode.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblDrvPosCode.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtDrvPosCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not IsNumeric(txtDrvPosCode.Text) Or Len(Trim$(txtDrvPosCode.Text)) <> 2 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblDrvPosCode.Caption, , "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtDrvPosCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtDrvPosName.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblDrvPosName.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtDrvPosName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtDrvPosName.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblDrvPosName.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtDrvPosName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   ValidateData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If


   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = SCREEN_ID
   'If bFromLoad Then mLock.UnlockUI: cmdAdd.SetFocus: bFromLoad = False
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
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   
   Me.tag = SCREEN_ID
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   
   Call InitForm_Style(Me, True, True)
   Call InitGrid
   bFromLoad = True
   Call LoadData
   If Not grdData.ItemCount > 0 Then
      Call ClearField
      iMode = Initial
   Else
      iMode = Ready
      bFromLoad = False
   End If
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   cmdSearch.Visible = False
   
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

Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสตำแหน่ง", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อตำแหน่งพนักงานขับ/ควบคุม", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเหตุ", 8, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 2, jgexAlignCenter)
   m_TotalWidth = 18
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)

   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEX.InitObject(grdData, mCArray, , False)
   
   mCGridEX.ColumnFormat(CONST_SEQ_NUMBER + 1) = cfNone
   mCGridEX.ColumnFormat(CONST_DRV_POS_CODE + 1) = cfNone
   mCGridEX.ColumnFormat(CONST_DRV_POS_NAME + 1) = cfNone
   mCGridEX.ColumnFormat(CONST_REMARK + 1) = cfNone
   mCGridEX.ColumnFormat(CONST_STATUS + 1) = cfNone

   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True
'   grdData.Columns(3).Visible = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim pData() As String
Dim i As Long
Dim pCode As String
Dim pMsg As String

Dim pTmp1 As String

   pTmp1 = ""
   LoadData = False

   mCArray.Clear
   mCGridEX.Rebind
   
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
   ' ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E1_LstEngineType", pSASD, CALL_SERVICE_TIMEOUT)
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E1_LstEngineType" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSASc, "E2_LstDrivePosition", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'If Not SASDShow_Return_Get(gSASc, rcode) Then GoTo BEFORE_EXIT
   
   pCode = gSASc.SASDGetValue(rcode, "RET_CODE")
   pMsg = gSASc.SASDGetValue(rcode, "RET_MSG")

   If pCode <> 0 Then
      If pCode = RET_DATA_NOT_FOUND Then
         If bFromLoad = True Then GoTo BEFORE_EXIT
         gDetail = pMsg
         MsgBox GetMsg(No_Data_Found), vbExclamation, MSG_TITLE_EXCLAMATION
      Else
         gDetail = pMsg
         MsgBox GetMsg(Load_Data_Fail), vbExclamation
      End If
      GoTo BEFORE_EXIT
   End If

   sData = gSASc.SASDGetValue(rcode, "ROWS")
   RowCount = val(sData)

   ReDim pData(CONST_COL_COUNT - 1) As String

   For i = 0 To RowCount - 1
      'If gSASc.SASDGetValue(rcode, "EN_TYPE_CODE" & "[" & i & "]") = "6" Then
         
         pData(CONST_SEQ_NUMBER) = i + 1
         pData(CONST_DRV_POS_CODE) = gSASc.SASDGetValue(rcode, "DRV_POS_CODE" & "[" & i & "]")
         pData(CONST_DRV_POS_NAME) = gSASc.SASDGetValue(rcode, "DRV_POS_NAME" & "[" & i & "]")
         pData(CONST_REMARK) = gSASc.SASDGetValue(rcode, "REMARK" & "[" & i & "]")
         'pData(CONST_STATUS) = gSASc.SASDGetValue(rcode, "STATUS" & "[" & i & "]")
         pTmp1 = gSASc.SASDGetValue(rcode, "STATUS" & "[" & i & "]")
         If pTmp1 = ACTIVE_CODE Then
            pData(CONST_STATUS) = ACTIVE_NAME
         Else
            pData(CONST_STATUS) = CANCEL_NAME
         End If
         pData(CONST_STATUS_TMP) = gSASc.SASDGetValue(rcode, "STATUS" & "[" & i & "]")
         
         pData(CONST_CREATE_USER) = gSASc.SASDGetValue(rcode, "CREATE_USER" & "[" & i & "]")
         pData(CONST_CREATE_DATE) = UserDateToThai(gSASc.SASDGetValue(rcode, "CREATE_DATETIME" & "[" & i & "]"))
         pData(CONST_UPDATE_USER) = gSASc.SASDGetValue(rcode, "UPDATE_USER" & "[" & i & "]")
         pData(CONST_UPDATE_DATE) = UserDateToThai(gSASc.SASDGetValue(rcode, "UPDATE_DATETIME" & "[" & i & "]"))
         
         
         mCArray.Add pData
      'End If
   Next i

   mCGridEX.Rebind
   LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCGridEX = Nothing
   Set mCArray = Nothing
   Set frmEMSS287 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle

   If Not mCArray Is Nothing Then
      If mCArray.ItemCount > 0 Then
         txtDrvPosCode.Text = mCArray(grdData.row, 1)
         txtDrvPosName.Text = mCArray(grdData.row, 2)
         txtRemark.Text = mCArray(grdData.row, 3)
         'txtSt.Text = mCArray(grdData.Row, 9)
         If ACTIVE_CODE = mCArray(grdData.row, 9) Then
            chkStatus.value = Checked
         Else
            chkStatus.value = Unchecked
         End If
         
         txtCreateUser(0).Text = mCArray(grdData.row, 5)
         txtCreateDate.Text = mCArray(grdData.row, 6)
         txtUpdateUser.Text = mCArray(grdData.row, 7)
         txtUpdateDate.Text = mCArray(grdData.row, 8)
      End If
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'################################################################################################
'#####  Call Service Function  #####  Call Service Function  #####  Call Service Function  ######
'################################################################################################
Private Function AddData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sCode As String
Dim sSName As String
Dim sStatus As String
Dim sMark As String
Dim user_id As String
Dim sData As String
Dim RowCount As Long
Dim pData() As String
Dim pMsgDetail  As String
Dim pMsg As String
Dim pCode As String
Dim i As Long

   AddData = False
   sCode = Trim$(txtDrvPosCode.Text)
   sSName = Trim$(txtDrvPosName.Text)
   sMark = Trim$(txtRemark.Text)
   
   If chkStatus.value = Checked Then
      sStatus = ACTIVE_CODE
   Else
      sStatus = CANCEL_CODE
   End If
   
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DRV_POS_CODE", sCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DRV_POS_NAME", sSName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "REMARK", sMark) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "STATUS", sStatus) Then GoTo BEFORE_EXIT
   

   If Not CallService(gSASc, "E2_InsDrivePosition", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
   
   pCode = gSASc.SASDGetValue(rcode, "RET_CODE")
   pMsg = gSASc.SASDGetValue(rcode, "RET_MSG")
   pMsgDetail = gSASc.SASDGetValue(rcode, "RET_MSG_TH")
   If pMsg <> "" Then
      mLock.UnlockUI
      If InStr(pMsg, "DRV_POS_CODE") > 0 Then
         txtDrvPosCode.SetFocus
      End If
      If InStr(pMsg, "DRV_POS_NAME") > 0 Then
         txtDrvPosName.SetFocus
      End If
      If InStr(pMsg, "STATUS") > 0 Then
         chkStatus.SetFocus
      End If
   End If
   
   If Not SASDShow_Return_Insert(gSASc, rcode) Then GoTo BEFORE_EXIT
   
   AddData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "AddData")
   Err.Raise gErrhandler.LastErrNo, "AddData", gErrhandler.LastErrMsg
End Function

Private Function EditData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sCode As String, sSName As String, sStatus As String, sMark As String
Dim user_id As String
Dim sID As String
Dim sData As String
Dim RowCount As Long
Dim pData() As String
Dim pMsgDetail  As String
Dim pMsg As String
Dim pCode As String
Dim i As Long
   EditData = False
   
   sCode = Trim$(txtDrvPosCode.Text)
   sSName = Trim$(txtDrvPosName.Text)
   sMark = Trim$(txtRemark.Text)
   
   If chkStatus.value = Checked Then
      sStatus = ACTIVE_CODE
   Else
      sStatus = CANCEL_CODE
   End If
   

   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DRV_POS_CODE", sCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DRV_POS_NAME", sSName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "REMARK", sMark) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "STATUS", sStatus) Then GoTo BEFORE_EXIT

   ' ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E1_UpdEngineType", pSASD, CALL_SERVICE_TIMEOUT)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_EDIT_FAIL, , "E1_UpdEngineType" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSASc, "E2_UpdDrivePosition", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT

   pCode = gSASc.SASDGetValue(rcode, "RET_CODE")
   pMsg = gSASc.SASDGetValue(rcode, "RET_MSG")
   pMsgDetail = gSASc.SASDGetValue(rcode, "RET_MSG_TH")
   If pMsg <> "" Then
      mLock.UnlockUI
      If InStr(pMsg, "DRV_POS_CODE") > 0 Then
         txtDrvPosCode.SetFocus
      End If
      If InStr(pMsg, "DRV_POS_NAME") > 0 Then
         txtDrvPosName.SetFocus
      End If
      If InStr(pMsg, "STATUS") > 0 Then
         chkStatus.SetFocus
      End If
   End If
   
   If pCode <> 0 Then
      Select Case val(pCode)
         Case RET_INVALID_NOT_NULL To RET_INVALID_FORMAT ' 1001-1002
            gDetail = pMsg
            Call MsgBox(GetMsg(Invalid_Data), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_DUPLICATE_DATA ' 1003
            gDetail = pMsg
            Call MsgBox(GetMsg(Duplicate_Data, pMsgDetail), vbCritical, MSG_TITLE_INFORMATION)
            GoTo BEFORE_EXIT
         Case RET_DATA_NOT_FOUND ' 1004
            gDetail = pMsg
            MsgBox GetMsg(No_Data_Found), vbExclamation, MSG_TITLE_EXCLAMATION
            GoTo BEFORE_EXIT
         Case RET_INVALID_PRECONDITION ' 1005
            gDetail = pMsg
            Call MsgBox(GetMsg(Invalid_Data, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_INVALID_DATABASE ' 1006
            gDetail = pMsg
            Call MsgBox(GetMsg(edit_Data_Fail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_OVER_MAX_LIMIT_ROW ' 1007
      End Select
   End If
   
   
   EditData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "EditData")
   Err.Raise gErrhandler.LastErrNo, "EditData", gErrhandler.LastErrMsg
End Function

Private Function DeleteData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sDrvPosCode As String
Dim sData As String
Dim RowCount As Long
Dim pData() As String
Dim i As Long
   DeleteData = False
   sDrvPosCode = Trim$(mCArray.data(grdData.RowIndex(grdData.row), 1))

   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DRV_POS_CODE", sDrvPosCode) Then GoTo BEFORE_EXIT
   ' ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E1_DelEngineType", pSASD, CALL_SERVICE_TIMEOUT)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_DELETE_FAIL, , "E1_DelEngineType" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSASc, "E2_DelDrivePosition", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Delete(gSASc, rcode) Then GoTo BEFORE_EXIT
   
   DeleteData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   Err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function

Private Sub SetButton(p_iActMode As Enum_ScrMode)
On Error GoTo ErrHandle
Dim obj As control
   Select Case p_iActMode
      Case Initial
         'Textbox
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               obj.Enabled = True
               obj.Locked = False
            End If
         Next obj
         txtDrvPosCode.Enabled = True
         chkStatus.Enabled = True
         cmdEdit.Visible = True
         cmdDelete.Visible = True
      Case Add
         'Textbox
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               obj.Enabled = True
               obj.Locked = False
            End If
         Next obj
         chkStatus.Enabled = True
         If txtDrvPosCode.Enabled And txtDrvPosCode.Visible Then
            mLock.UnlockUI
            txtDrvPosCode.SetFocus
         End If
      Case edit
         'Textbox
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               obj.Enabled = True
               obj.Locked = False
            End If
         Next obj
         chkStatus.Enabled = True
         txtDrvPosCode.Enabled = False
         If txtDrvPosName.Enabled And txtDrvPosName.Visible Then
            mLock.UnlockUI
            txtDrvPosName.SetFocus
         End If
         
      Case Ready
         'Textbox
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               obj.Enabled = True
               obj.Locked = True
            End If
         Next obj
         chkStatus.Enabled = False
         
   End Select

   cmdSearch.Visible = True
   txtCreateUser(0).Locked = True
   txtCreateDate.Locked = True
   txtUpdateUser.Locked = True
   txtUpdateDate.Locked = True
   
   Call Chk_Enable_Cmd
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetButton")
   Err.Raise gErrhandler.LastErrNo, "SetButton", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control

   For Each obj In Me
       If (TypeOf obj Is SmartTextBox) Then
           obj.Text = ""
       End If
   Next obj
   'mCGridEx.Refetch
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub SaveOld()
On Error GoTo ErrHandle

   engine = Trim$(txtDrvPosCode.Text)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SaveOld")
   Err.Raise gErrhandler.LastErrNo, "SaveOld", gErrhandler.LastErrMsg
End Sub

Private Sub StoreOld()
On Error GoTo ErrHandle

   'txtEng_id.Text = engine
   If grdData.ItemCount <> 0 Then
      Call LoadData
   Else
      Call ClearField
      mLock.UnlockUI
      If cmdAdd.Enabled Then cmdAdd.SetFocus
   End If
   If Not grdData.ItemCount > 0 Then
      Call ClearField
      iMode = Initial
      mLock.UnlockUI
      cmdAdd.Enabled = cBoolTag(cmdAdd.tag)
      cmdAdd.SetFocus
   Else
      iMode = Ready
   End If
   grdData.row = mCArray.FindPattern(0, engine)
   If grdData.row = 1 Then
      'txtEng_id.Text = ""
      Call grdData_RowColChange(1, 1)
   End If
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "StoreOld")
   Err.Raise gErrhandler.LastErrNo, "StoreOld", gErrhandler.LastErrMsg
End Sub

Private Sub Chk_Enable_Cmd()
On Error GoTo ErrHandle
   'grdData.ItemCount = 0
   If grdData.ItemCount > 0 Then
      cmdEdit.Enabled = cBoolTag(cmdEdit.tag)
      cmdDelete.Enabled = cBoolTag(cmdDelete.tag)

   Else
      cmdEdit.Enabled = False
      cmdDelete.Enabled = False
      cmdEdit.Visible = False
      cmdDelete.Visible = False
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Chk_Enable_Cmd")
   Err.Raise gErrhandler.LastErrNo, "Chk_Enable_Cmd", gErrhandler.LastErrMsg
End Sub

Private Sub txtRemark_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtRemark)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRemark_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDrvPosCode_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtDrvPosCode)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDrvPosCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'Private Sub txtEng_name_eng_GotFocus()
'On Error GoTo ErrHandle
'
'   Call SetHighLightTextBox(txtEng_name_eng)
'
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "txtEng_name_eng_GotFocus")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub

Private Sub txtDrvPosName_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtDrvPosName)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDrvPosName_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
