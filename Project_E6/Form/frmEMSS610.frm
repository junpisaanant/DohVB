VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS610 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7380
   ClientLeft      =   90
   ClientTop       =   1860
   ClientWidth     =   11820
   LinkTopic       =   "Form3"
   LockControls    =   -1  'True
   ScaleHeight     =   7380
   ScaleWidth      =   11820
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10170
      TabIndex        =   6
      Top             =   6705
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   120
      TabIndex        =   1
      Top             =   6705
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1560
      TabIndex        =   2
      Top             =   6705
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   3000
      TabIndex        =   3
      Top             =   6705
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   8775
      TabIndex        =   5
      Top             =   6705
      Width           =   1335
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4455
      TabIndex        =   4
      Top             =   6705
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "ข้อมูลประเภทพัสดุ"
      Height          =   6675
      Left            =   0
      TabIndex        =   8
      Top             =   15
      Width           =   11655
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Height          =   1125
         Left            =   180
         TabIndex        =   17
         Top             =   4980
         Width           =   11295
         Begin EMS.SmartTextBox txtPTypeName 
            Height          =   315
            Left            =   4440
            TabIndex        =   18
            Top             =   210
            Width           =   6195
            _ExtentX        =   10927
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   50
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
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
         Begin EMS.SmartTextBox txtPTypeCode 
            Height          =   315
            Left            =   2940
            TabIndex        =   19
            Top             =   210
            Width           =   405
            _ExtentX        =   714
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
            DisableForeColor=   0
            MaxValue        =   9999999
            MaxLength       =   2
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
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
            TabIndex        =   20
            Top             =   630
            Width           =   7695
            _ExtentX        =   13573
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   250
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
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
         Begin VB.Label lblData 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสประเภทพัสดุ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   0
            Left            =   1740
            TabIndex        =   23
            Top             =   270
            Width           =   1155
         End
         Begin VB.Label lblData 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเหตุ"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   2
            Left            =   2220
            TabIndex        =   22
            Top             =   690
            Width           =   675
         End
         Begin VB.Label lblData 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ประเภทพัสดุ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   1
            Left            =   3465
            TabIndex        =   21
            Top             =   270
            Width           =   870
         End
      End
      Begin EMS.SmartTextBox txtDateUpdate 
         Height          =   315
         Left            =   9645
         TabIndex        =   9
         TabStop         =   0   'False
         Top             =   6285
         Width           =   1800
         _ExtentX        =   3175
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
      Begin EMS.SmartTextBox txtUserUpdate 
         Height          =   315
         Left            =   6345
         TabIndex        =   10
         TabStop         =   0   'False
         Top             =   6285
         Width           =   2205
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
         Left            =   3705
         TabIndex        =   11
         TabStop         =   0   'False
         Top             =   6285
         Width           =   1800
         _ExtentX        =   3175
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
         Left            =   645
         TabIndex        =   12
         TabStop         =   0   'False
         Top             =   6285
         Width           =   2205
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
      Begin GridEX20.GridEX grdData 
         Height          =   4875
         Left            =   180
         TabIndex        =   0
         Top             =   90
         Width           =   11295
         _ExtentX        =   19923
         _ExtentY        =   8599
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         TabKeyBehavior  =   1
         HeaderStyle     =   2
         MethodHoldFields=   -1  'True
         AllowColumnDrag =   0   'False
         AllowEdit       =   0   'False
         BorderStyle     =   3
         GroupByBoxVisible=   0   'False
         RowHeaders      =   -1  'True
         ItemCount       =   0
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmEMSS610.frx":0000
         FormatStyle(2)  =   "frmEMSS610.frx":015C
         FormatStyle(3)  =   "frmEMSS610.frx":020C
         FormatStyle(4)  =   "frmEMSS610.frx":02C0
         FormatStyle(5)  =   "frmEMSS610.frx":0398
         FormatStyle(6)  =   "frmEMSS610.frx":0450
         ImageCount      =   0
         PrinterProperties=   "frmEMSS610.frx":0530
      End
      Begin VB.Label lblData 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้ปรับปรุง"
         Height          =   195
         Index           =   5
         Left            =   5595
         TabIndex        =   16
         Top             =   6345
         Width           =   675
      End
      Begin VB.Label lblData 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ปรับปรุง"
         Height          =   195
         Index           =   6
         Left            =   8700
         TabIndex        =   15
         Top             =   6345
         Width           =   885
      End
      Begin VB.Label lblData 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่สร้าง"
         Height          =   195
         Index           =   4
         Left            =   3000
         TabIndex        =   14
         Top             =   6345
         Width           =   645
      End
      Begin VB.Label lblData 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้สร้าง"
         Height          =   195
         Index           =   3
         Left            =   120
         TabIndex        =   13
         Top             =   6345
         Width           =   435
      End
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10200
      TabIndex        =   7
      Top             =   6720
      Width           =   1335
   End
End
Attribute VB_Name = "frmEMSS610"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mSCREEN_NO As String

Public mLogin As Boolean
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS610"
Private Const FORM_TITLE = "ข้อมูลประเภทพัสดุ"
Private Const SCREEN_ID = "EMSS610"
Private Const CONST_COL_COUNT = 8
Private Const CONST_TYPE_CODE = 0
Private Const CONST_TYPE_NAME = 1
Private Const CONST_REMARK = 2
Private Const CONST_CREATE_USER = 3
Private Const CONST_CREATE_DATE = 4
Private Const CONST_UPDATE_USER = 5
Private Const CONST_UPDATE_DATE = 6
Private Const CONST_TYPE_ID = 7


Private mCGridEx As CGridEX
Private mCArray As CgrdArray

Private on_first_load As Boolean

Private iMode As Enum_ScrMode
Private iModeOld As Enum_ScrMode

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
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   Call ClearField
  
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
Dim iRow As Long
   
   If grdData.ItemCount > 0 Then
      iRow = grdData.row
   End If

   iMode = iModeOld
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   Call ClearField
   Call GetOldParttype
   Call LoadData
   
   If grdData.ItemCount > 0 Then
      grdData.row = iRow
   End If
   
   mLock.UnlockUI
   txtPTypeCode.SetFocus
   GoTo BEFORE_EXIT
  
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
Dim iRow As Long

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   iRow = grdData.row
   
   If MyDeleteClick Then
      Call LoadData
      grdData.row = 1
      Call grdData_RowColChange(1, 1)
      grdData.RowSelected(0) = True
      Call FillData
      mLock.UnlockUI
      txtPTypeCode.SetFocus
   Else
      mLock.UnlockUI
      txtPTypeCode.SetFocus
      Call LoadData
      grdData.row = iRow
      Call FillData
      GoTo BEFORE_EXIT
   End If
   
   If Not grdData.ItemCount > 0 Then
      iMode = Initial
   Else
      iMode = Ready
   End If
   
   Me.enabled = True
   Call SetButton(iMode)
   Call SetMode(Me, iMode)
   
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
Dim iRow As Long
   MyDeleteClick = False
   iRow = grdData.row
   If MsgBox(GetMsg(Delete_Data_Confirm), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbYes Then
      If Not DeleteData Then
         mLock.UnlockUI
         txtPTypeCode.SetFocus
         GoTo BEFORE_EXIT
      End If
      If grdData.ItemCount = 0 Then
         Call SetButton(Initial)
      Else
         grdData.row = iRow
         Call FillData
      End If
   Else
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
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Me.Hide
   Unload Me
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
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
   If MySaveClick Then
      If iMode <> Add Then
         iMode = Ready
      Else
         Call ClearField
      End If
      Me.enabled = True
      Call SetMode(Me, iMode)
      Call SetButton(iMode)
      
   End If
   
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
Dim iRow As Long
Dim sData As String

   MySaveClick = False
   iRow = grdData.row
   
   If Not ValidateData Then GoTo BEFORE_EXIT
   
   Select Case iMode
      Case Add
         sData = Trim$(txtPTypeCode.Text)
         If AddData Then
            Call LoadData
            
            grdData.row = mCArray.FindPattern(CONST_TYPE_CODE, sData)
            If grdData.row = 1 Then
               Call grdData_RowColChange(1, 1)
               grdData.RowSelected(0) = True
            Else
               Call grdData_RowColChange(grdData.row, 1)
            End If
            
            Call FillData
            mLock.UnlockUI
            txtPTypeCode.SetFocus
         Else
'            Call LoadData
'            grdData.Row = iRow
'            Call FillData
            mLock.UnlockUI
            txtPTypeCode.SetFocus
            GoTo BEFORE_EXIT
         End If
      Case edit
         sData = Trim$(mCArray.DATA(grdData.RowIndex(grdData.row), CONST_TYPE_ID))
         If EditData Then
            Call LoadData
            
            grdData.row = mCArray.FindPattern(CONST_TYPE_ID, sData)
            If grdData.row = 1 Then
               Call grdData_RowColChange(1, 1)
               grdData.RowSelected(0) = True
            Else
               Call grdData_RowColChange(grdData.row, 1)
            End If
            
            Call FillData
            mLock.UnlockUI
            txtPTypeCode.SetFocus
         Else
'            Call LoadData
'            grdData.Row = iRow
'            Call FillData
            mLock.UnlockUI
            txtPTypeCode.SetFocus
            GoTo BEFORE_EXIT
         End If
   End Select
   
   MySaveClick = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MySaveClick")
   Err.Raise gErrhandler.LastErrNo, "MySaveClick", gErrhandler.LastErrMsg
End Function

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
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
Dim sData As String
   iModeOld = iMode
   iMode = Ready
   Screen.MousePointer = vbHourglass
   frmEMSS628.Show vbModal, Me
   'getdata[
   If frmEMSS628.Choose Then
      sData = frmEMSS628.TypeCode
      grdData.row = mCArray.FindPattern(CONST_TYPE_CODE, sData)
      If grdData.row = 1 Then
         Call grdData_RowColChange(1, 1)
         grdData.RowSelected(0) = True
      End If
   End If
   Call Unload(frmEMSS628)
   Set frmEMSS628 = Nothing
   ']
   
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   
   mLock.UnlockUI
   txtPTypeCode.SetFocus
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MySeachClick")
   Err.Raise gErrhandler.LastErrNo, "MySeachClick", gErrhandler.LastErrMsg
End Sub
'-------------------------------------------------------------------------------------------------
'                                           Form_Event
'-------------------------------------------------------------------------------------------------
Private Sub Form_Activate()

   frmMain.cStatusBar1.FormNo = mSCREEN_NO
   frmMain.lblScreenName.Caption = FORM_TITLE
   
   If on_first_load Then
      mLock.UnlockUI
      Call CheckGrdData
      on_first_load = False
   End If
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle

   mSCREEN_NO = SCREEN_ID '& "-" & gCurrBudgetEquipType
   Me.tag = mSCREEN_NO
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"

   on_first_load = True
   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   Call InitForm_Style(Me, True, True)
   Call InitGrid
   Call LoadData
   If Not grdData.ItemCount > 0 Then
      iMode = Initial
   Else
      iMode = Ready
   End If
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   Call ForeverLocked
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Unload(CANCEL As Integer)
On Error GoTo ErrHandle
   Set mLock = Nothing
   Set mCArray = Nothing
   Set mCGridEx = Nothing
   Set frmEMSS610 = Nothing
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


Private Sub txtPTypeCode_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtPTypeCode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPTypeCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'------------------------------------------------------------------------------------------------
'                                           Textbox_Event
'------------------------------------------------------------------------------------------------
Private Sub txtPTypeCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
Dim obj As control
Dim iRow As Long
   If Not mLock.LockUI Then
      Exit Sub
   End If

   iRow = grdData.row

   If KeyAscii = 13 And iMode <> edit And iMode <> Add Then
   
      If Not CheckKeyPress_Permission(cmdSearch.tag, KeyAscii) Then
         GoTo BEFORE_EXIT
      End If
   
      If Trim$(txtPTypeCode.Text) = "" Then
            iMode = Initial
            Call SetMode(Me, iMode)
            Call SetButton(iMode)
            Call ClearField
            mLock.UnlockUI
            If txtPTypeCode.enabled And txtPTypeCode.Visible Then
               txtPTypeCode.SetFocus
            End If
            GoTo BEFORE_EXIT
      Else
         If Not GetData() Then
            iMode = Ready
            Call SetMode(Me, iMode)
            Call SetButton(iMode)
            Call ClearField
            grdData.row = iRow
            Call FillData
            mLock.UnlockUI
            If txtPTypeCode.enabled And txtPTypeCode.Visible Then
               txtPTypeCode.SetFocus
            End If
            GoTo BEFORE_EXIT
         Else
            iMode = Ready
            Call SetMode(Me, iMode)
            Call SetButton(iMode)
         End If
      End If
   Else
      If iMode <> edit And iMode <> Add Then
         If Len(txtPTypeCode.Text) = 2 Then
            For Each obj In Me
            If (TypeOf obj Is SmartTextBox) Then
               obj.Text = ""
            End If
            Next obj
          End If
      End If
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtPTypeCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'-------------------------------------------------------------------------------------------------
'                                           Grid_Event
'-------------------------------------------------------------------------------------------------
Private Sub grdData_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
   If Not mCArray Is Nothing Then
      If mCArray.ItemCount > 0 Then
         txtPTypeCode.Text = mCArray(grdData.row, 0)
         txtPTypeName.Text = mCArray(grdData.row, 1)
         txtRemark.Text = mCArray(grdData.row, 2)
         txtUserCreate.Text = mCArray(grdData.row, 3)
         txtDateCreate.Text = mCArray(grdData.row, 4)
         txtUserUpdate.Text = mCArray(grdData.row, 5)
         txtDateUpdate.Text = mCArray(grdData.row, 6)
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
'#####  Process Function  #####  Process Function  #####  Process Function  #####  Process Functi
'################################################################################################
Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control

   For Each obj In Me
       If (TypeOf obj Is SmartTextBox) Then
           obj.Text = ""
       End If
   Next obj
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub GridRebind(Item As Long)
On Error GoTo ErrHandle

   grdData.ItemCount = Item
   grdData.Rebind

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GridRebind")
   Err.Raise gErrhandler.LastErrNo, "GridRebind", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray
   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสประเภทพัสดุ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทพัสดุ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเหตุ", 5, jgexAlignLeft)
   m_TotalWidth = 11

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)

   Call mCArray.Init(8)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   Call mCGridEx.Rebind
   mCGridEx.ColumnFormat(CONST_TYPE_CODE + 1) = cfNone
   mCGridEx.ColumnFormat(CONST_TYPE_NAME + 1) = cfNone
   mCGridEx.ColumnFormat(CONST_REMARK + 1) = cfNone
   

   grdData.Columns(CONST_TYPE_CODE + 1).Width = 1605
   grdData.Columns(CONST_TYPE_NAME + 1).Width = 4365
   grdData.Columns(CONST_REMARK + 1).Width = 4680



   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True

BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
    Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub ForeverLocked()
On Error GoTo ErrHandle

   txtUserCreate.Locked = True
   txtUserCreate.enabled = False
   txtDateCreate.Locked = True
   txtDateCreate.enabled = False
   txtUserUpdate.Locked = True
   txtUserUpdate.enabled = False
   txtDateUpdate.Locked = True
   txtDateUpdate.enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ForeverLocked")
   Err.Raise gErrhandler.LastErrNo, "ForeverLocked", gErrhandler.LastErrMsg
End Sub

Private Sub SetButton(p_iActMode As Enum_ScrMode)
On Error GoTo ErrHandle
Dim obj As control
   Select Case p_iActMode
      Case Initial
         'Textbox
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               obj.enabled = False
               obj.Locked = True
            End If
         Next obj
         txtPTypeCode.enabled = True
         If Not grdData.enabled Then
            grdData.enabled = True
         End If
         If grdData.ItemCount > 0 Then
            mLock.UnlockUI
            cmdSearch.enabled = False
            cmdSearch.Visible = False
            
            If Not on_first_load Then   'for click cmdCancel and loaded form
               mLock.UnlockUI           'and no data in grid
               cmdAdd.SetFocus
            End If
            
         End If
         
      Case Add
         'Textbox
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               obj.enabled = True
               obj.Locked = False
            End If
         Next obj
         If txtPTypeCode.enabled And txtPTypeCode.Visible Then
            txtPTypeCode.SetFocus
         End If
      Case edit
         'Textbox
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               obj.enabled = True
               obj.Locked = False
            End If
         Next obj
         If txtPTypeCode.enabled And txtPTypeCode.Visible Then
            txtPTypeCode.SetFocus
         End If
      Case Ready
         'Textbox
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               obj.enabled = False
               obj.Locked = True
            End If
         Next obj
         
         'txtPTypeCode.enabled = True
         
         If Not grdData.enabled Then
            grdData.enabled = True
         End If
   End Select
BEFORE_EXIT:
   Call ForeverLocked
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetButton")
   Err.Raise gErrhandler.LastErrNo, "SetButton", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
   ValidateData = False
'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@
'@@@@@  Check Null  @@@@@  Check Null  @@@@@  Check Null  @@@@@  Check Null  @@@@@  Check Null  @
'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@
   If Trim$(txtPTypeCode.Text) = "" Then
      Call MsgBox(GetMsg(Missing_Data, lblData(0).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtPTypeCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(txtPTypeCode.Text) <> "" And Len(Trim$(txtPTypeCode.Text)) <> 2 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblData(0).Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtPTypeCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(txtPTypeName.Text) = "" Then
      Call MsgBox(GetMsg(Missing_Data, lblData(1).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtPTypeName.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Len(txtPTypeCode.Text) < 2 Then
      Call MsgBox(GetMsg(Missing_Data, lblData(0).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtPTypeCode.SetFocus
      GoTo BEFORE_EXIT
   End If

   ValidateData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

'################################################################################################
'#####  Call Service Function  #####  Call Service Function  #####  Call Service Function  ######
'################################################################################################
Private Function AddData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sCode As String, sName As String, sMark As String
Dim sData As String
Dim rowCount As Long
Dim pData() As String
Dim i As Long
   AddData = False

   sCode = Trim$(txtPTypeCode.Text)
   sName = Trim$(txtPTypeName.Text)
   sMark = Trim$(txtRemark.Text)

   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then Call MsgBox("SASD Clear Fail", vbExclamation, "Error"): GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "PART_TYPE_CODE", sCode) Then Call MsgBox("SASD AddVar Fail [PART_TYPE_CODE]", vbExclamation, "Error"): GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "PART_TYPE_NAME", sName) Then Call MsgBox("SASD AddVar Fail [PART_TYPE_NAME]", vbExclamation, "Error"): GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "REMARK", sMark) Then Call MsgBox("SASD AddVar Fail [REMARK]", vbExclamation, "Error"): GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", "1") Then Call MsgBox("SASD AddVar Fail [SERVICE_OPTION]", vbExclamation, "Error"): GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
'    If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E6_InsPartType", pSASD, CALL_SERVICE_TIMEOUT)
'
'   If rcode <= 0 Then
'      gDetail = gSASc.GetLastError
'      Call MsgBox(GetMsg(Add_Data_Fail), vbExclamation, MSG_TITLE_EXCLAMATION)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSASc, "E6_InsPartType", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Insert(gSASc, rcode) Then
      GoTo BEFORE_EXIT
   End If

   sData = gSASc.SASDGetValue(rcode, "RET_CODE")
   Select Case val(sData)
      Case RET_INVALID_NOT_NULL To RET_INVALID_FORMAT ' 1001-1002
         gDetail = gSASc.SASDGetValue(rcode, "RET_MSG")
         Call MsgBox(GetMsg(Invalid_Data), vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      Case RET_DUPLICATE_DATA ' 1003
         gDetail = gSASc.SASDGetValue(rcode, "RET_MSG")
         Call MsgBox(GetMsg(Duplicate_Data), vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      Case RET_DATA_NOT_FOUND ' 1004
      Case RET_INVALID_PRECONDITION ' 1005
      Case RET_INVALID_DATABASE ' 1006
         gDetail = gSASc.SASDGetValue(rcode, "RET_MSG")
         Call MsgBox(GetMsg(Add_Data_Fail), vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      Case RET_OVER_MAX_LIMIT_ROW ' 1007
   End Select
   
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
Dim rcode As Long
Dim sCode As String, sName As String, sMark As String
Dim sID As String
Dim sData As String
Dim rowCount As Long
Dim pData() As String
Dim i As Long

   EditData = False
   
   sID = Trim$(mCArray.DATA(grdData.RowIndex(grdData.row), CONST_TYPE_ID))
   sCode = Trim$(txtPTypeCode.Text)
   sName = Trim$(txtPTypeName.Text)
   sMark = Trim$(txtRemark.Text)

   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then Call MsgBox("SASD Clear Fail", vbExclamation, "Error"): GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "PART_TYPE_ID", sID) Then Call MsgBox("SASD AddVar Fail [PART_TYPE_ID]", vbExclamation, "Error"): GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "PART_TYPE_CODE", sCode) Then Call MsgBox("SASD AddVar Fail [PART_TYPE_CODE]", vbExclamation, "Error"): GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "PART_TYPE_NAME", sName) Then Call MsgBox("SASD AddVar Fail [PART_TYPE_NAME]", vbExclamation, "Error"): GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "REMARK", sMark) Then Call MsgBox("SASD AddVar Fail [REMARK]", vbExclamation, "Error"): GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
'    If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E6_UpdPartType", pSASD, CALL_SERVICE_TIMEOUT)
'
'   If rcode <= 0 Then
'      gDetail = gSASc.GetLastError
'      Call MsgBox(GetMsg(Edit_Data_Fail), vbExclamation, MSG_TITLE_EXCLAMATION)
'      GoTo BEFORE_EXIT
'   End If
   
   If Not CallService(gSASc, "E6_UpdPartType", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Update(gSASc, rcode) Then
      GoTo BEFORE_EXIT
   End If
   
   
   sData = gSASc.SASDGetValue(rcode, "RET_CODE")
   Select Case val(sData)
      Case RET_INVALID_NOT_NULL To RET_INVALID_FORMAT ' 1001-1002
         gDetail = gSASc.SASDGetValue(rcode, "RET_MSG")
         Call MsgBox(GetMsg(Invalid_Data), vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      Case RET_DUPLICATE_DATA ' 1003
         gDetail = gSASc.SASDGetValue(rcode, "RET_MSG")
         Call MsgBox(GetMsg(Duplicate_Data), vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      Case RET_DATA_NOT_FOUND ' 1004
      Case RET_INVALID_PRECONDITION ' 1005
      Case RET_INVALID_DATABASE ' 1006
         gDetail = gSASc.SASDGetValue(rcode, "RET_MSG")
         Call MsgBox(GetMsg(edit_Data_Fail), vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      Case RET_OVER_MAX_LIMIT_ROW ' 1007
   End Select
   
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
Dim rcode As Long
Dim sID As String
Dim sData As String
Dim rowCount As Long
Dim pData() As String
Dim i As Long
   DeleteData = False
   sID = Trim$(mCArray.DATA(grdData.RowIndex(grdData.row), CONST_TYPE_ID))
   
   pSASD = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, pSASD) Then Call MsgBox("SASD Clear Fail", vbExclamation, "Error"): GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "PART_TYPE_ID", sID) Then Call MsgBox("SASD AddVar Fail [PART_TYPE_ID]", vbExclamation, "Error"): GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", "1") Then Call MsgBox("SASD AddVar Fail [SERVICE_OPTION]", vbExclamation, "Error"): GoTo BEFORE_EXIT
'    If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E6_DelPartType", pSASD, CALL_SERVICE_TIMEOUT)
'
'   If rcode <= 0 Then
'      gDetail = gSASc.GetLastError
'      Call MsgBox(GetMsg(Delete_Data_Fail), vbExclamation, MSG_TITLE_EXCLAMATION)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSASc, "E6_DelPartType", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Delete(gSASc, rcode) Then GoTo BEFORE_EXIT
'   sData = gSASc.SASDGetValue(rcode, "RET_CODE")
'   Select Case val(sData)
'      Case RET_INVALID_NOT_NULL To RET_INVALID_FORMAT ' 1001-1002
'         gDetail = gSASc.SASDGetValue(rcode, "RET_MSG")
'         Call MsgBox(GetMsg(Invalid_Data), vbExclamation, MSG_TITLE_EXCLAMATION)
'         GoTo BEFORE_EXIT
'      Case RET_DUPLICATE_DATA ' 1003
'         gDetail = gSASc.SASDGetValue(rcode, "RET_MSG")
'         Call MsgBox(GetMsg(Duplicate_Data), vbExclamation, MSG_TITLE_EXCLAMATION)
'         GoTo BEFORE_EXIT
'      Case RET_DATA_NOT_FOUND ' 1004
'      Case RET_INVALID_PRECONDITION ' 1005
'      Case RET_INVALID_DATABASE ' 1006
'         gDetail = gSASc.SASDGetValue(rcode, "RET_MSG")
'         Call MsgBox(GetMsg(Delete_Data_Fail), vbExclamation, MSG_TITLE_EXCLAMATION)
'         GoTo BEFORE_EXIT
'      Case RET_OVER_MAX_LIMIT_ROW ' 1007
'   End Select
   mCArray.Clear
'   sData = gSASc.SASDGetValue(rcode, "ROWS")
'   Rowcount = val(sData)
'
'   ReDim pData(CONST_COL_COUNT - 1) As String
'   For i = 0 To Rowcount - 1
'      pData(CONST_TYPE_CODE) = gSASc.SASDGetValue(rcode, "PART_TYPE_CODE" & "[" & i & "]")
'      pData(CONST_TYPE_NAME) = gSASc.SASDGetValue(rcode, "PART_TYPE_NAME" & "[" & i & "]")
'      pData(CONST_REMARK) = gSASc.SASDGetValue(rcode, "REMARK" & "[" & i & "]")
'      pData(CONST_CREATE_USER) = gSASc.SASDGetValue(rcode, "CREATE_USER" & "[" & i & "]")
'      pData(CONST_CREATE_DATE) = BCDate(gSASc.SASDGetValue(rcode, "CREATE_DATETIME" & "[" & i & "]"))
'      pData(CONST_UPDATE_USER) = gSASc.SASDGetValue(rcode, "UPDATE_USER" & "[" & i & "]")
'      pData(CONST_UPDATE_DATE) = BCDate(gSASc.SASDGetValue(rcode, "UPDATE_DATETIME" & "[" & i & "]"))
'      pData(CONST_TYPE_ID) = gSASc.SASDGetValue(rcode, "PART_TYPE_ID" & "[" & i & "]")
'      mCArray.Add pData
'   Next i
'   mCGridEx.Rebind
   Call LoadData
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
Dim rcode As Long
Dim sData As String
Dim sCode As String
Dim sOutput As String

   GetData = False

   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   sCode = Trim$(txtPTypeCode.Text)
   'input Data
   If Not SASDAddVar(gSASc, pSASD, "PART_TYPE_CODE", sCode) Then GoTo BEFORE_EXIT
   
'    If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E6_GetPartType", pSASD, CALL_SERVICE_TIMEOUT)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , gSASc.GetLastError, vbExclamation, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSASc, "E6_GetPartType", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   sData = gSASc.SASDGetValue(rcode, "RET_CODE")
   Select Case val(sData)
      Case RET_INVALID_NOT_NULL To RET_INVALID_FORMAT ' 1001-1002
         GoTo BEFORE_EXIT
      Case RET_DUPLICATE_DATA ' 1003
         GoTo BEFORE_EXIT
      Case RET_DATA_NOT_FOUND ' 1004
         Call MsgBox(GetMsg(No_Data_Found), vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      Case RET_INVALID_PRECONDITION ' 1005
         GoTo BEFORE_EXIT
      Case RET_INVALID_DATABASE ' 1006
         GoTo BEFORE_EXIT
      Case RET_OVER_MAX_LIMIT_ROW ' 1007
         GoTo BEFORE_EXIT
      Case Not RET_OK
         Call MsgBox("Service Error")
         GoTo BEFORE_EXIT
   End Select

   'Output Data
   sOutput = gSASc.SASDGetValue(rcode, "PART_TYPE_CODE[0]")
   grdData.row = mCArray.FindPattern(CONST_TYPE_CODE, sOutput)
   GetData = True

   Call gSASc.SASDFree(pSASD)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim rowCount As Long
Dim sData As String
Dim pData() As String
Dim i As Long
   LoadData = False

   mCArray.Clear
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then
      Call MsgBox("SASD Clear Fail", vbExclamation, "Error")
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", "1") Then Call MsgBox("SASD AddVar Fail [SERVICE_OPTION]", vbExclamation, "Error"): GoTo BEFORE_EXIT
'    If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E6_LstPartType", pSASD, CALL_SERVICE_TIMEOUT)
'   If rcode <= 0 Then
'      Call MsgBox("SASD Call Service Error : " & gSASc.GetLastError)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSASc, "E6_LstPartType", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   sData = gSASc.SASDGetValue(rcode, "RET_CODE")
   If val(sData) = RET_DATA_NOT_FOUND Then
      sData = gSASc.SASDGetValue(rcode, "RET_MSG")
      GoTo BEFORE_EXIT
   End If
   sData = gSASc.SASDGetValue(rcode, "ROWS")
   rowCount = val(sData)

   ReDim pData(CONST_COL_COUNT - 1) As String

   For i = 0 To rowCount - 1
      pData(CONST_TYPE_CODE) = gSASc.SASDGetValue(rcode, "PART_TYPE_CODE" & "[" & i & "]")
      pData(CONST_TYPE_NAME) = gSASc.SASDGetValue(rcode, "PART_TYPE_NAME" & "[" & i & "]")
      pData(CONST_REMARK) = gSASc.SASDGetValue(rcode, "REMARK" & "[" & i & "]")
      pData(CONST_CREATE_USER) = gSASc.SASDGetValue(rcode, "CREATE_USER" & "[" & i & "]")
      pData(CONST_CREATE_DATE) = BCDate(gSASc.SASDGetValue(rcode, "CREATE_DATETIME" & "[" & i & "]"))
      pData(CONST_UPDATE_USER) = gSASc.SASDGetValue(rcode, "UPDATE_USER" & "[" & i & "]")
      pData(CONST_UPDATE_DATE) = BCDate(gSASc.SASDGetValue(rcode, "UPDATE_DATETIME" & "[" & i & "]"))
      pData(CONST_TYPE_ID) = gSASc.SASDGetValue(rcode, "PART_TYPE_ID" & "[" & i & "]")
      mCArray.Add pData
   Next i

   mCGridEx.Rebind
   LoadData = True

   If Not gSASc.SASDFree(pSASD) Then
      MsgBox "SASD Free Error : " & gSASc.GetLastError
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function


Private Sub GetOldParttype()
On Error GoTo ErrHandle

   txtPTypeCode.Text = mCArray(grdData.row, 0)
   txtPTypeName.Text = mCArray(grdData.row, 1)
   txtRemark.Text = mCArray(grdData.row, 2)
   txtUserCreate.Text = mCArray(grdData.row, 3)
   txtDateCreate.Text = mCArray(grdData.row, 4)
   txtUserUpdate.Text = mCArray(grdData.row, 5)
   txtDateUpdate.Text = mCArray(grdData.row, 6)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetOldParttype")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtPTypeName_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtPTypeName)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPTypeName_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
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

Private Sub FillData()
On Error GoTo ErrHandle

 
     If mCArray.ItemCount > 0 Then
         txtPTypeCode.Text = mCArray(grdData.row, 0)
         txtPTypeName.Text = mCArray(grdData.row, 1)
         txtRemark.Text = mCArray(grdData.row, 2)
         txtUserCreate.Text = mCArray(grdData.row, 3)
         txtDateCreate.Text = mCArray(grdData.row, 4)
         txtUserUpdate.Text = mCArray(grdData.row, 5)
         txtDateUpdate.Text = mCArray(grdData.row, 6)
      End If
      

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillData")
   Err.Raise gErrhandler.LastErrNo, "FillData", gErrhandler.LastErrMsg
End Sub
Private Sub CheckGrdData()
On Error GoTo ErrHandle

   If grdData.ItemCount > 0 Then
      grdData.row = 1
      grdData.SetFocus
      Call grdData_RowColChange(1, 1)
      grdData.RowSelected(0) = True
   Else
      mLock.UnlockUI
      cmdAdd.SetFocus
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckGrdData")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
