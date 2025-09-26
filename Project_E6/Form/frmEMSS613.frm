VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS613 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7590
   ClientLeft      =   795
   ClientTop       =   1770
   ClientWidth     =   11820
   LinkTopic       =   "Form3"
   ScaleHeight     =   7590
   ScaleWidth      =   11820
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10200
      TabIndex        =   7
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   135
      TabIndex        =   1
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1560
      TabIndex        =   2
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   3015
      TabIndex        =   3
      Top             =   6705
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   8775
      TabIndex        =   5
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdSearch1 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4455
      TabIndex        =   4
      Top             =   6720
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "ข้อมูลภาษีมูลค่าเพิ่ม"
      Height          =   6675
      Left            =   0
      TabIndex        =   8
      Top             =   0
      Width           =   11655
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Height          =   1125
         Left            =   180
         TabIndex        =   17
         Top             =   5070
         Width           =   11265
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Left            =   3435
            Style           =   1  'Graphical
            TabIndex        =   18
            TabStop         =   0   'False
            Top             =   270
            Width           =   375
         End
         Begin EMS.SmartTextBox txtVatRate 
            Height          =   315
            Left            =   5655
            TabIndex        =   19
            Top             =   240
            Width           =   300
            _ExtentX        =   529
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   0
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
            Left            =   2355
            TabIndex        =   20
            Top             =   600
            Width           =   7215
            _ExtentX        =   12726
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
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
         Begin MSMask.MaskEdBox dateData 
            Height          =   300
            Left            =   2355
            TabIndex        =   21
            Top             =   240
            Width           =   1035
            _ExtentX        =   1826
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
            BackStyle       =   0  'Transparent
            Caption         =   "อัตราภาษีมูลค่าเพิ่ม"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   1
            Left            =   4275
            TabIndex        =   25
            Top             =   300
            Width           =   1335
         End
         Begin VB.Label lblData 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่เริ่มใช้"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   0
            Left            =   1530
            TabIndex        =   24
            Top             =   300
            Width           =   780
         End
         Begin VB.Label lblData 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเหตุ"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   3
            Left            =   1635
            TabIndex        =   23
            Top             =   660
            Width           =   675
         End
         Begin VB.Label lblData 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "%"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   2
            Left            =   6000
            TabIndex        =   22
            Top             =   300
            Width           =   120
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
         Top             =   6300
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
         Top             =   105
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
         FormatStyle(1)  =   "frmEMSS613.frx":0000
         FormatStyle(2)  =   "frmEMSS613.frx":015C
         FormatStyle(3)  =   "frmEMSS613.frx":020C
         FormatStyle(4)  =   "frmEMSS613.frx":02C0
         FormatStyle(5)  =   "frmEMSS613.frx":0398
         FormatStyle(6)  =   "frmEMSS613.frx":0450
         ImageCount      =   0
         PrinterProperties=   "frmEMSS613.frx":0530
      End
      Begin VB.Label lblData 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้ปรับปรุง"
         Height          =   195
         Index           =   6
         Left            =   5600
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
         Index           =   7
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
         Index           =   5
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
         Index           =   4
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
      TabIndex        =   6
      Top             =   6720
      Width           =   1335
   End
End
Attribute VB_Name = "frmEMSS613"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mSCREEN_NO As String

Public mLogin As Boolean
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS613"
Private Const FORM_TITLE = "ข้อมูลภาษีมูลค่าเพิ่ม"
Private Const SCREEN_ID = "EMSS613"
Private Const CONST_COL_COUNT = 7
Private Const CONST_VAT_EFF_DATE = 0
Private Const CONST_VAT_RATE = 1
Private Const CONST_REMARK = 2
Private Const CONST_CREATE_USER = 3
Private Const CONST_CREATE_DATE = 4
Private Const CONST_UPDATE_USER = 5
Private Const CONST_UPDATE_DATE = 6

Private on_first_load As Boolean

Private mCGridEx As CGridEX
Private mCArray As CgrdArray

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
      iModeOld = Ready
   End If

   Call ClearField
   mLock.UnlockUI
   txtVatRate.SetFocus
   iMode = iModeOld
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   Call GetOldVat
   Call LoadData
   
   If grdData.ItemCount > 0 Then
      grdData.row = iRow
   End If
   
   mLock.UnlockUI
   If Not txtVatRate.enabled Then
      txtVatRate.enabled = True
   End If
   txtVatRate.SetFocus
     
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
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
   Dim iRow As Long
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   iRow = grdData.row
   
   If MyDeleteClick Then
      If grdData.ItemCount > 0 Then
         Call LoadData
         grdData.row = 1
         Call grdData_RowColChange(1, 1)
         grdData.RowSelected(0) = True
         Call FillData
         mLock.UnlockUI
         txtVatRate.SetFocus
      End If
   Else
      mLock.UnlockUI
      txtVatRate.SetFocus
      Call LoadData
      grdData.row = iRow
      Call FillData
      GoTo BEFORE_EXIT
   End If
   
   If grdData.ItemCount > 0 Then
      iMode = Ready
   Else
      iMode = Initial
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
         sData = Trim$(dateData.Text)
         If AddData Then
            Call LoadData
            
            grdData.row = mCArray.FindPattern(CONST_VAT_EFF_DATE, sData)
            If grdData.row = 1 Then
               Call grdData_RowColChange(1, 1)
               grdData.RowSelected(0) = True
            Else
               Call grdData_RowColChange(grdData.row, 1)
            End If
            
            Call FillData
            mLock.UnlockUI
            txtVatRate.SetFocus
         Else
'            Call LoadData
'            grdData.Row = iRow
'            Call FillData
            mLock.UnlockUI
            txtVatRate.SetFocus
            GoTo BEFORE_EXIT
         End If
      Case edit
         sData = Trim$(mCArray.DATA(grdData.RowIndex(grdData.row), CONST_VAT_EFF_DATE))
         If EditData Then
            Call LoadData
            
            grdData.row = mCArray.FindPattern(CONST_VAT_EFF_DATE, sData)
            If grdData.row = 1 Then
               Call grdData_RowColChange(1, 1)
               grdData.RowSelected(0) = True
            Else
               Call grdData_RowColChange(grdData.row, 1)
            End If
            
            Call FillData
            mLock.UnlockUI
            txtVatRate.SetFocus
         Else
'            Call LoadData
'            grdData.Row = iRow
'            Call FillData
            mLock.UnlockUI
            txtVatRate.SetFocus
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


Private Sub dateData_GotFocus()
On Error GoTo ErrHandle
   If dateData.Text <> "" Then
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

   on_first_load = True
   
   mSCREEN_NO = SCREEN_ID '& "-" & gCurrBudgetEquipType
   Me.tag = mSCREEN_NO
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch1.tag = "SEARCH"
   
   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   
   Call InitForm_Style(Me, True, True)
   cmdDate.Picture = LoadResPicture("CALENDAR", 0)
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
   Set frmEMSS613 = Nothing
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

'-------------------------------------------------------------------------------------------------
'                                           Grid_Event
'-------------------------------------------------------------------------------------------------
Private Sub grdData_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
   If Not mCArray Is Nothing Then
      If mCArray.ItemCount > 0 And grdData.row > 0 Then
         dateData.Text = mCArray(grdData.row, 0)
         txtVatRate.Text = mCArray(grdData.row, 1)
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
   dateData.Text = "__/__/____"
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

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่เริ่มใช้", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "อัตราภาษีมูลค่าเพิ่ม (%)", 1, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเหตุ", 3, jgexAlignLeft)
   m_TotalWidth = 5

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)


   Call mCArray.Init(7)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   Call mCGridEx.Rebind
   mCGridEx.ColumnFormat(CONST_VAT_EFF_DATE + 1) = cfNone
   mCGridEx.ColumnFormat(CONST_VAT_RATE + 1) = cfNone
   mCGridEx.ColumnFormat(CONST_REMARK + 1) = cfNone


 grdData.Columns(CONST_REMARK + 1).Width = 5910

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
         'DateData
         dateData.enabled = False
         cmdDate.enabled = False
         
         If grdData.ItemCount > 0 Then
            mLock.UnlockUI
            cmdSearch1.enabled = False
            cmdSearch1.Visible = False
            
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
         'DateData
         dateData.enabled = True
         cmdDate.enabled = True
         If dateData.enabled And dateData.Visible Then
            dateData.SetFocus
         End If
      Case edit
         'Textbox
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               obj.enabled = True
               obj.Locked = False
            End If
         Next obj
         'DateData
         dateData.enabled = False
         cmdDate.enabled = False
         If txtVatRate.enabled And txtVatRate.Visible Then
            txtVatRate.SetFocus
         End If
      Case Ready
         'Textbox
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               obj.enabled = False
               obj.Locked = True
            End If
         Next obj
         'DateData
         dateData.enabled = False
         cmdDate.enabled = False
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
   If ((Trim$(dateData.Text) = "") Or (Trim$(dateData.Text) = "__/__/____")) Then
      Call MsgBox(GetMsg(Missing_Data, lblData(0).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      dateData.SetFocus
      GoTo BEFORE_EXIT
   ElseIf Not Validate_Date(Trim$(dateData.Text)) Then
      'Call MsgBox("ข้อมูลวันที่เริ่มใช้ไม่ถูกต้อง", vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      dateData.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(txtVatRate.Text) = "" Then
      Call MsgBox(GetMsg(Missing_Data, lblData(1).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtVatRate.SetFocus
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
Dim lngOutCode As Long
Dim sDate As String, sVatRate As String, sMark As String
Dim sData As String
Dim rowCount As Long
Dim pData() As String
Dim i As Long
   AddData = False

   sDate = BC2EngDate(Trim$(dateData.Text))
   sVatRate = Trim$(txtVatRate.Text)
   sMark = Trim$(txtRemark.Text)

   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then Call MsgBox("SASD Clear Fail", vbExclamation, "Error"): GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "VAT_EFF_DATE", sDate) Then Call MsgBox("SASD AddVar Fail [VAT_EFF_DATE]", vbExclamation, "Error"): GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "VAT_RATE", sVatRate) Then Call MsgBox("SASD AddVar Fail [VAT_RATE]", vbExclamation, "Error"): GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "REMARK", sMark) Then Call MsgBox("SASD AddVar Fail [REMARK]", vbExclamation, "Error"): GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", "1") Then Call MsgBox("SASD AddVar Fail [SERVICE_OPTION]", vbExclamation, "Error"): GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
'    If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSASc, "E6_InsVat", pSASD, lngOutCode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Insert(gSASc, lngOutCode) Then
'      GoTo BEFORE_EXIT
   End If

   mCArray.Clear
'   sData = gSASc.SASDGetValue(lngOutCode, "ROWS")
'   Rowcount = val(sData)
'
'   ReDim pData(CONST_COL_COUNT - 1) As String
'
'   For i = 0 To Rowcount - 1
'      pData(CONST_VAT_EFF_DATE) = BCDate(gSASc.SASDGetValue(lngOutCode, "VAT_EFF_DATE" & "[" & i & "]"))
'      pData(CONST_VAT_RATE) = gSASc.SASDGetValue(lngOutCode, "VAT_RATE" & "[" & i & "]")
'      pData(CONST_REMARK) = gSASc.SASDGetValue(lngOutCode, "REMARK" & "[" & i & "]")
'      pData(CONST_CREATE_USER) = gSASc.SASDGetValue(lngOutCode, "CREATE_USER" & "[" & i & "]")
'      pData(CONST_CREATE_DATE) = BCDate(gSASc.SASDGetValue(lngOutCode, "CREATE_DATETIME" & "[" & i & "]"))
'      pData(CONST_UPDATE_USER) = gSASc.SASDGetValue(lngOutCode, "UPDATE_USER" & "[" & i & "]")
'      pData(CONST_UPDATE_DATE) = BCDate(gSASc.SASDGetValue(lngOutCode, "UPDATE_DATETIME" & "[" & i & "]"))
'      mCArray.Add pData
'   Next i
'
'   mCGridEx.Rebind
   Call LoadData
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
Dim sDate As String, sVatRate As String, sMark As String
Dim sData As String
Dim rowCount As Long
Dim pData() As String
Dim i As Long
   EditData = False
   'sDate = BC2EngDate(Trim$(dateData.Text))
   sDate = DateDMY2YMD(Trim$(dateData.Text))
   sVatRate = Trim$(txtVatRate.Text)
   sMark = Trim$(txtRemark.Text)

   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then Call MsgBox("SASD Clear Fail", vbExclamation, "Error"): GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "VAT_EFF_DATE", sDate) Then Call MsgBox("SASD AddVar Fail [VAT_EFF_DATE]", vbExclamation, "Error"): GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "VAT_RATE", sVatRate) Then Call MsgBox("SASD AddVar Fail [VAT_RATE]", vbExclamation, "Error"): GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "REMARK", sMark) Then Call MsgBox("SASD AddVar Fail [REMARK]", vbExclamation, "Error"): GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", "1") Then Call MsgBox("SASD AddVar Fail [SERVICE_OPTION]", vbExclamation, "Error"): GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
'    If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSASc, "E6_UpdVat", pSASD, lngOutCode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Update(gSASc, lngOutCode) Then
'      GoTo BEFORE_EXIT
   End If
   mCArray.Clear
'   sData = gSASc.SASDGetValue(lngOutCode, "ROWS")
'   Rowcount = val(sData)
'
'   ReDim pData(CONST_COL_COUNT - 1) As String
'
'   For i = 0 To Rowcount - 1
'      pData(CONST_VAT_EFF_DATE) = BCDate(EngDate(gSASc.SASDGetValue(lngOutCode, "VAT_EFF_DATE" & "[" & i & "]")))
'      pData(CONST_VAT_RATE) = gSASc.SASDGetValue(lngOutCode, "VAT_RATE" & "[" & i & "]")
'      pData(CONST_REMARK) = gSASc.SASDGetValue(lngOutCode, "REMARK" & "[" & i & "]")
'      pData(CONST_CREATE_USER) = gSASc.SASDGetValue(lngOutCode, "CREATE_USER" & "[" & i & "]")
'      pData(CONST_CREATE_DATE) = ThaiDate(gSASc.SASDGetValue(lngOutCode, "CREATE_DATETIME" & "[" & i & "]"))
'      pData(CONST_UPDATE_USER) = gSASc.SASDGetValue(lngOutCode, "UPDATE_USER" & "[" & i & "]")
'      pData(CONST_UPDATE_DATE) = ThaiDate(gSASc.SASDGetValue(lngOutCode, "UPDATE_DATETIME" & "[" & i & "]"))
'      mCArray.Add pData
'   Next i
''
'   mCGridEx.Rebind
   Call LoadData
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
Dim sDate As String
Dim sData As String
Dim rowCount As Long
Dim pData() As String
Dim num_present_row As Long
Dim i As Long
   DeleteData = False
   
   num_present_row = grdData.ItemCount
   
   sDate = Trim$(mCArray.DATA(grdData.RowIndex(grdData.row), CONST_VAT_EFF_DATE))
   sDate = BC2EngDate(sDate)
   pSASD = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "VAT_EFF_DATE", sDate) Then GoTo BEFORE_EXIT
   
'    If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSASc, "E6_DelVat", pSASD, lngOutCode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Delete(gSASc, lngOutCode) Then
'      GoTo BEFORE_EXIT
   End If
   
   mCArray.Clear
'   sData = gSASc.SASDGetValue(lngOutCode, "ROWS")
'   Rowcount = val(sData)
'
'   ReDim pData(CONST_COL_COUNT - 1) As String
'
'   For i = 0 To Rowcount - 1
'      pData(CONST_VAT_EFF_DATE) = BCDate(gSASc.SASDGetValue(lngOutCode, "VAT_EFF_DATE" & "[" & i & "]"))
'      pData(CONST_VAT_RATE) = gSASc.SASDGetValue(lngOutCode, "VAT_RATE" & "[" & i & "]")
'      pData(CONST_REMARK) = gSASc.SASDGetValue(lngOutCode, "REMARK" & "[" & i & "]")
'      pData(CONST_CREATE_USER) = gSASc.SASDGetValue(lngOutCode, "CREATE_USER" & "[" & i & "]")
'      pData(CONST_CREATE_DATE) = BCDate(gSASc.SASDGetValue(lngOutCode, "CREATE_DATETIME" & "[" & i & "]"))
'      pData(CONST_UPDATE_USER) = gSASc.SASDGetValue(lngOutCode, "UPDATE_USER" & "[" & i & "]")
'      pData(CONST_UPDATE_DATE) = BCDate(gSASc.SASDGetValue(lngOutCode, "UPDATE_DATETIME" & "[" & i & "]"))
'      mCArray.Add pData
'   Next i
'
'   mCGridEx.Rebind
   
   If num_present_row > 1 Then 'if num_present_row = 1 then after delete it is 0 row so not load data
      Call LoadData
   Else
      Call ClearField
      Call InitGrid
      mLock.UnlockUI
      cmdAdd.SetFocus
   End If
   
   DeleteData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   Err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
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
'   rcode = gSASc.CallService("E6_LstVat", pSASD, 60)
'   If rcode <= 0 Then
'      Call MsgBox("SASD Call Service Error : " & gSASc.GetLastError)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSASc, "E6_LstVat", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   sData = gSASc.SASDGetValue(rcode, "RET_CODE")
   If val(sData) = RET_DATA_NOT_FOUND Then
      sData = gSASc.SASDGetValue(rcode, "RET_MSG")
      GoTo BEFORE_EXIT
   End If
   sData = gSASc.SASDGetValue(rcode, "ROWS")
   rowCount = val(sData)

   ReDim pData(CONST_COL_COUNT - 1) As String

   For i = 0 To rowCount - 1
      pData(CONST_VAT_EFF_DATE) = BCDate(gSASc.SASDGetValue(rcode, "VAT_EFF_DATE" & "[" & i & "]"))
      pData(CONST_VAT_RATE) = gSASc.SASDGetValue(rcode, "VAT_RATE" & "[" & i & "]")
      pData(CONST_REMARK) = gSASc.SASDGetValue(rcode, "REMARK" & "[" & i & "]")
      pData(CONST_CREATE_USER) = gSASc.SASDGetValue(rcode, "CREATE_USER" & "[" & i & "]")
      pData(CONST_CREATE_DATE) = BCDate(gSASc.SASDGetValue(rcode, "CREATE_DATETIME" & "[" & i & "]"))
      pData(CONST_UPDATE_USER) = gSASc.SASDGetValue(rcode, "UPDATE_USER" & "[" & i & "]")
      pData(CONST_UPDATE_DATE) = BCDate(gSASc.SASDGetValue(rcode, "UPDATE_DATETIME" & "[" & i & "]"))
      mCArray.Add pData
   Next i
'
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


'   mavarData(1, 1) = "01/01/2540": mavarData(2, 1) = "7": mavarData(3, 1) = "ประกาศตามหนังสือหมายเลข 1/2540"
'   mavarData(1, 2) = "01/01/2541": mavarData(2, 2) = "10": mavarData(3, 2) = "ประกาศตามหนังสือหมายเลข 1/2541"
'   mavarData(1, 3) = "01/01/2542": mavarData(2, 3) = "7": mavarData(3, 3) = "ประกาศตามหนังสือหมายเลข 1/2542"

Private Sub GetOldVat()
On Error GoTo ErrHandle

   dateData.Text = mCArray(grdData.row, 0)
   txtVatRate.Text = mCArray(grdData.row, 1)
   txtRemark.Text = mCArray(grdData.row, 2)
   txtUserCreate.Text = mCArray(grdData.row, 3)
   txtDateCreate.Text = mCArray(grdData.row, 4)
   txtUserUpdate.Text = mCArray(grdData.row, 5)
   txtDateUpdate.Text = mCArray(grdData.row, 6)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetOldVat")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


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

Private Sub txtVatRate_GotFocus()
On Error GoTo ErrHandle
   If txtVatRate.Text <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtVatRate)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtVatRate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub FillData()
On Error GoTo ErrHandle

 
       If mCArray.ItemCount > 0 Then
         dateData.Text = mCArray(grdData.row, 0)
         txtVatRate.Text = mCArray(grdData.row, 1)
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
