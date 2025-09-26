VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS422 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7470
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   12600
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7470
   ScaleWidth      =   12600
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10290
      TabIndex        =   36
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10290
      TabIndex        =   35
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   8940
      TabIndex        =   34
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1350
      TabIndex        =   33
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   32
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2700
      TabIndex        =   31
      Top             =   6720
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6675
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11685
      Begin VB.Frame Frame1 
         BackColor       =   &H00FFFFFF&
         Height          =   5565
         Left            =   60
         TabIndex        =   11
         Top             =   450
         Width           =   11445
         Begin VB.PictureBox Picture1 
            Height          =   0
            Left            =   0
            ScaleHeight     =   0
            ScaleWidth      =   0
            TabIndex        =   17
            Top             =   0
            Width           =   0
         End
         Begin VB.CheckBox chkUserflag 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ใช้งาน"
            Height          =   195
            Left            =   2940
            TabIndex        =   16
            Top             =   5180
            Width           =   855
         End
         Begin VB.ComboBox cboSurveyTypeIns 
            Appearance      =   0  'Flat
            Height          =   315
            Left            =   2940
            Style           =   2  'Dropdown List
            TabIndex        =   15
            Top             =   3210
            Width           =   4500
         End
         Begin VB.CommandButton cmdView 
            Caption         =   "..."
            Height          =   315
            Left            =   6510
            TabIndex        =   12
            Top             =   4380
            Width           =   405
         End
         Begin EMS.SmartTextBox txtUnitName 
            Height          =   315
            Left            =   4680
            TabIndex        =   13
            TabStop         =   0   'False
            Top             =   4380
            Width           =   1785
            _ExtentX        =   3149
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
            Left            =   2940
            TabIndex        =   14
            Top             =   4770
            Width           =   7965
            _ExtentX        =   14049
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin GridEX20.GridEX grdData 
            Height          =   2835
            Left            =   60
            TabIndex        =   18
            Top             =   150
            Width           =   11310
            _ExtentX        =   19950
            _ExtentY        =   5001
            Version         =   "2.0"
            BoundColumnIndex=   ""
            ReplaceColumnIndex=   ""
            EmptyRows       =   -1  'True
            ColumnAutoResize=   -1  'True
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
            FormatStyle(1)  =   "frmACCS422.frx":0000
            FormatStyle(2)  =   "frmACCS422.frx":015C
            FormatStyle(3)  =   "frmACCS422.frx":020C
            FormatStyle(4)  =   "frmACCS422.frx":02C0
            FormatStyle(5)  =   "frmACCS422.frx":0398
            FormatStyle(6)  =   "frmACCS422.frx":0450
            FormatStyle(7)  =   "frmACCS422.frx":0530
            ImageCount      =   0
            PrinterProperties=   "frmACCS422.frx":0550
         End
         Begin EMS.SmartTextBox txtSurveyName 
            Height          =   315
            Left            =   2940
            TabIndex        =   19
            Top             =   3990
            Width           =   7965
            _ExtentX        =   14049
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxLength       =   100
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
         Begin EMS.SmartTextBox txtSurveyCode 
            Height          =   315
            Left            =   2940
            TabIndex        =   20
            Top             =   3600
            Width           =   735
            _ExtentX        =   1296
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxLength       =   3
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
         Begin EMS.SmartTextBox txtUsefulLife 
            Height          =   315
            Left            =   2940
            TabIndex        =   21
            Top             =   4380
            Width           =   765
            _ExtentX        =   1349
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   100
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
         Begin EMS.SmartTextBox txtAssetSurveyId 
            Height          =   315
            Left            =   3720
            TabIndex        =   22
            Top             =   3600
            Visible         =   0   'False
            Width           =   825
            _ExtentX        =   1455
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   16777215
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
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "รหัสครุภัณฑ์สำรวจ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1550
            TabIndex        =   29
            Top             =   3660
            Width           =   1275
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ชื่อครุภัณฑ์สำรวจ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1640
            TabIndex        =   28
            Top             =   4050
            Width           =   1185
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "อายุการใช้งาน (ปี)"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1580
            TabIndex        =   27
            Top             =   4440
            Width           =   1245
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "สถานะ"
            Height          =   195
            Left            =   2360
            TabIndex        =   26
            Top             =   5180
            Width           =   465
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ประเภทครุภัณฑ์สำรวจ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1280
            TabIndex        =   25
            Top             =   3270
            Width           =   1545
         End
         Begin VB.Label Label8 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "หน่วยนับ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   3930
            TabIndex        =   24
            Top             =   4440
            Width           =   645
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "หมายเหตุ"
            Height          =   195
            Left            =   2150
            TabIndex        =   23
            Top             =   4830
            Width           =   675
         End
      End
      Begin VB.Frame Frame6 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Enabled         =   0   'False
         Height          =   345
         Left            =   60
         TabIndex        =   2
         Top             =   6210
         Width           =   11475
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   660
            TabIndex        =   3
            TabStop         =   0   'False
            Top             =   0
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   14737632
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
         Begin EMS.SmartTextBox txtCreateDate 
            Height          =   315
            Left            =   3510
            TabIndex        =   4
            TabStop         =   0   'False
            Top             =   0
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   14737632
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
         Begin EMS.SmartTextBox txtUpdateUser 
            Height          =   315
            Left            =   6420
            TabIndex        =   5
            TabStop         =   0   'False
            Top             =   0
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   14737632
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
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9660
            TabIndex        =   6
            TabStop         =   0   'False
            Top             =   0
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   14737632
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
         Begin VB.Label Label49 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   255
            Left            =   120
            TabIndex        =   10
            Top             =   0
            Width           =   555
         End
         Begin VB.Label Label48 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2820
            TabIndex        =   9
            Top             =   0
            Width           =   855
         End
         Begin VB.Label Label25 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8640
            TabIndex        =   8
            Top             =   0
            Width           =   915
         End
         Begin VB.Label Label38 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   255
            Left            =   5700
            TabIndex        =   7
            Top             =   0
            Width           =   735
         End
      End
      Begin VB.ComboBox cboSurveyTypeSrh 
         Appearance      =   0  'Flat
         Height          =   315
         Left            =   2400
         Style           =   2  'Dropdown List
         TabIndex        =   1
         Top             =   150
         Width           =   4500
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ประเภทครุภัณฑ์สำรวจ"
         ForeColor       =   &H000000FF&
         Height          =   195
         Left            =   720
         TabIndex        =   30
         Top             =   180
         Width           =   1545
      End
   End
End
Attribute VB_Name = "frmACCS422"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME As String = "frmACCS422"
Private Const SCREEN_ID As String = "ACCS422"
Private Const TITLE_NAME As String = "ข้อมูลครุภัณฑ์สำรวจ"
Private CountAct As Long
Private mSurveyTypeData() As OffEqType
Private mSurveyTypeData2() As OffEqType
Private Const Y_USEFLAG As String = "ใช้งาน"
Private Const N_USEFLAG As String = "ยกเลิก"


Private iMode As Enum_ScrMode
Private iModeList As Enum_ScrMode
Private mCGridEx As CGridEX
Private mCArray As CgrdArray

Private Enum COL
C_SURVEY_TYPE_CODE
C_SURVEY_TYPE_NAME
C_ASSET_SURVEY_CODE
C_ASSET_SURVEY_NAME
C_USEFUL_LIFE
C_UNIT_NAME
C_USE_FLAG
C_REMARK
C_ASSET_SURVEY_ID
C_SURVEY_TYPE_ID
C_UNIT_ID
C_UNIT_CODE
C_CREATE_USER
C_CREATE_DATETIME
C_UPDATE_USER
C_UPDATE_DATETIME
C_COUNT
End Enum

'GRID1
Private Const CONST_COL_COUNT = 3
Private Const CONST_1 = 0
Private Const CONST_2 = 1
Private Const CONST_3 = 2

Private out_1 As String
Private out_2 As String
Private out_3 As String

Private lng_1 As Long
Private lng_2 As Long
Private lng_3 As Long

Dim blnEOF As Boolean

'GRID2
Private Const CONST_COL_COUNT2 = 2
Private Const CONST_DETAIL = 0
Private Const CONST_AMOUNT = 1
Private out_DETAIL As String
Private out_AMOUNT As String
Private lng_DETAIL As Long
Private lng_AMOUNT As Long
Private mCGridEX2 As CGridEX
Private mCArray2 As CgrdArray
Dim blnEOF2 As Boolean

Private Sub cboSurveyTypeSrh_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If iMode = Add Then
      GoTo BEFORE_EXIT
   End If
   iMode = Initial
   Call ClearField
   If grdData.rowCount > 0 Then
      mCArray.Clear
      mCGridEx.Rebind
   End If
   
   
   If Not LoadData Then
      iMode = Initial
      Call ClearField
      If Not mLock Is Nothing Then mLock.UnlockUI
      If cboSurveyTypeSrh.Enabled Then cboSurveyTypeSrh.SetFocus
   Else
      iMode = Ready
      If Not mLock Is Nothing Then mLock.UnlockUI
      If grdData.Enabled Then grdData.SetFocus
   End If
      
BEFORE_EXIT:
   Call SetLocalMode(iMode)
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboSurveyTypeSrh_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboSurveyTypeSrh_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   iModeList = Initial
   If Not LoadData Then
      iMode = Initial
      Call ClearField
      If Not mLock Is Nothing Then mLock.UnlockUI
      If cboSurveyTypeSrh.Enabled Then cboSurveyTypeSrh.SetFocus
   Else
      iMode = Ready
      If Not mLock Is Nothing Then mLock.UnlockUI
      If grdData.Enabled Then grdData.SetFocus
   End If
   
   Call SetLocalMode(iMode)


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboSurveyTypeSrh_Click")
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

Private Sub cmdView_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call MyViewClick
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdView_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MyViewClick()
On Error GoTo ErrHandle
Dim frm As frmUnit
Set frm = New frmUnit

   frm.show vbModal
   
   'getdata[
   If frm.Choose Then
      txtUnitName.tag = frm.UnitID
      txtUnitName.Text = frm.UnitName
   End If
   ']
   
   Call Unload(frm)
   Set frm = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyViewClick")
   Err.Raise gErrhandler.LastErrNo, "MyView3Click", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = SCREEN_ID
   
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
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray

   Me.tag = SCREEN_ID

   iMode = accept
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   
   Call InitForm_Style(Me, True, True)
   Call InitGrid
   Call SetTabIndex
   
   iMode = Initial
   Call ClearField
   
   If LoadCboData Then
   
      cboSurveyTypeSrh.listindex = 0

      If Not LoadData(False) Then
         iMode = Initial
         
         If Not mLock Is Nothing Then mLock.UnlockUI
         If cboSurveyTypeSrh.Enabled And cboSurveyTypeSrh.Visible Then cboSurveyTypeSrh.SetFocus
      Else
         iMode = Ready
         
         If Not mLock Is Nothing Then mLock.UnlockUI
         If cboSurveyTypeSrh.Enabled And cboSurveyTypeSrh.Visible Then cboSurveyTypeSrh.SetFocus
      End If
      
      Call SetLocalMode(iMode)
      Call SetMode(Me, iMode)
      
      If cmdAdd.Enabled = False Then cboSurveyTypeSrh.Enabled = False
      
   Else
      Call SetLocalMode(iMode)
      Call SetMode(Me, iMode)
      cmdAdd.Visible = False
   End If
   
   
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
Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray
   Call Grid_Init_Default(grdData, True, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสประเภทครุภัณฑ์", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทครุภัณฑ์", 7, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสครุภัณฑ์สำรวจ", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อครุภัณฑ์สำรวจ", 8, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "อายุการใช้งาน", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยนับ", 3, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเหตุ", 5, jgexAlignLeft, , , False)
   
   m_TotalWidth = 33
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   Call mCArray.init(COL.C_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function LoadData(Optional ShowMsg As Boolean = True) As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim rowCount As Long
   Dim pData(COL.C_COUNT) As String
   Dim i As Long
   Dim sBudgetYear As String
   Dim cls As clsPipeData

   LoadData = False

   mCArray.Clear
      

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SURVEY_TYPE_ID", mSurveyTypeData(cboSurveyTypeSrh.listindex).id) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, "A4_LstAssetSurvey", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode, , , ShowMsg) Then GoTo BEFORE_EXIT
   
   rowCount = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT"))


   Set cls = New clsPipeData

   Call cls.init(gSaSc, ColumnPipe, rowCount, COL.C_COUNT, rcode)

   Call cls.SetValue(COL.C_ASSET_SURVEY_ID, "ASSET_SURVEY_ID")
   Call cls.SetValue(COL.C_SURVEY_TYPE_ID, "SURVEY_TYPE_ID")
   Call cls.SetValue(COL.C_SURVEY_TYPE_CODE, "SURVEY_TYPE_CODE")
   Call cls.SetValue(COL.C_SURVEY_TYPE_NAME, "SURVEY_TYPE_NAME")
   Call cls.SetValue(COL.C_ASSET_SURVEY_CODE, "ASSET_SURVEY_CODE")
   Call cls.SetValue(COL.C_ASSET_SURVEY_NAME, "ASSET_SURVEY_NAME")
   Call cls.SetValue(COL.C_USEFUL_LIFE, "USEFUL_LIFE")
   Call cls.SetValue(COL.C_UNIT_ID, "UNIT_ID")
   Call cls.SetValue(COL.C_UNIT_CODE, "UNIT_CODE")
   Call cls.SetValue(COL.C_UNIT_NAME, "UNIT_NAME")
   Call cls.SetValue(COL.C_REMARK, "REMARK")
   Call cls.SetValue(COL.C_USE_FLAG, "USE_FLAG")
   Call cls.SetValue(COL.C_CREATE_USER, "CREATE_USER")
   Call cls.SetValue(COL.C_CREATE_DATETIME, "CREATE_DATETIME")
   Call cls.SetValue(COL.C_UPDATE_USER, "UPDATE_USER")
   Call cls.SetValue(COL.C_UPDATE_DATETIME, "UPDATE_DATETIME")

   For i = 0 To rowCount - 1
      pData(COL.C_ASSET_SURVEY_ID) = cls.GetValue(COL.C_ASSET_SURVEY_ID)
      pData(COL.C_SURVEY_TYPE_ID) = cls.GetValue(COL.C_SURVEY_TYPE_ID)
      pData(COL.C_SURVEY_TYPE_CODE) = cls.GetValue(COL.C_SURVEY_TYPE_CODE)
      pData(COL.C_SURVEY_TYPE_NAME) = cls.GetValue(COL.C_SURVEY_TYPE_NAME)
      pData(COL.C_ASSET_SURVEY_CODE) = cls.GetValue(COL.C_ASSET_SURVEY_CODE)
      pData(COL.C_ASSET_SURVEY_NAME) = cls.GetValue(COL.C_ASSET_SURVEY_NAME)
      pData(COL.C_USEFUL_LIFE) = cls.GetValue(COL.C_USEFUL_LIFE)
      pData(COL.C_UNIT_ID) = cls.GetValue(COL.C_UNIT_ID)
      pData(COL.C_UNIT_CODE) = cls.GetValue(COL.C_UNIT_CODE)
      pData(COL.C_UNIT_NAME) = cls.GetValue(COL.C_UNIT_NAME)
      pData(COL.C_REMARK) = cls.GetValue(COL.C_REMARK)
      pData(COL.C_USE_FLAG) = cls.GetValue(COL.C_USE_FLAG)
      If pData(COL.C_USE_FLAG) = "Y" Then pData(COL.C_USE_FLAG) = Y_USEFLAG Else pData(COL.C_USE_FLAG) = N_USEFLAG
      pData(COL.C_CREATE_USER) = cls.GetValue(COL.C_CREATE_USER)
      pData(COL.C_CREATE_DATETIME) = ThaiDate(cls.GetValue(COL.C_CREATE_DATETIME))
      pData(COL.C_UPDATE_USER) = cls.GetValue(COL.C_UPDATE_USER)
      pData(COL.C_UPDATE_DATETIME) = ThaiDate(cls.GetValue(COL.C_UPDATE_DATETIME))
      mCArray.Add pData
   Next i

   LoadData = True

BEFORE_EXIT:
    mCGridEx.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCGridEx = Nothing
   Set mCArray = Nothing
   Set frmACCS422 = Nothing
   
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

Call FocusGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle

   Dim obj As control
   
   For Each obj In Me
         If obj.name <> cboSurveyTypeSrh.name Then Call ClearControlData(obj)
   Next obj
   
   
   'cboType.listindex = -1

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub SetLocalMode(Mode As Enum_ScrMode)
On Error GoTo ErrHandle

   '---------------- COMMAND ---------------
   Select Case Mode
      Case accept
         cmdAdd.Visible = False
         cmdAdd.Enabled = False
         cmdEdit.Visible = False
         cmdEdit.Enabled = False
         cmdDelete.Visible = False
         cmdDelete.Enabled = False
         cmdExit.Visible = True
         cmdExit.Enabled = True
         cmdSave.Visible = False
         cmdSave.Enabled = False
         cmdCancel.Visible = False
         cmdCancel.Enabled = False
   
      Case Initial
         cmdAdd.Visible = True
         cmdAdd.Enabled = True
         cmdEdit.Visible = False
         cmdEdit.Enabled = False
         cmdDelete.Visible = False
         cmdDelete.Enabled = False
         cmdExit.Visible = True
         cmdExit.Enabled = True
         cmdSave.Visible = False
         cmdSave.Enabled = False
         cmdCancel.Visible = False
         cmdCancel.Enabled = False


      Case Add
         cmdAdd.Visible = True
         cmdAdd.Enabled = False
         cmdEdit.Visible = False
         cmdEdit.Enabled = False
         cmdDelete.Visible = False
         cmdDelete.Enabled = False
         cmdExit.Visible = False
         cmdExit.Enabled = False
         cmdSave.Visible = True
         cmdSave.Enabled = True
         cmdCancel.Visible = True
         cmdCancel.Enabled = True



      Case Edit
         cmdAdd.Visible = False
         cmdAdd.Enabled = False
         cmdEdit.Visible = True
         cmdEdit.Enabled = False
         cmdDelete.Visible = False
         cmdDelete.Enabled = False
         cmdExit.Visible = False
         cmdExit.Enabled = False
         cmdSave.Visible = True
         cmdSave.Enabled = True
         cmdCancel.Visible = True
         cmdCancel.Enabled = True


      Case Ready
         cmdAdd.Visible = True
         cmdAdd.Enabled = True
         cmdEdit.Visible = True
         cmdEdit.Enabled = True
         cmdDelete.Visible = True
         cmdDelete.Enabled = True
         cmdExit.Visible = True
         cmdExit.Enabled = True
         cmdSave.Visible = False
         cmdSave.Enabled = False
         cmdCancel.Visible = False
         cmdCancel.Enabled = False


   End Select

' ---------------- CONTROL ---------------
   Select Case Mode
      Case accept
         Call setControl(False)
         
      Case Initial
         Call setControl(False)

      Case Add
         Call setControl(True)

      Case Edit
         Call setControl(True)

      Case Ready
         Call setControl(False)
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Sub setControl(pFlag As Boolean)
On Error GoTo ErrHandle

   cboSurveyTypeIns.Enabled = False
   txtSurveyCode.Enabled = pFlag
   txtSurveyName.Enabled = pFlag
   txtUsefulLife.Enabled = pFlag
   txtRemark.Enabled = pFlag
   chkUserflag.Enabled = pFlag
   cmdView.Enabled = pFlag

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "setControl")
   Err.Raise gErrhandler.LastErrNo, "setControl", gErrhandler.LastErrMsg
End Sub

Private Sub FocusGrid()
On Error GoTo ErrHandle
Dim row As Long
   
   row = grdData.row

   If row <= 0 Then
      cmdDelete.Enabled = False
      cmdEdit.Enabled = False
      GoTo BEFORE_EXIT
   Else
      cmdDelete.Enabled = cBoolTag(cmdDelete.tag)
      cmdEdit.Enabled = cBoolTag(cmdEdit.tag)
   End If

   txtCreateUser.Text = mCArray(row, COL.C_CREATE_USER)
   txtCreateDate.Text = mCArray(row, COL.C_CREATE_DATETIME)
   txtUpdateUser.Text = mCArray(row, COL.C_UPDATE_USER)
   txtUpdateDate.Text = mCArray(row, COL.C_UPDATE_DATETIME)

   txtAssetSurveyId.Text = mCArray(row, COL.C_ASSET_SURVEY_ID)
   cboSurveyTypeIns.Text = mCArray(row, COL.C_SURVEY_TYPE_NAME)
   txtSurveyCode.Text = mCArray(row, COL.C_ASSET_SURVEY_CODE)
   txtSurveyName.Text = mCArray(row, COL.C_ASSET_SURVEY_NAME)
   txtUsefulLife.Text = mCArray(row, COL.C_USEFUL_LIFE)
   txtRemark.Text = mCArray(row, COL.C_REMARK)
   txtUnitName.Text = mCArray(row, COL.C_UNIT_NAME)
   txtUnitName.tag = mCArray(row, COL.C_UNIT_ID)
   
   Select Case mCArray(row, COL.C_USE_FLAG)
      Case Y_USEFLAG
         chkUserflag.value = 1
      Case N_USEFLAG
         chkUserflag.value = 0
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FocusGrid")
   Err.Raise gErrhandler.LastErrNo, "FocusGrid", gErrhandler.LastErrMsg
End Sub


Private Sub cmdAdd_Click()
On Error GoTo ErrHandle

   iMode = Add
   
   Call ClearField

   Call SetLocalMode(iMode)
   Call setControl(True)
   grdData.Enabled = False
   cboSurveyTypeSrh.Enabled = False
   chkUserflag.value = 1
   cboSurveyTypeIns.Text = cboSurveyTypeSrh.Text
   
   txtSurveyCode.SetFocus
   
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
   If Not mLock.LockUI Then
      Exit Sub
   End If
   grdData.Enabled = True
   cboSurveyTypeSrh.Enabled = True
   If iMode = Add Then
      If mCArray.ItemCount = 0 Then
         iMode = Initial
         ClearField
         Call SetLocalMode(iMode)
         GoTo BEFORE_EXIT
   End If
      If Not LoadData Then
         iMode = Initial
      Else
         iMode = Ready
      End If
      
   ElseIf iMode = Edit Then
      If Not LoadData Then
         grdData.Enabled = True
         iMode = Initial
      Else
         grdData.Enabled = True
         iMode = Ready
      End If
   End If
   
   Call SetLocalMode(iMode)
   
   If Not LoadData Then
      iMode = Initial
      If Not mLock Is Nothing Then mLock.UnlockUI
   Else
      iMode = Ready
      If Not mLock Is Nothing Then mLock.UnlockUI
      If grdData.Enabled Then grdData.SetFocus
   End If
   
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

Private Sub SetTabIndex()
On Error GoTo ErrHandle

   Dim Index As Integer
   
   Index = 0
   cboSurveyTypeSrh.tabIndex = Index
   Index = Index + 1
   grdData.tabIndex = Index
   Index = Index + 1
   
   cboSurveyTypeIns.tabIndex = Index
   Index = Index + 1
   txtSurveyCode.tabIndex = Index
   Index = Index + 1
   txtSurveyName.tabIndex = Index
   Index = Index + 1
   txtUsefulLife.tabIndex = Index
   Index = Index + 1
   txtUnitName.tabIndex = Index
   Index = Index + 1
   cmdView.tabIndex = Index
   Index = Index + 1
   txtRemark.tabIndex = Index
   Index = Index + 1
   chkUserflag.tabIndex = Index
   Index = Index + 1

   cmdAdd.tabIndex = Index
   Index = Index + 1
   cmdEdit.tabIndex = Index
   Index = Index + 1
   cmdDelete.tabIndex = Index
   Index = Index + 1
   cmdExit.tabIndex = Index
   Index = Index + 1
   cmdSave.tabIndex = Index
   Index = Index + 1
   cmdCancel.tabIndex = Index

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   Err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub cmdSave_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim str As String
   
   If Not validateData Then
      GoTo BEFORE_EXIT
   End If
   str = txtSurveyCode.Text
   
'========================
   If Not SaveData Then
      GoTo BEFORE_EXIT
   End If
'========================
   
   If Not LoadData Then
            Call ClearField
            iMode = Initial
            SetLocalMode (iMode)
   GoTo BEFORE_EXIT
   End If
   
'========================
   iMode = Ready

   grdData.row = mCArray.FindPattern(COL.C_ASSET_SURVEY_CODE, str)
   Call SetLocalMode(iMode)
   grdData.Enabled = True
   cboSurveyTypeSrh.Enabled = True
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

Private Function SaveData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim i As Long
   Dim retCode As Long
   Dim retMsg As String

   SaveData = False

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SURVEY_TYPE_ID", mSurveyTypeData2(cboSurveyTypeIns.listindex).id) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ASSET_SURVEY_CODE", Trim$(txtSurveyCode.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ASSET_SURVEY_NAME", Trim$(txtSurveyName.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USEFUL_LIFE", Trim$(txtUsefulLife.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "UNIT_ID", txtUnitName.tag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REMARK", Trim$(txtRemark.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   
   If chkUserflag.value = 1 Then
   If Not SASDAddVar(gSaSc, pSASD, "USE_FLAG", "Y") Then GoTo BEFORE_EXIT
   Else: If Not SASDAddVar(gSaSc, pSASD, "USE_FLAG", "N") Then GoTo BEFORE_EXIT
   End If
   
   If iMode = Add Then
      If Not modUtil.CallService(gSaSc, "A4_InsAssetSurvey", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
      If Not SASDShow_Return_Insert(gSaSc, rcode, retCode, retMsg) Then
         If retCode = RET_DUPLICATE_DATA Then
               If SASDGetValue(gSaSc, rcode, "FIELD") = "ASSET_SURVEY_CODE" Then
               mLock.UnlockUI
               If txtSurveyCode.Enabled And txtSurveyCode.Visible Then txtSurveyCode.SetFocus
               ElseIf SASDGetValue(gSaSc, rcode, "FIELD") = "ASSET_SURVEY_NAME" Then
               mLock.UnlockUI
               If txtSurveyName.Enabled And txtSurveyName.Visible Then txtSurveyName.SetFocus
               End If
         End If
      GoTo BEFORE_EXIT
      End If
   Else: iMode = Edit
      If Not SASDAddVar(gSaSc, pSASD, "ASSET_SURVEY_ID", Trim$(txtAssetSurveyId.Text)) Then GoTo BEFORE_EXIT
      If Not modUtil.CallService(gSaSc, "A4_UpdAssetSurvey", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT
      If Not SASDShow_Return_Update(gSaSc, rcode, retCode, retMsg) Then
               If retCode = RET_DUPLICATE_DATA Then
               If SASDGetValue(gSaSc, rcode, "FIELD") = "ASSET_SURVEY_CODE" Then
               mLock.UnlockUI
               If txtSurveyCode.Enabled And txtSurveyCode.Visible Then txtSurveyCode.SetFocus
               ElseIf SASDGetValue(gSaSc, rcode, "FIELD") = "ASSET_SURVEY_NAME" Then
               mLock.UnlockUI
               If txtSurveyName.Enabled And txtSurveyName.Visible Then txtSurveyName.SetFocus
               End If
         End If
      GoTo BEFORE_EXIT
      End If
   End If

   SaveData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "SaveData")
   Err.Raise gErrhandler.LastErrNo, "SaveData", gErrhandler.LastErrMsg
End Function

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle

   iMode = Edit

   Call SetLocalMode(iMode)
   
   grdData.Enabled = False
   cboSurveyTypeSrh.Enabled = False
   txtSurveyCode.SetFocus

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
   
   Dim sRow As String
   sRow = grdData.row
   
   Dim sDetail As String
   sDetail = " "
   
   If MsgBox(GetMsg(Delete_Data_Confirm, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   If Not DeleteData Then GoTo BEFORE_EXIT
   
   Call ClearField
   If grdData.rowCount > 0 Then
      mCArray.Clear
      mCGridEx.Rebind
   End If

    If Not LoadData Then
         iMode = Initial
         Call SetLocalMode(iMode)
         GoTo BEFORE_EXIT
      Else
         iMode = Ready
         Call SetLocalMode(iMode)
   End If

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

Private Function DeleteData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long

   DeleteData = False
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ASSET_SURVEY_ID", Trim$(txtAssetSurveyId.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "A4_DelAssetSurvey", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Delete(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   DeleteData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   Err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function

Private Function validateData() As Boolean
On Error GoTo ErrHandle

   validateData = False
   
   Dim i As Long
   
   If txtSurveyCode.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, Label3.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtSurveyCode.Enabled Then txtSurveyCode.SetFocus
      GoTo BEFORE_EXIT
   End If

   If txtSurveyName.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, Label2.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtSurveyName.Enabled Then txtSurveyName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtUsefulLife.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, Label1.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtUsefulLife.Enabled Then txtUsefulLife.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If val(Trim$(txtUsefulLife.Text)) <= 0 Then
      Call MsgBox(GetMsg(Invalid_Data, Label1.Caption, "  ข้อมูล" & Label1.Caption & " ต้องมีค่ามากกว่าศูนย์ โปรดระบุใหม่"), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtUsefulLife.Enabled Then txtUsefulLife.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If txtUnitName.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, Label8.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cmdView.Enabled Then cmdView.SetFocus
      GoTo BEFORE_EXIT
   End If

   validateData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function


Private Function LoadCboData() As Boolean
On Error GoTo ErrHandle
LoadCboData = False

   If Not LoadCboSurveyType(cboSurveyTypeSrh, mSurveyTypeData, False, False) Then GoTo BEFORE_EXIT
   If Not LoadCboSurveyType(cboSurveyTypeIns, mSurveyTypeData2, False, False) Then GoTo BEFORE_EXIT

LoadCboData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadCboData")
   Err.Raise gErrhandler.LastErrNo, "LoadCboData", gErrhandler.LastErrMsg
End Function


