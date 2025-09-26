VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS425 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7470
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   12600
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7470
   ScaleWidth      =   12600
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2730
      TabIndex        =   25
      Top             =   6705
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   30
      TabIndex        =   24
      Top             =   6705
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1380
      TabIndex        =   23
      Top             =   6705
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   8970
      TabIndex        =   22
      Top             =   6705
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6675
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11685
      Begin VB.ComboBox cboEQtype 
         Appearance      =   0  'Flat
         Height          =   315
         Left            =   2400
         Style           =   2  'Dropdown List
         TabIndex        =   30
         Top             =   150
         Width           =   4500
      End
      Begin VB.Frame Frame6 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Enabled         =   0   'False
         Height          =   345
         Left            =   60
         TabIndex        =   12
         Top             =   6210
         Width           =   11475
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   660
            TabIndex        =   13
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
            TabIndex        =   14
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
            TabIndex        =   15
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
            TabIndex        =   16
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
         Begin VB.Label Label38 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   255
            Left            =   5700
            TabIndex        =   20
            Top             =   0
            Width           =   735
         End
         Begin VB.Label Label25 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8640
            TabIndex        =   19
            Top             =   0
            Width           =   915
         End
         Begin VB.Label Label48 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2820
            TabIndex        =   18
            Top             =   0
            Width           =   855
         End
         Begin VB.Label Label49 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   255
            Left            =   120
            TabIndex        =   17
            Top             =   0
            Width           =   555
         End
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H00FFFFFF&
         Height          =   5565
         Left            =   60
         TabIndex        =   1
         Top             =   450
         Width           =   11445
         Begin VB.CheckBox chkIntangibleFlag 
            BackColor       =   &H00FFFFFF&
            Caption         =   "สินทรัพย์ไม่มีตัวตน"
            Height          =   225
            Left            =   7680
            TabIndex        =   37
            Top             =   3270
            Width           =   1665
         End
         Begin VB.CommandButton cmdView 
            Caption         =   "..."
            Height          =   300
            Left            =   6510
            TabIndex        =   35
            Top             =   4380
            Width           =   405
         End
         Begin EMS.SmartTextBox txtUnitNameAccs425 
            Height          =   315
            Left            =   4680
            TabIndex        =   34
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
         Begin EMS.SmartTextBox txtRemarkAccs425 
            Height          =   315
            Left            =   2940
            TabIndex        =   32
            Top             =   4770
            Width           =   6405
            _ExtentX        =   11298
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
         Begin VB.ComboBox cboEQtypeAccs425 
            Appearance      =   0  'Flat
            Height          =   315
            Left            =   2940
            Style           =   2  'Dropdown List
            TabIndex        =   28
            Top             =   3210
            Width           =   4500
         End
         Begin VB.CheckBox chkUserflagAccs425 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ใช้งาน"
            Height          =   375
            Left            =   2940
            TabIndex        =   3
            Top             =   5070
            Width           =   855
         End
         Begin VB.PictureBox Picture1 
            Height          =   0
            Left            =   0
            ScaleHeight     =   0
            ScaleWidth      =   0
            TabIndex        =   2
            Top             =   0
            Width           =   0
         End
         Begin GridEX20.GridEX grdData 
            Height          =   2835
            Left            =   60
            TabIndex        =   4
            Top             =   150
            Width           =   11310
            _ExtentX        =   19950
            _ExtentY        =   5001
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
            FormatStyle(1)  =   "frmACCS425.frx":0000
            FormatStyle(2)  =   "frmACCS425.frx":015C
            FormatStyle(3)  =   "frmACCS425.frx":020C
            FormatStyle(4)  =   "frmACCS425.frx":02C0
            FormatStyle(5)  =   "frmACCS425.frx":0398
            FormatStyle(6)  =   "frmACCS425.frx":0450
            FormatStyle(7)  =   "frmACCS425.frx":0530
            ImageCount      =   0
            PrinterProperties=   "frmACCS425.frx":0550
         End
         Begin EMS.SmartTextBox txtEQnameAccs425 
            Height          =   315
            Left            =   2940
            TabIndex        =   5
            Top             =   3990
            Width           =   6405
            _ExtentX        =   11298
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
         Begin EMS.SmartTextBox txtEQcodeAccs425 
            Height          =   315
            Left            =   2940
            TabIndex        =   6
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
         Begin EMS.SmartTextBox txtULAccs425 
            Height          =   315
            Left            =   2940
            TabIndex        =   7
            Top             =   4380
            Width           =   765
            _ExtentX        =   1349
            _ExtentY        =   556
            Alignment       =   1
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
         Begin EMS.SmartTextBox txtEQIDAccs425 
            Height          =   315
            Left            =   3720
            TabIndex        =   36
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
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "หมายเหตุ"
            Height          =   195
            Left            =   2115
            TabIndex        =   33
            Top             =   4770
            Width           =   675
         End
         Begin VB.Label Label8 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "หน่วยนับ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   3930
            TabIndex        =   29
            Top             =   4440
            Width           =   645
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ประเภทครุภัณฑ์"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1680
            TabIndex        =   27
            Top             =   3270
            Width           =   1110
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "สถานะ"
            Height          =   195
            Left            =   2325
            TabIndex        =   11
            Top             =   5130
            Width           =   465
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "อายุการใช้งาน (ปี)"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1545
            TabIndex        =   10
            Top             =   4440
            Width           =   1245
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ชื่อครุภัณฑ์เครื่องใช้สำนักงาน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   750
            TabIndex        =   9
            Top             =   4050
            Width           =   2040
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "รหัสครุภัณฑ์เครื่องใช้สำนักงาน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   660
            TabIndex        =   8
            Top             =   3630
            Width           =   2130
         End
      End
      Begin VB.Label Label6 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ประเภทครุภัณฑ์"
         ForeColor       =   &H000000FF&
         Height          =   315
         Left            =   1050
         TabIndex        =   31
         Top             =   180
         Width           =   1215
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10320
      TabIndex        =   26
      Top             =   6705
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10320
      TabIndex        =   21
      Top             =   6705
      Width           =   1335
   End
End
Attribute VB_Name = "frmACCS425"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME As String = "frmACCS425"
Private Const SCREEN_ID As String = "ACCS425"
Private Const TITLE_NAME As String = "ข้อมูลครุภัณฑ์เครื่องใช้สำนักงาน"
Private CountAct As Long
Private mOffTypeData() As OffEqType
Private mOffTypeData2() As OffEqType
Private Const Y_USEFLAG As String = "ใช้งาน"
Private Const N_USEFLAG As String = "ยกเลิก"


Private iMode As Enum_ScrMode
Private iModeList As Enum_ScrMode
Private mCGridEx As CGridEX
Private mCArray As CgrdArray

Private Enum COL
EQ_CODE
EQ_TYPE
ASSET_OFF_EQ_CODE
ASSET_OFF_EQ_NAME
ASSET_USEFUL_LIFE
UNIT_SHORT_NAME
USE_FLAG
Remark
EQ_ID
UNIT_ID
UNIT_CODE
UNIT_NAME
ASSET_OFF_EQ_ID
CREATE_USER
CREATE_DATETIME
UPDATE_USER
UPDATE_DATETIME
INTANGIBLE_FLAG
count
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

Private Sub cboEQtype_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If iMode = Add Then
      GoTo BEFORE_EXIT
   End If
   iMode = initial
   Call ClearField
   If grdData.RowCount > 0 Then
      mCArray.Clear
      mCGridEx.Rebind
   End If
   
   
   If Not LoadData Then
      iMode = initial
      Call ClearField
      If Not mLock Is Nothing Then mLock.UnlockUI
      If cboEQtype.Enabled Then cboEQtype.SetFocus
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
   Call gErrhandler.LogError(MODULE_NAME, "cboEQtype_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboEqtype_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   iModeList = initial
   If Not LoadData Then
      iMode = initial
      Call ClearField
      If Not mLock Is Nothing Then mLock.UnlockUI
      If cboEQtype.Enabled Then cboEQtype.SetFocus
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
   Call gErrhandler.LogError(MODULE_NAME, "cboEQtype_Click")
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
      txtUnitNameAccs425.tag = frm.UnitID
      txtUnitNameAccs425.Text = frm.UnitName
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
   
   iMode = initial
   Call ClearField
   
   If LoadCboData Then
   
      cboEQtype.listindex = 0

      If Not LoadData(False) Then
         iMode = initial
         
         If Not mLock Is Nothing Then mLock.UnlockUI
         If cboEQtype.Enabled And cboEQtype.Visible Then cboEQtype.SetFocus
      Else
         iMode = Ready
         
         If Not mLock Is Nothing Then mLock.UnlockUI
         If cboEQtype.Enabled And cboEQtype.Visible Then cboEQtype.SetFocus
      End If
      
      Call SetLocalMode(iMode)
      Call SetMode(Me, iMode)
      
      If cmdAdd.Enabled = False Then cboEQtype.Enabled = False
      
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
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสประเภทครุภัณฑ์", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทครุภัณฑ์", 7, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสครุภัณฑ์สำนักงาน", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อครุภัณฑ์", 7, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "อายุการใช้งาน", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยนับ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเหตุ", 10, jgexAlignLeft)
   
   m_TotalWidth = 41
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   Call mCArray.init(COL.count)
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   grdData.Columns(1).Width = 1665
   grdData.Columns(2).Width = 2025
   grdData.Columns(3).Width = 1665
   grdData.Columns(4).Width = 2235
   grdData.Columns(5).Width = 1155
   grdData.Columns(6).Width = 900
   grdData.Columns(7).Width = 915
   grdData.Columns(8).Width = 2685


'   mCGridEX.ColumnFormat(CONST_1 + 1) = cfNone
'   mCGridEX.ColumnFormat(CONST_2 + 1) = cfNone
'   mCGridEX.ColumnFormat(CONST_3 + 1) = cfNone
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
   Dim RowCount As Long
   Dim pData(COL.count) As String
   Dim i As Long
   Dim sBudgetYear As String
   Dim cls As clsPipeData

   LoadData = False

   mCArray.Clear
      

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "OFF_EQ_TYPE_ID", mOffTypeData(cboEQtype.listindex).id) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, "A4_LstAssetOffEq", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode, , , ShowMsg) Then GoTo BEFORE_EXIT
   
   RowCount = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT"))


   Set cls = New clsPipeData

   Call cls.init(gSaSc, ColumnPipe, RowCount, COL.count, rcode)

   Call cls.SetValue(COL.EQ_CODE, "OFF_EQ_TYPE_CODE")
   Call cls.SetValue(COL.ASSET_OFF_EQ_CODE, "ASSET_OFF_EQ_CODE")
   Call cls.SetValue(COL.ASSET_OFF_EQ_NAME, "ASSET_OFF_EQ_NAME")
   Call cls.SetValue(COL.ASSET_USEFUL_LIFE, "ASSET_USEFUL_LIFE")
   Call cls.SetValue(COL.UNIT_SHORT_NAME, "UNIT_SHORT_NAME")
   Call cls.SetValue(COL.USE_FLAG, "USE_FLAG")
   Call cls.SetValue(COL.Remark, "REMARK")
   Call cls.SetValue(COL.EQ_ID, "OFF_EQ_TYPE_ID")
   Call cls.SetValue(COL.UNIT_ID, "UNIT_ID")
   Call cls.SetValue(COL.UNIT_CODE, "UNIT_CODE")
   Call cls.SetValue(COL.UNIT_NAME, "UNIT_NAME")
   Call cls.SetValue(COL.ASSET_OFF_EQ_ID, "ASSET_OFF_EQ_ID")
   Call cls.SetValue(COL.CREATE_USER, "CREATE_USER")
   Call cls.SetValue(COL.CREATE_DATETIME, "CREATE_DATETIME")
   Call cls.SetValue(COL.UPDATE_USER, "UPDATE_USER")
   Call cls.SetValue(COL.UPDATE_DATETIME, "UPDATE_DATETIME")
   Call cls.SetValue(COL.INTANGIBLE_FLAG, "INTANGIBLE_FLAG")

   For i = 0 To RowCount - 1
      pData(COL.EQ_CODE) = cls.GetValue(COL.EQ_CODE)
      pData(COL.EQ_ID) = cls.GetValue(COL.EQ_ID)
      pData(COL.EQ_TYPE) = cboEQtype.Text
      pData(COL.ASSET_OFF_EQ_CODE) = cls.GetValue(COL.ASSET_OFF_EQ_CODE)
      pData(COL.ASSET_OFF_EQ_NAME) = cls.GetValue(COL.ASSET_OFF_EQ_NAME)
      pData(COL.ASSET_USEFUL_LIFE) = cls.GetValue(COL.ASSET_USEFUL_LIFE)
      pData(COL.UNIT_SHORT_NAME) = cls.GetValue(COL.UNIT_SHORT_NAME)
      pData(COL.Remark) = cls.GetValue(COL.Remark)
      pData(COL.USE_FLAG) = cls.GetValue(COL.USE_FLAG)
      If pData(COL.USE_FLAG) = "Y" Then pData(COL.USE_FLAG) = Y_USEFLAG Else pData(COL.USE_FLAG) = N_USEFLAG
      pData(COL.UNIT_ID) = cls.GetValue(COL.UNIT_ID)
      pData(COL.UNIT_CODE) = cls.GetValue(COL.UNIT_CODE)
      pData(COL.UNIT_NAME) = cls.GetValue(COL.UNIT_NAME)
      pData(COL.ASSET_OFF_EQ_ID) = cls.GetValue(COL.ASSET_OFF_EQ_ID)
      pData(COL.CREATE_USER) = cls.GetValue(COL.CREATE_USER)
      pData(COL.UPDATE_DATETIME) = ThaiDate(cls.GetValue(COL.UPDATE_DATETIME))
      pData(COL.UPDATE_USER) = cls.GetValue(COL.UPDATE_USER)
      pData(COL.CREATE_DATETIME) = ThaiDate(cls.GetValue(COL.CREATE_DATETIME))
      pData(COL.INTANGIBLE_FLAG) = cls.GetValue(COL.INTANGIBLE_FLAG)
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
   Set frmACCS426 = Nothing
   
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
         If obj.name <> cboEQtype.name Then Call ClearControlData(obj)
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
   
      Case initial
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
         
      Case initial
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

   cboEQtypeAccs425.Enabled = False
   txtEQcodeAccs425.Enabled = pFlag
   txtEQnameAccs425.Enabled = pFlag
   txtULAccs425.Enabled = pFlag
   txtRemarkAccs425.Enabled = pFlag
   chkUserflagAccs425.Enabled = pFlag
   'txtUnitNameAccs425.enabled = pFlag
   cmdView.Enabled = pFlag
   chkIntangibleFlag.Enabled = pFlag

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

   txtCreateUser.Text = mCArray(row, COL.CREATE_USER)
   txtCreateDate.Text = mCArray(row, COL.CREATE_DATETIME)
   txtUpdateUser.Text = mCArray(row, COL.UPDATE_USER)
   txtUpdateDate.Text = mCArray(row, COL.UPDATE_DATETIME)

   txtEQIDAccs425.Text = mCArray(row, COL.ASSET_OFF_EQ_ID)
   cboEQtypeAccs425.Text = mCArray(row, COL.EQ_TYPE)
   txtEQcodeAccs425.Text = mCArray(row, COL.ASSET_OFF_EQ_CODE)
   txtEQnameAccs425.Text = mCArray(row, COL.ASSET_OFF_EQ_NAME)
   txtULAccs425.Text = mCArray(row, COL.ASSET_USEFUL_LIFE)
   txtRemarkAccs425.Text = mCArray(row, COL.Remark)
   txtUnitNameAccs425.Text = mCArray(row, COL.UNIT_SHORT_NAME)
   txtUnitNameAccs425.tag = mCArray(row, COL.UNIT_ID)
   
   Select Case mCArray(row, COL.USE_FLAG)
      Case Y_USEFLAG
         chkUserflagAccs425.value = 1
      Case N_USEFLAG
         chkUserflagAccs425.value = 0
   End Select
   
   Select Case mCArray(row, COL.INTANGIBLE_FLAG)
      Case FLAG_Y
         chkIntangibleFlag.value = vbChecked
      Case FLAG_N
         chkIntangibleFlag.value = vbUnchecked
      Case Else
         chkIntangibleFlag.value = vbUnchecked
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
   cboEQtype.Enabled = False
   chkUserflagAccs425.value = 1
   cboEQtypeAccs425.Text = cboEQtype.Text
   'cboEQtypeAccs425.SetFocus
   
   txtEQcodeAccs425.SetFocus
   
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
   cboEQtype.Enabled = True
   If iMode = Add Then
      If mCArray.ItemCount = 0 Then
         iMode = initial
         ClearField
         Call SetLocalMode(iMode)
         GoTo BEFORE_EXIT
   End If
      If Not LoadData Then
         iMode = initial
      Else
         iMode = Ready
      End If
      
   ElseIf iMode = Edit Then
      If Not LoadData Then
         grdData.Enabled = True
         iMode = initial
      Else
         grdData.Enabled = True
         iMode = Ready
      End If
   End If
   
   Call SetLocalMode(iMode)
   
   If Not LoadData Then
      iMode = initial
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
   cboEQtype.tabIndex = Index
   Index = Index + 1
   grdData.tabIndex = Index
   Index = Index + 1
   
   cboEQtypeAccs425.tabIndex = Index
   Index = Index + 1
   txtEQcodeAccs425.tabIndex = Index
   Index = Index + 1
   txtEQnameAccs425.tabIndex = Index
   Index = Index + 1
   txtULAccs425.tabIndex = Index
   Index = Index + 1
   txtUnitNameAccs425.tabIndex = Index
   Index = Index + 1
   cmdView.tabIndex = Index
   Index = Index + 1
   txtRemarkAccs425.tabIndex = Index
   Index = Index + 1
   chkUserflagAccs425.tabIndex = Index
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
   
   If Not ValidateData Then
      GoTo BEFORE_EXIT
   End If
   str = txtEQcodeAccs425.Text
   
'========================
   If Not SaveData Then
      GoTo BEFORE_EXIT
   End If
'========================
   
   If Not LoadData Then
            Call ClearField
            iMode = initial
            SetLocalMode (iMode)
   GoTo BEFORE_EXIT
   End If
   
'========================
   iMode = Ready

   grdData.row = mCArray.FindPattern(COL.ASSET_OFF_EQ_CODE, str)
   Call SetLocalMode(iMode)
   grdData.Enabled = True
   cboEQtype.Enabled = True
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

   Dim sAEQtypecode As String
   Dim sAEQtypeid As String
   Dim sAEqtypename As String
   Dim sUL As String
   Dim sRemark As String
   Dim sAEqid As String
   Dim sFROM_MIS_FLAG As String
   Dim retCode As Long
   Dim retMsg As String
   Dim sIntangileFlag As String


   SaveData = False

   sAEQtypecode = Trim$(txtEQcodeAccs425.Text)
   sAEqtypename = Trim$(txtEQnameAccs425.Text)
   sAEqid = Trim$(txtEQIDAccs425.Text)
   sRemark = Trim$(txtRemarkAccs425.Text)
   sUL = Trim$(txtULAccs425.Text)
   
   sIntangileFlag = IIf(chkIntangibleFlag.value = vbChecked, "Y", "N")
   
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "OFF_EQ_TYPE_ID", mOffTypeData2(cboEQtypeAccs425.listindex).id) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ASSET_OFF_EQ_CODE", sAEQtypecode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ASSET_OFF_EQ_NAME", sAEqtypename) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ASSET_USEFUL_LIFE", sUL) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "UNIT_ID", txtUnitNameAccs425.tag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "INTANGIBLE_FLAG", sIntangileFlag) Then GoTo BEFORE_EXIT
   
   If sRemark <> "" Then
         If Not SASDAddVar(gSaSc, pSASD, "REMARK", sRemark) Then GoTo BEFORE_EXIT
   End If
   
   If chkUserflagAccs425.value = 1 Then
   If Not SASDAddVar(gSaSc, pSASD, "USE_FLAG", "Y") Then GoTo BEFORE_EXIT
   Else: If Not SASDAddVar(gSaSc, pSASD, "USE_FLAG", "N") Then GoTo BEFORE_EXIT
   End If
   
   
   
   If iMode = Add Then
      If Not modUtil.CallService(gSaSc, "A4_InsAssetOffEq", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
      If Not SASDShow_Return_Insert(gSaSc, rcode, retCode, retMsg) Then
         If retCode = RET_DUPLICATE_DATA Then
               If SASDGetValue(gSaSc, rcode, "FIELD") = "ASSET_OFF_EQ_CODE" Then
               mLock.UnlockUI
               If txtEQcodeAccs425.Enabled And txtEQcodeAccs425.Visible Then txtEQcodeAccs425.SetFocus
               ElseIf SASDGetValue(gSaSc, rcode, "FIELD") = "ASSET_OFF_EQ_NAME" Then
               mLock.UnlockUI
               If txtEQnameAccs425.Enabled And txtEQnameAccs425.Visible Then txtEQnameAccs425.SetFocus
               End If
         End If
      GoTo BEFORE_EXIT
      End If
   Else: iMode = Edit
      If Not SASDAddVar(gSaSc, pSASD, "ASSET_OFF_EQ_ID", sAEqid) Then GoTo BEFORE_EXIT
      If Not modUtil.CallService(gSaSc, "A4_UpdAssetOffEq", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT
      If Not SASDShow_Return_Update(gSaSc, rcode, retCode, retMsg) Then
               If retCode = RET_DUPLICATE_DATA Then
               If SASDGetValue(gSaSc, rcode, "FIELD") = "ASSET_OFF_EQ_CODE" Then
               mLock.UnlockUI
               If txtEQcodeAccs425.Enabled And txtEQcodeAccs425.Visible Then txtEQcodeAccs425.SetFocus
               ElseIf SASDGetValue(gSaSc, rcode, "FIELD") = "ASSET_OFF_EQ_NAME" Then
               mLock.UnlockUI
               If txtEQnameAccs425.Enabled And txtEQnameAccs425.Visible Then txtEQnameAccs425.SetFocus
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
   'Call FocusGrid
   
'   If grdData.enabled Then grdData.SetFocus
   
   grdData.Enabled = False
   cboEQtype.Enabled = False
   'cboEQtypeAccs425.SetFocus
   txtEQcodeAccs425.SetFocus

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
   If grdData.RowCount > 0 Then
      mCArray.Clear
      mCGridEx.Rebind
   End If

    If Not LoadData Then
         iMode = initial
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
   Dim sAOEid As String

   DeleteData = False
   
   sAOEid = Trim$(txtEQIDAccs425.Text)

   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ASSET_OFF_EQ_ID", sAOEid) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "A4_DelAssetOffEq", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT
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


Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False
   
   Dim i As Long
   
   If txtEQcodeAccs425.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "รหัสครุภัณฑ์เครื่องใช้สำนักงาน", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtEQcodeAccs425.Enabled Then txtEQcodeAccs425.SetFocus
      GoTo BEFORE_EXIT
   End If

   If txtEQnameAccs425.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ชื่อครุภัณฑ์เครื่องใช้สำนักงาน", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtEQnameAccs425.Enabled Then txtEQnameAccs425.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtULAccs425.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, Label1.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtULAccs425.Enabled Then txtULAccs425.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If val(Trim$(txtULAccs425.Text)) <= 0 Then
      Call MsgBox(GetMsg(Invalid_Data, Label1.Caption, "  ข้อมูล" & Label1.Caption & " ต้องมีค่ามากกว่าศูนย์ โปรดระบุใหม่"), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtULAccs425.Enabled Then txtULAccs425.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If txtUnitNameAccs425.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "หน่วยนับ", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cmdView.Enabled Then cmdView.SetFocus
      GoTo BEFORE_EXIT
   End If

   ValidateData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function


Private Function LoadCboData() As Boolean
On Error GoTo ErrHandle
LoadCboData = False

   If Not LoadCboOffEqType(cboEQtype, mOffTypeData, False, False) Then GoTo BEFORE_EXIT
   If Not LoadCboOffEqType(cboEQtypeAccs425, mOffTypeData2, False, False) Then GoTo BEFORE_EXIT

LoadCboData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadCboData")
   Err.Raise gErrhandler.LastErrNo, "LoadCboData", gErrhandler.LastErrMsg
End Function

