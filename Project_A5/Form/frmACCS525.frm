VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS525 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหารายการการลงบัญชี [ACCS525]"
   ClientHeight    =   5790
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   9525
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5790
   ScaleWidth      =   9525
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   6255
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   9495
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   2300
         Left            =   100
         TabIndex        =   4
         Top             =   120
         Width           =   9300
         Begin EMS.SmartTextBox SmartTextBox1 
            Height          =   315
            Left            =   5265
            TabIndex        =   27
            Top             =   1080
            Width           =   1500
            _ExtentX        =   2646
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            Alignment       =   1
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
         Begin VB.CommandButton cmdAccount 
            Caption         =   "..."
            Height          =   330
            Left            =   3180
            TabIndex        =   20
            Top             =   710
            Width           =   375
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   375
            Left            =   7900
            TabIndex        =   10
            Top             =   360
            Width           =   1215
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   375
            Left            =   7900
            TabIndex        =   9
            Top             =   840
            Width           =   1215
         End
         Begin VB.CommandButton cmdDivision 
            Caption         =   "..."
            Enabled         =   0   'False
            Height          =   330
            Left            =   2510
            TabIndex        =   8
            Top             =   350
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   1
            Left            =   6390
            Style           =   1  'Graphical
            TabIndex        =   6
            TabStop         =   0   'False
            Top             =   1440
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   0
            Left            =   2900
            Style           =   1  'Graphical
            TabIndex        =   5
            TabStop         =   0   'False
            Top             =   1440
            Width           =   375
         End
         Begin EMS.SmartTextBox txtAmount 
            Height          =   315
            Left            =   1770
            TabIndex        =   7
            Top             =   1080
            Width           =   1500
            _ExtentX        =   2646
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            Alignment       =   1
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
         Begin EMS.SmartTextBox txtDivision_Name 
            Height          =   315
            Left            =   2910
            TabIndex        =   11
            Top             =   360
            Width           =   4700
            _ExtentX        =   8281
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   " สำนักเครื่องกลและสื่อสาร"
            Alignment       =   0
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
         Begin EMS.SmartTextBox txtDivision_Code 
            Height          =   315
            Left            =   1770
            TabIndex        =   12
            Top             =   360
            Width           =   700
            _ExtentX        =   1244
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "240-00"
            Alignment       =   0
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
            Left            =   1770
            TabIndex        =   13
            Top             =   1440
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            AllowPrompt     =   -1  'True
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   1
            Left            =   5265
            TabIndex        =   14
            Top             =   1440
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            AllowPrompt     =   -1  'True
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtAccount_Name 
            Height          =   315
            Left            =   3590
            TabIndex        =   21
            Top             =   720
            Width           =   4000
            _ExtentX        =   7064
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            Alignment       =   0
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
         Begin EMS.SmartTextBox txtAccount_Code 
            Height          =   315
            Left            =   1770
            TabIndex        =   22
            Top             =   720
            Width           =   1400
            _ExtentX        =   2461
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            Alignment       =   2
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
         Begin EMS.SmartTextBox txtDetail 
            Height          =   315
            Left            =   1770
            TabIndex        =   24
            Top             =   1800
            Width           =   7100
            _ExtentX        =   12515
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            Alignment       =   0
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
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "บาท"
            Height          =   195
            Left            =   6885
            TabIndex        =   28
            Top             =   1125
            Width           =   285
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ถึงจำนวน"
            Height          =   195
            Left            =   4500
            TabIndex        =   26
            Top             =   1125
            Width           =   675
         End
         Begin VB.Label lblDetail 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "รายละเอียดการลงบัญชี"
            Height          =   195
            Left            =   100
            TabIndex        =   25
            Top             =   1800
            Width           =   1590
         End
         Begin VB.Label lblUnit 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "บาท"
            Height          =   195
            Left            =   3500
            TabIndex        =   23
            Top             =   1125
            Width           =   285
         End
         Begin VB.Label lblDepartment 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "หน่วยงาน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1000
            TabIndex        =   19
            Top             =   360
            Width           =   690
         End
         Begin VB.Label lblAccount 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "รหัสบัญชี"
            Height          =   195
            Left            =   1060
            TabIndex        =   18
            Top             =   765
            Width           =   630
         End
         Begin VB.Label lblAmount 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "จำนวนเงินรวม"
            Height          =   195
            Left            =   640
            TabIndex        =   17
            Top             =   1080
            Width           =   1050
         End
         Begin VB.Label lbl 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ถึง"
            Height          =   195
            Left            =   4950
            TabIndex        =   16
            Top             =   1440
            Width           =   180
         End
         Begin VB.Label lblDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่บันทึกบัญชี"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   595
            TabIndex        =   15
            Top             =   1440
            Width           =   1095
         End
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "ออก"
         Height          =   375
         Left            =   8185
         TabIndex        =   1
         Top             =   5280
         Width           =   1215
      End
      Begin VB.CommandButton cmdSelect 
         Caption         =   "เลือก"
         Height          =   375
         Left            =   100
         TabIndex        =   0
         Top             =   5280
         Width           =   1215
      End
      Begin GridEX20.GridEX grdData 
         Height          =   2800
         Left            =   100
         TabIndex        =   3
         Top             =   2450
         Width           =   9300
         _ExtentX        =   16404
         _ExtentY        =   4948
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         PreviewRowLines =   3
         TabKeyBehavior  =   1
         HeaderStyle     =   2
         MethodHoldFields=   -1  'True
         SelectionStyle  =   1
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         ItemCount       =   1
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmACCS525.frx":0000
         FormatStyle(2)  =   "frmACCS525.frx":015C
         FormatStyle(3)  =   "frmACCS525.frx":020C
         FormatStyle(4)  =   "frmACCS525.frx":02C0
         FormatStyle(5)  =   "frmACCS525.frx":0398
         FormatStyle(6)  =   "frmACCS525.frx":0450
         FormatStyle(7)  =   "frmACCS525.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS525.frx":0550
      End
   End
End
Attribute VB_Name = "frmACCS525"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmAccountReference_Lookup"
Private Const SCREEN_ID = "AccountReference_Lookup"
Private Const TITLE_NAME = "รายการการลงบัญชี"

Private Enum SaveDate
   STARTDATE = 0
   endDate = 1
End Enum

Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Private mLock As clsLockUI

Private m_OPTION_STATUS As Boolean
Public Property Let gOPTION_STATUS(pData As Boolean)
   m_OPTION_STATUS = pData
End Property

Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub AddData()

   Dim Data(6) As String

   Data(0) = "01/07/2553"
   Data(1) = "EF10-240-53-000016"
   Data(2) = "P16"
   Data(3) = "ใบสำคัญค้างจ่าย"
   Data(4) = "22,377.66"
   mCArray.Add (Data)
   
   Data(0) = ""
   Data(1) = ""
   Data(2) = ""
   Data(3) = "ภาษีหัก ณ ที่จ่าย"
   Data(4) = "211.11"
   mCArray.Add (Data)
   
   Data(0) = ""
   Data(1) = ""
   Data(2) = ""
   Data(3) = "เงินฝากกระทรวงการคลัง"
   Data(4) = "22,588.77"
   mCArray.Add (Data)
   
   Data(0) = "01/07/2553"
   Data(1) = "EF10-240-53-000017"
   Data(2) = "P17"
   Data(3) = "ใบสำคัญค้างจ่าย"
   Data(4) = "1,166,396.26"
   mCArray.Add (Data)
   
   Data(0) = ""
   Data(1) = ""
   Data(2) = ""
   Data(3) = "ภาษีหัก ณ ที่จ่าย"
   Data(4) = "11,003.74"
   mCArray.Add (Data)
   
   Data(0) = ""
   Data(1) = ""
   Data(2) = ""
   Data(3) = "เงินฝากกระทรวงการคลัง"
   Data(4) = "1,177,400.00"
   mCArray.Add (Data)
   
   Data(0) = "02/07/2553"
   Data(1) = "EF10-240-53-000023"
   Data(2) = "P23"
   Data(3) = "ใบสำคัญค้างจ่าย"
   Data(4) = "75,323.95"
   mCArray.Add (Data)
   
   Data(0) = ""
   Data(1) = ""
   Data(2) = ""
   Data(3) = "ภาษีหัก ณ ที่จ่าย"
   Data(4) = "760.85"
   mCArray.Add (Data)
   
   Data(0) = ""
   Data(1) = ""
   Data(2) = ""
   Data(3) = "เงินฝากกระทรวงการคลัง"
   Data(4) = "76,084.80"
   mCArray.Add (Data)
   
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่บันทึกบัญชี ", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่อ้างอิงการลงบัญชี", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ใบสำคัญเลขที่", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายละเอียด", 9, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินรวม", 4, jgexAlignRight)
   
   m_TotalWidth = 27
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   
   Call mCArray.Init(6)
   
   Call AddData
   
   Call mCGridEX.InitObject(grdData, mCArray, , False)


   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call InitForm_Style(Me, True, True, True)

   Call initGrid
   
   cmdDate(SaveDate.STARTDATE).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(SaveDate.endDate).Picture = LoadResPicture("CALENDAR", 0)

   Screen.MousePointer = vbDefault

   Call CenterForm(Me)
   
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

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDate(Index))

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'Private Sub cmdDivision_Click()
'On Error GoTo ErrHandle
'Dim frm As frmACCS529
'   If Not mLock.LockUI Then
'      Exit Sub
'   End If
'
'   Set frm = New frmACCS529
'   frm.gOPTION_STATUS = True
'   Load frm
'   frm.Show vbModal
''   If Not frm.SelectCancel Then
''      txtMakeMotor_id.Text = frm.gBrandId
''      txtMakeMotor_name.Text = frm.gBrandName
''   End If
'   Unload frm
'
'BEFORE_EXIT:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Exit Sub
'ErrHandle:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Call gErrhandler.LogError(MODULE_NAME, "cmdSearch_Click")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub

Private Sub cmdAccount_Click()
On Error GoTo ErrHandle
Dim frm As frmACCS522
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frm = New frmACCS522
   frm.gOPTION_STATUS = True
   Load frm
   frm.Show vbModal

   Unload frm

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

