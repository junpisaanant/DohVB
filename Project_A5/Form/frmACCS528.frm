VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS528 
   BackColor       =   &H80000014&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ข้อมูลการปิดบัญชีสิ้นปี  [ACCS528]"
   ClientHeight    =   6120
   ClientLeft      =   105
   ClientTop       =   675
   ClientWidth     =   9465
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6120
   ScaleWidth      =   9465
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   6060
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   9375
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   1300
         Left            =   240
         TabIndex        =   3
         Top             =   200
         Width           =   8895
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   375
            Left            =   7380
            TabIndex        =   7
            Top             =   300
            Width           =   1275
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   375
            Left            =   7380
            TabIndex        =   6
            Top             =   700
            Width           =   1275
         End
         Begin VB.CommandButton cmdDivision 
            Caption         =   "..."
            Height          =   320
            Left            =   2100
            TabIndex        =   5
            Top             =   360
            Width           =   375
         End
         Begin EMS.SmartTextBox txtYear 
            Height          =   315
            Left            =   1380
            TabIndex        =   4
            Top             =   720
            Width           =   700
            _ExtentX        =   1244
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
         Begin EMS.SmartTextBox txtDivision_Name 
            Height          =   315
            Left            =   2500
            TabIndex        =   8
            Top             =   360
            Width           =   4200
            _ExtentX        =   7408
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
            Left            =   1380
            TabIndex        =   9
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
         Begin VB.Label lblYear 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ปีงบประมาณ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   400
            TabIndex        =   11
            Top             =   720
            Width           =   870
         End
         Begin VB.Label lblDepartment 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "หน่วยงาน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   580
            TabIndex        =   10
            Top             =   360
            Width           =   690
         End
      End
      Begin VB.CommandButton cmdSelect 
         Caption         =   "เลือก"
         Height          =   375
         Left            =   240
         TabIndex        =   2
         Top             =   5640
         Width           =   1275
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "ปิด"
         Height          =   375
         Left            =   7845
         TabIndex        =   1
         Top             =   5640
         Width           =   1275
      End
      Begin GridEX20.GridEX grdData 
         Height          =   4000
         Left            =   240
         TabIndex        =   12
         Top             =   1560
         Width           =   8880
         _ExtentX        =   15663
         _ExtentY        =   7064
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
         FormatStyle(1)  =   "frmACCS528.frx":0000
         FormatStyle(2)  =   "frmACCS528.frx":00E0
         FormatStyle(3)  =   "frmACCS528.frx":023C
         FormatStyle(4)  =   "frmACCS528.frx":02EC
         FormatStyle(5)  =   "frmACCS528.frx":03A0
         FormatStyle(6)  =   "frmACCS528.frx":0478
         FormatStyle(7)  =   "frmACCS528.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS528.frx":0550
      End
   End
End
Attribute VB_Name = "frmACCS528"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmAccountClose_Year_Lookup"
Private Const SCREEN_ID = "AccountClose_Year_Lookup"
Private Const TITLE_NAME = " ข้อมูลการปิดบัญชีสิ้นปี"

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

   Dim Data(5) As String

   Data(0) = "2548"
   Data(1) = "03/10/2548"
   Data(2) = "บังอร  ศีลสารรุ่งเรือง"
   Data(3) = "ตรวจสอบแล้ว"
   Data(4) = ""
   mCArray.Add (Data)
   
   Data(0) = "2549"
   Data(1) = "02/10/2549"
   Data(2) = "บังอร  ศีลสารรุ่งเรือง"
   Data(3) = "ตรวจสอบแล้ว"
   Data(4) = ""
   mCArray.Add (Data)
   
   Data(0) = "2550"
   Data(1) = "01/10/2550"
   Data(2) = "บังอร  ศีลสารรุ่งเรือง"
   Data(3) = "ตรวจสอบแล้ว"
   Data(4) = ""
   mCArray.Add (Data)
   
   Data(0) = "2551"
   Data(1) = "01/10/2551"
   Data(2) = "บังอร  ศีลสารรุ่งเรือง"
   Data(3) = "ตรวจสอบแล้ว"
   Data(4) = ""
   mCArray.Add (Data)
   
   Data(0) = "2552"
   Data(1) = "01/10/2552"
   Data(2) = "บังอร  ศีลสารรุ่งเรือง"
   Data(3) = "ตรวจสอบแล้ว"
   Data(4) = ""
   mCArray.Add (Data)
   
   Data(0) = "2553"
   Data(1) = "01/10/2553"
   Data(2) = "บังอร  ศีลสารรุ่งเรือง"
   Data(3) = "ตรวจสอบแล้ว"
   Data(4) = ""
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

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบประมาณ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ปิดบัญชี", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ฃื่อผู้ปิดบัญชี", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายละเอียด", 4, jgexAlignLeft)
   
   m_TotalWidth = 18
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   
   Call mCArray.Init(5)
   
   Call AddData
   
   Call mCGridEX.InitObject(grdData, mCArray, , False)
'

'   mCGridEX.ColumnFormat(CONST_EN_TYPE_NAME + 1) = cfNone
'   mCGridEX.ColumnFormat(CONST_REMARK + 1) = cfNone

   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True
'   grdData.Columns(3).Visible = False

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
'
'   m_Cancel = True
'   Set mGridEX = New CGridEX
'   Set mArray = New CgrdArray
'
'   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
   Call initGrid

   Screen.MousePointer = vbDefault
'   cmdChoose.Enabled = False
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
'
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


