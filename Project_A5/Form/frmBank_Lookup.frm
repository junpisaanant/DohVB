VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmBank_Lookup 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ข้อมุลบัญชีธนาคาร"
   ClientHeight    =   6105
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   9345
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6105
   ScaleWidth      =   9345
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   6060
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   9300
      Begin VB.CommandButton cmdExit 
         Caption         =   "ปิด"
         Height          =   375
         Left            =   8040
         TabIndex        =   9
         Top             =   5520
         Width           =   1095
      End
      Begin VB.CommandButton cmdSelect 
         Caption         =   "เลือก"
         Height          =   375
         Left            =   240
         TabIndex        =   8
         Top             =   5520
         Width           =   1095
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   1695
         Left            =   270
         TabIndex        =   1
         Top             =   120
         Width           =   8895
         Begin VB.CommandButton cmdDivision 
            Caption         =   "..."
            Height          =   320
            Left            =   2520
            TabIndex        =   11
            TabStop         =   0   'False
            Top             =   360
            Width           =   375
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   375
            Left            =   7560
            TabIndex        =   5
            Top             =   720
            Width           =   1095
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   375
            Left            =   7560
            TabIndex        =   4
            Top             =   240
            Width           =   1095
         End
         Begin EMS.SmartTextBox txtName 
            Height          =   315
            Left            =   1800
            TabIndex        =   2
            Top             =   720
            Width           =   5535
            _ExtentX        =   9763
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
         Begin EMS.SmartTextBox txtCode 
            Height          =   315
            Left            =   1800
            TabIndex        =   3
            Top             =   1080
            Width           =   5535
            _ExtentX        =   9763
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
         Begin EMS.SmartTextBox txtDivision_Name 
            Height          =   315
            Left            =   2925
            TabIndex        =   12
            Top             =   360
            Width           =   4395
            _ExtentX        =   7752
            _ExtentY        =   556
            BackColor       =   14737632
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
         Begin EMS.SmartTextBox txtDivision_Code 
            Height          =   315
            Left            =   1800
            TabIndex        =   13
            Top             =   360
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
            Text            =   "###-##"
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
         Begin VB.Label lblDivision 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "หน่วยงานเจ้าของบัญชี "
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   240
            TabIndex        =   14
            Top             =   405
            Width           =   1575
         End
         Begin VB.Label lblName 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ชื่อบัญชีธนาคาร"
            Height          =   195
            Left            =   675
            TabIndex        =   7
            Top             =   765
            Width           =   1095
         End
         Begin VB.Label lblCode 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่บัญชีธนาคาร "
            Height          =   195
            Left            =   540
            TabIndex        =   6
            Top             =   1125
            Width           =   1305
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   3375
         Left            =   240
         TabIndex        =   10
         Top             =   2040
         Width           =   8880
         _ExtentX        =   15663
         _ExtentY        =   5953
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
         FormatStyle(1)  =   "frmBank_Lookup.frx":0000
         FormatStyle(2)  =   "frmBank_Lookup.frx":00E0
         FormatStyle(3)  =   "frmBank_Lookup.frx":023C
         FormatStyle(4)  =   "frmBank_Lookup.frx":02EC
         FormatStyle(5)  =   "frmBank_Lookup.frx":03A0
         FormatStyle(6)  =   "frmBank_Lookup.frx":0478
         FormatStyle(7)  =   "frmBank_Lookup.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmBank_Lookup.frx":0550
      End
   End
End
Attribute VB_Name = "frmBank_Lookup"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmBank_Lookup"
Private Const SCREEN_ID = "Bank_Lookup"
Private Const TITLE_NAME = " ข้อมุลบัญชีธนาคาร"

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


Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่บัญชีธนาคาร ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขื่อบัญชีธนาคาร", 12, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 3, jgexAlignCenter)
   
   m_TotalWidth = 18
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   
   Call mCArray.init(3)
      
   Call mCGridEX.InitObject(grdData, mCArray, , False)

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
   Call mLock.init(Me)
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

Private Sub cmdDivision_Click()
On Error GoTo ErrHandle
Dim frm As frmACCL002
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frm = New frmACCL002
   frm.gOPTION_STATUS = True
   Load frm
   frm.Show vbModal
'   If Not frm.SelectCancel Then
'      txtMakeMotor_id.Text = frm.gBrandId
'      txtMakeMotor_name.Text = frm.gBrandName
'   End If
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

