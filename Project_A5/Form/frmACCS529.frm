VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS529 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ข้อมูลศูนย์เครื่องจักรกล [ACCS529]"
   ClientHeight    =   6120
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   9390
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6120
   ScaleWidth      =   9390
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   6105
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   9275
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   1260
         Left            =   240
         TabIndex        =   4
         Top             =   240
         Width           =   9000
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   375
            Left            =   7560
            TabIndex        =   6
            Top             =   240
            Width           =   1275
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   375
            Left            =   7560
            TabIndex        =   5
            Top             =   720
            Width           =   1275
         End
         Begin EMS.SmartTextBox txtName 
            Height          =   315
            Left            =   1080
            TabIndex        =   7
            Top             =   720
            Width           =   5295
            _ExtentX        =   9340
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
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
         Begin MSMask.MaskEdBox MskOrg_id 
            Height          =   300
            Left            =   1080
            TabIndex        =   8
            Top             =   360
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin VB.Label lblName 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ชื่อหน่วยงาน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   165
            TabIndex        =   10
            Top             =   720
            Width           =   885
         End
         Begin VB.Label lblCode 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "รหัสหน่วยงาน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   75
            TabIndex        =   9
            Top             =   360
            Width           =   975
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
         Left            =   7920
         TabIndex        =   1
         Top             =   5640
         Width           =   1275
      End
      Begin GridEX20.GridEX grdData 
         Height          =   3975
         Left            =   240
         TabIndex        =   3
         Top             =   1545
         Width           =   9000
         _ExtentX        =   15875
         _ExtentY        =   7011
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
         FormatStyle(1)  =   "frmACCS529.frx":0000
         FormatStyle(2)  =   "frmACCS529.frx":00E0
         FormatStyle(3)  =   "frmACCS529.frx":023C
         FormatStyle(4)  =   "frmACCS529.frx":02EC
         FormatStyle(5)  =   "frmACCS529.frx":03A0
         FormatStyle(6)  =   "frmACCS529.frx":0478
         FormatStyle(7)  =   "frmACCS529.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS529.frx":0550
      End
   End
End
Attribute VB_Name = "frmACCS529"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmACCS529"
Private Const SCREEN_ID = "ACCS529"
Private Const TITLE_NAME = " ข้อมูลหน่วยงาน"

Private mCGridEX As CGridEX
Private mCArray As CgrdArray

Private mLock As clsLockUI
Private acc_code As String
Private acc_name As String
Private m_Cancel As Boolean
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

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสหน่วยงาน", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อหน่วยงาน", 7, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทงาน", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 2, jgexAlignCenter)
   
   m_TotalWidth = 16
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   
   Call mCArray.init(4)
   
   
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
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call InitForm_Style(Me, True, True, True)

   Call initGrid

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


Private Sub grdData_DblClick()
   On Error GoTo ErrHandle
   acc_code = Trim$(mCArray.data(grdData.RowIndex(grdData.row), 0))
   acc_name = Trim$(mCArray.data(grdData.RowIndex(grdData.row), 1))
   m_Cancel = False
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
