VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSSB23 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   5925
   ClientLeft      =   105
   ClientTop       =   1905
   ClientWidth     =   9120
   LinkTopic       =   "Form3"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5925
   ScaleWidth      =   9120
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   5295
      Left            =   45
      TabIndex        =   12
      Top             =   30
      Width           =   9075
      Begin VB.ComboBox cboPartType 
         Enabled         =   0   'False
         Height          =   315
         Left            =   1380
         TabIndex        =   19
         Text            =   "cboPartType"
         Top             =   270
         Width           =   2775
      End
      Begin VB.CommandButton cmdDecreaseAll 
         Caption         =   "<<"
         Enabled         =   0   'False
         Height          =   375
         Left            =   4162
         TabIndex        =   17
         Top             =   3525
         Width           =   720
      End
      Begin VB.CommandButton cmdIncreaseAll 
         Caption         =   ">>"
         Enabled         =   0   'False
         Height          =   375
         Left            =   4162
         TabIndex        =   16
         Top             =   2040
         Width           =   720
      End
      Begin EMS.SmartTextBox txtRemark 
         Height          =   315
         Left            =   6435
         TabIndex        =   0
         Top             =   270
         Width           =   2415
         _ExtentX        =   4260
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   40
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
      Begin VB.CommandButton cmdIncrease 
         Caption         =   ">"
         Enabled         =   0   'False
         Height          =   375
         Left            =   4162
         TabIndex        =   2
         Top             =   2460
         Width           =   720
      End
      Begin VB.CommandButton cmdDecrease 
         Caption         =   "<"
         Enabled         =   0   'False
         Height          =   375
         Left            =   4162
         TabIndex        =   3
         Top             =   3105
         Width           =   720
      End
      Begin GridEX20.GridEX GrdEX1 
         Height          =   4065
         Left            =   105
         TabIndex        =   1
         Top             =   1035
         Width           =   4005
         _ExtentX        =   7064
         _ExtentY        =   7170
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         HideSelection   =   2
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
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmEMSSB23.frx":0000
         FormatStyle(2)  =   "frmEMSSB23.frx":015C
         FormatStyle(3)  =   "frmEMSSB23.frx":020C
         FormatStyle(4)  =   "frmEMSSB23.frx":02C0
         FormatStyle(5)  =   "frmEMSSB23.frx":0398
         FormatStyle(6)  =   "frmEMSSB23.frx":0450
         ImageCount      =   0
         PrinterProperties=   "frmEMSSB23.frx":0530
      End
      Begin GridEX20.GridEX GrdEX2 
         Height          =   4065
         Left            =   4935
         TabIndex        =   4
         Top             =   1035
         Width           =   4005
         _ExtentX        =   7064
         _ExtentY        =   7170
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         HideSelection   =   2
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
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmEMSSB23.frx":0708
         FormatStyle(2)  =   "frmEMSSB23.frx":0864
         FormatStyle(3)  =   "frmEMSSB23.frx":0914
         FormatStyle(4)  =   "frmEMSSB23.frx":09C8
         FormatStyle(5)  =   "frmEMSSB23.frx":0AA0
         FormatStyle(6)  =   "frmEMSSB23.frx":0B58
         ImageCount      =   0
         PrinterProperties=   "frmEMSSB23.frx":0C38
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ประเภทสิ่งของ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   240
         TabIndex        =   18
         Top             =   330
         Width           =   1065
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "เอกสารในการจัดทำใบขอซื้อ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   6075
         TabIndex        =   15
         Top             =   735
         Width           =   1950
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "เอกสารรอการจัดทำใบขอซื้อ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   975
         TabIndex        =   14
         Top             =   735
         Width           =   1920
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ค้นหาเลขที่ใบเบิก"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   5085
         TabIndex        =   13
         Top             =   330
         Width           =   1245
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   7785
      TabIndex        =   6
      Top             =   5445
      Width           =   1230
   End
   Begin VB.CommandButton cmdConfirm 
      Caption         =   "ยืนยัน"
      Height          =   375
      Left            =   90
      TabIndex        =   5
      Top             =   5445
      Width           =   1230
   End
   Begin VB.PictureBox picstatus 
      Appearance      =   0  'Flat
      BackColor       =   &H00D37F53&
      BorderStyle     =   0  'None
      ForeColor       =   &H00000000&
      Height          =   405
      Left            =   0
      ScaleHeight     =   405
      ScaleWidth      =   12015
      TabIndex        =   7
      Top             =   8280
      Width           =   12015
      Begin VB.PictureBox txtStaUser 
         BackColor       =   &H000000FF&
         Height          =   1000
         Left            =   0
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   11
         Top             =   0
         Width           =   1000
      End
      Begin VB.PictureBox txtDateTime 
         BackColor       =   &H000000FF&
         Height          =   1000
         Left            =   0
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   10
         Top             =   0
         Width           =   1000
      End
      Begin VB.PictureBox txtStaScreenNo 
         BackColor       =   &H000000FF&
         Height          =   1000
         Left            =   0
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   9
         Top             =   0
         Width           =   1000
      End
      Begin VB.PictureBox txtStaVersion 
         BackColor       =   &H000000FF&
         Height          =   1000
         Left            =   0
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   8
         Top             =   0
         Width           =   1000
      End
   End
End
Attribute VB_Name = "frmEMSSB23"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME = "frmEMSSB23"
Private Const FORM_TITLE = "ใบเบิกภายในศูนย์เครื่องจักรกล"
Private Const SCREEN_ID = "EMSSB23"

Private mLock As clsLockUI
Private Const CONST_COL_COUNT = 4

Private mCArray1 As CgrdArray
Private OldmCArray1 As CgrdArray
Private mCGridEx1 As CGridEX
Private mCArray2 As CgrdArray
Private OldmCArray2 As CgrdArray
Private mCGridEx2 As CGridEX
Private mCase As Enum_ScrMode
Private mCancelLoad As Boolean
Private mConfirmOK As Boolean

Private blnConfirm As Boolean

Public Property Set gArrayF104_Left(pArray As CgrdArray)
   Set mCArray1 = pArray
End Property

Public Property Set gArrayF104_Right(pArray As CgrdArray)
   Set mCArray2 = pArray
End Property

Public Property Let gCase(pMode As Enum_ScrMode)
   mCase = pMode
End Property

Public Property Get gCanCelLoadForm() As Boolean
   gCanCelLoadForm = mCancelLoad
End Property

Public Property Get gConfirmOK() As Boolean
   gConfirmOK = mConfirmOK
End Property

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
    
   
   Me.Hide
   Unload Me
   mCancelLoad = True
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
Dim ErrCode As Long
   
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Set mCArray1 = New CgrdArray
   Set mCArray2 = New CgrdArray
   
   Me.Caption = FORM_TITLE & " [" & SCREEN_ID & "]"
   Call InitForm_Style(Me, True, True)
   mCancelLoad = False: mConfirmOK = False
   Call InitGrdEx1
   Call InitGrdEx2
     
   blnConfirm = True
   cmdConfirm.Enabled = False
   
   cboPartType.Clear
   cboPartType.AddItem ("ครุภัณฑ์เครื่องจักรกล")
   cboPartType.AddItem ("ครุภัณฑ์สำนักงาน")
   cboPartType.listindex = 0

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


Private Sub InitGrdEx1()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

   Call Grid_Init_Default(GrdEX1, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสใบเบิก", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบเบิก", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จัดทำ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 2, jgexAlignLeft)
   m_TotalWidth = 7

   Call CrateGrid(GrdEX1, m_GXColumns, m_TotalWidth)

   Set mCGridEx1 = New CGridEX
   Call mCArray1.init(CONST_COL_COUNT)
   Call mCGridEx1.InitObject(GrdEX1, mCArray1, , False)
  
  ' GrdEX1.AllowEdit = True
   mCGridEx1.AutoSortColumn = False
   mCGridEx1.NotColumnResize = False
   mCGridEx1.Rebind
   GrdEX1.ColumnAutoResize = True
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrdEx1")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub InitGrdEx2()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

   Call Grid_Init_Default(GrdEX2, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสใบเบิก", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบเบิก", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จัดทำ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 2, jgexAlignLeft)
   m_TotalWidth = 7

   Call CrateGrid(GrdEX2, m_GXColumns, m_TotalWidth)

   Set mCGridEx2 = New CGridEX
   Call mCArray2.init(CONST_COL_COUNT)
   Call mCGridEx2.InitObject(GrdEX2, mCArray2, , False)
  

   mCGridEx2.AutoSortColumn = False
   mCGridEx2.NotColumnResize = False
   mCGridEx2.Rebind
   GrdEX2.ColumnAutoResize = True
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrdEx2")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   
'   If mCArray2.ItemCount = 0 Then
      mCancelLoad = True
'   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


