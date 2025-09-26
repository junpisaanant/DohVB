VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS239 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   7185
   ClientLeft      =   105
   ClientTop       =   2925
   ClientWidth     =   10590
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7185
   ScaleWidth      =   10590
   Begin VB.CommandButton cmdEnd 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   9270
      TabIndex        =   10
      Top             =   6720
      Width           =   1230
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   75
      TabIndex        =   9
      Top             =   6720
      Width           =   1230
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1440
      Left            =   80
      TabIndex        =   11
      Top             =   0
      Width           =   10425
      Begin VB.CommandButton cmdCap_id 
         Caption         =   "..."
         Height          =   300
         Left            =   1950
         Style           =   1  'Graphical
         TabIndex        =   23
         TabStop         =   0   'False
         Top             =   1027
         Width           =   315
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   8865
         TabIndex        =   7
         Top             =   660
         Width           =   1335
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   8865
         TabIndex        =   6
         Top             =   300
         Width           =   1335
      End
      Begin VB.CommandButton cmdEng_id 
         Caption         =   "..."
         Height          =   300
         Left            =   1950
         Style           =   1  'Graphical
         TabIndex        =   13
         TabStop         =   0   'False
         Top             =   300
         Width           =   315
      End
      Begin VB.CommandButton cmdMake_id 
         Caption         =   "..."
         Height          =   300
         Left            =   1950
         Style           =   1  'Graphical
         TabIndex        =   12
         TabStop         =   0   'False
         Top             =   660
         Width           =   315
      End
      Begin EMS.SmartTextBox txtEng_id 
         Height          =   315
         Left            =   1290
         TabIndex        =   0
         Top             =   300
         Width           =   615
         _ExtentX        =   1085
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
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
      Begin EMS.SmartTextBox txtMake_id 
         Height          =   315
         Left            =   1290
         TabIndex        =   2
         Top             =   660
         Width           =   615
         _ExtentX        =   1085
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
         MaxValue        =   0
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
      Begin EMS.SmartTextBox txtCap_id 
         Height          =   315
         Left            =   1290
         TabIndex        =   4
         Top             =   1020
         Width           =   615
         _ExtentX        =   1085
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
         MaxValue        =   0
         MaxLength       =   1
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
      Begin EMS.SmartTextBox txtRunning 
         Height          =   315
         Left            =   6645
         TabIndex        =   1
         Top             =   300
         Width           =   990
         _ExtentX        =   1746
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   4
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
      Begin EMS.SmartTextBox txtYear 
         Height          =   315
         Left            =   6645
         TabIndex        =   3
         Top             =   660
         Width           =   990
         _ExtentX        =   1746
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
         MaxValue        =   0
         MaxLength       =   4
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
      Begin EMS.SmartTextBox txtRegNo 
         Height          =   315
         Left            =   6645
         TabIndex        =   5
         Top             =   1020
         Width           =   1440
         _ExtentX        =   2540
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
      Begin EMS.SmartTextBox txtEng_name 
         Height          =   315
         Left            =   2310
         TabIndex        =   14
         TabStop         =   0   'False
         Top             =   300
         Width           =   2805
         _ExtentX        =   4948
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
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
      Begin EMS.SmartTextBox txtMake_name 
         Height          =   315
         Left            =   2310
         TabIndex        =   15
         TabStop         =   0   'False
         Top             =   660
         Width           =   2805
         _ExtentX        =   4948
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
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
      Begin EMS.SmartTextBox txtCap_name 
         Height          =   315
         Left            =   2310
         TabIndex        =   16
         TabStop         =   0   'False
         Top             =   1020
         Width           =   2805
         _ExtentX        =   4948
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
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
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสสมรรถนะ"
         Height          =   195
         Left            =   255
         TabIndex        =   22
         Top             =   1020
         Width           =   960
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสยี่ห้อ"
         Height          =   195
         Left            =   630
         TabIndex        =   21
         Top             =   660
         Width           =   585
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   15
         TabIndex        =   20
         Top             =   285
         Width           =   1200
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเลขทะเบียน"
         Height          =   195
         Left            =   5310
         TabIndex        =   19
         Top             =   1020
         Width           =   1245
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Running Number"
         Height          =   195
         Left            =   5355
         TabIndex        =   18
         Top             =   300
         Width           =   1200
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ปี ค.ศ."
         Height          =   195
         Left            =   6090
         TabIndex        =   17
         Top             =   660
         Width           =   465
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   5100
      Left            =   75
      TabIndex        =   8
      Top             =   1500
      Width           =   10425
      _ExtentX        =   18389
      _ExtentY        =   8996
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      HideSelection   =   2
      HeaderStyle     =   3
      MethodHoldFields=   -1  'True
      AllowEdit       =   0   'False
      BorderStyle     =   2
      GroupByBoxVisible=   0   'False
      RowHeaders      =   -1  'True
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   5
      Column(1)       =   "frmEMSS239.frx":0000
      Column(2)       =   "frmEMSS239.frx":0170
      Column(3)       =   "frmEMSS239.frx":0294
      Column(4)       =   "frmEMSS239.frx":0398
      Column(5)       =   "frmEMSS239.frx":04D0
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS239.frx":0628
      FormatStyle(2)  =   "frmEMSS239.frx":0784
      FormatStyle(3)  =   "frmEMSS239.frx":0834
      FormatStyle(4)  =   "frmEMSS239.frx":08E8
      FormatStyle(5)  =   "frmEMSS239.frx":09C0
      FormatStyle(6)  =   "frmEMSS239.frx":0A78
      ImageCount      =   0
      PrinterProperties=   "frmEMSS239.frx":0B58
   End
End
Attribute VB_Name = "frmEMSS239"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS239"
Private Const SCREEN_ID = "EMSS239"
Private Const TITLE_NAME = "ค้นหาหมายรหัสกรมในสัญญาเช่า"

Private mGridEX As CGridEX
Private mArray As CgrdArray
Private BUDGET_EQUIP_TYPE As String

Private Const Check_True As String = 1
Private Const Check_False As String = 0
Private Const CONST_COL_COUNT = 6
Private Const CONST_DOH_NO = 0
Private Const CONST_CON_EFF_DATE = 1
Private Const CONST_CON_EXP_DATE = 2
Private Const CONST_CON_END_DATE = 3
Private Const CONST_FLAG_APPR = 4
Private Const CONST_DOH_ID = 5

Private m_Cancel As Boolean
Private mDOH_NO As String
Private mDOH_ID As String
Private mEFF_DATE As String
Private mEXP_DATE As String
Private mEND_DATE As String
Private mRENT_ID As String
Public Property Get SelectCancel() As Boolean
   SelectCancel = m_Cancel
End Property
Public Property Get gDOH_NO() As String
   gDOH_NO = mDOH_NO
End Property
Public Property Get gDOH_ID() As String
   gDOH_ID = mDOH_ID
End Property
Public Property Get gEFF_DATE() As String
   gEFF_DATE = mEFF_DATE
End Property
Public Property Get gEXP_DATE() As String
   gEXP_DATE = mEXP_DATE
End Property
Public Property Get gEND_DATE() As String
   gEND_DATE = mEND_DATE
End Property
Public Property Let lRENT_ID(pData As String)
   mRENT_ID = pData
End Property
Private Sub cmdCancel_Click()

On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearField
   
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

Private Sub cmdCap_id_Click()
On Error GoTo ErrHandle
Dim errcode As Long
Dim sData As String
Dim Frm As frmEMSS131
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not ValidateEng_id Then GoTo BEFORE_EXIT
   
   Set Frm = New frmEMSS131
   Frm.gOPTION_STATUS = True
   Frm.EQ_TYPE_CODE = Trim$(txtEng_id.Text)
   Load Frm
   If Not Frm.LoadFormCancel Then
      Frm.show vbModal
      If Not Frm.SelectCancel Then
         txtCap_id.Text = Frm.EQ_CAP_CODE
         txtCap_name.Text = Frm.EQ_CAP_NAME
      Else
         mLock.UnlockUI: If txtCap_id.Enabled Then txtCap_id.SetFocus
      End If
   End If
   Unload Frm

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCap_id_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdChoose_Click()
On Error GoTo ErrHandle

   If Not MyChooseClick Then GoTo BEFORE_EXIT
   Unload Me
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdChoose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub cmdEnd_Click()
On Error GoTo ErrHandle

   Unload Me
   m_Cancel = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEnd_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdEnd_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cmdEng_id_Click()
On Error GoTo ErrHandle
On Error GoTo ErrHandle
Dim Frm As frmEMSS129
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set Frm = New frmEMSS129
   Load Frm
   If Not Frm.LoadFormCancel Then
      Frm.show vbModal
      If Not Frm.SelectCancel Then
         txtEng_id.Text = Frm.gId
         txtEng_name.Text = Frm.gDesc
      End If
   End If
   mLock.UnlockUI: If txtEng_id.Enabled Then txtEng_id.SetFocus
   Unload Frm

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEng_id_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdMake_id_Click()
On Error GoTo ErrHandle
Dim Frm As frmEMSS130
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set Frm = New frmEMSS130
   Frm.gOPTION_STATUS = True
   Load Frm
   Frm.show vbModal
   If Not Frm.SelectCancel Then
      txtMake_id.Text = Frm.gBrandId
      txtMake_name.Text = Frm.gBrandName
   End If
   Unload Frm

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdMake_id_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not ValidateData Then GoTo BEFORE_EXIT
                                         'Taweewat comment 05/08/2004
   If Not LoadData Then GoTo BEFORE_EXIT 'Call ClearField: GoTo BEFORE_EXIT
   cmdChoose.Enabled = True
   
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

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call InitForm_Style(Me, True, True, True)

   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
   Set mGridEX = New CGridEX
   Set mArray = New CgrdArray
   Call InitGrid
   m_Cancel = True
   cmdChoose.Enabled = False
   BUDGET_EQUIP_TYPE = gSelectBudget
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
Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control
            
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      End If
   Next
   
   mArray.Clear
   mGridEX.Rebind
   cmdChoose.Enabled = False
   
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub
Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   Set mLock = Nothing
   Set mGridEX = Nothing
   Set mArray = Nothing
   Set frmEMSS239 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub
Private Sub GridEX1_DblClick()
On Error GoTo ErrHandle

   If Not MyChooseClick Then GoTo BEFORE_EXIT
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GridEX1_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub GridEX1_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle

   If KeyCode = 13 Then
      If Not MyChooseClick Then GoTo BEFORE_EXIT
   End If
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GridEX1_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub InitGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Call Grid_Init_Default(GridEX1, False, True, True)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขรหัสเครื่องจักรกล", 3, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่เริ่มเช่า", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันสิ้นสุดการเช่า", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันสิ้นสุดการเช่าจริง", 2, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditNone, "อนุมัติ", 2, jgexAlignLeft)
m_TotalWidth = 12
   
Call CrateGrid(GridEX1, m_GXColumns, m_TotalWidth)

Call mArray.init(CONST_COL_COUNT)
Call mGridEX.InitObject(GridEX1, mArray, , False)

mGridEX.AutoSortColumn = False
mGridEX.NotColumnResize = True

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
Dim sData As String
Dim pData() As String
Dim pDataReturn() As String
Dim lngRowCount As Long, lngColCount As Long
Dim sEQ_TYPE_CODE As String: Dim sEQ_MAKE_CODE As String
Dim sEQ_CAP_CODE As String: Dim sEQ_NUM As String
Dim sEQ_YY As String: Dim sLICENSE_NUM As String
Dim sLICENSE_NUM_LIKE As String

Dim i As Long

   LoadData = False

   mArray.Clear
   pSASD = gSASc.SASDAlloc

   'input Data
   
   sEQ_TYPE_CODE = ""
   sEQ_MAKE_CODE = ""
   sEQ_CAP_CODE = ""
   sEQ_NUM = ""
   sEQ_YY = ""
   sLICENSE_NUM = ""
   sLICENSE_NUM_LIKE = ""
   
   If Trim$(txtEng_id.Text) <> "" Then sEQ_TYPE_CODE = Trim$(txtEng_id.Text)
   If Trim$(txtMake_id.Text) <> "" Then sEQ_MAKE_CODE = Trim$(txtMake_id.Text)
   If Trim$(txtCap_id.Text) <> "" Then sEQ_CAP_CODE = Trim$(txtCap_id.Text)
   If Trim$(txtRunning.Text) <> "" Then sEQ_NUM = Trim$(txtRunning.Text)
   If Trim$(txtYear.Text) <> "" Then sEQ_YY = Trim$(Mid$(Trim$(txtYear.Text), 3, 2))
   If Trim$(txtRegNo.Text) <> "" Then sLICENSE_NUM = ReplaceStarWithPercent(Trim$(txtRegNo.Text), sLICENSE_NUM_LIKE)
   If Trim$(txtEng_id.Text) = "" And Trim$(txtMake_id.Text) = "" And Trim$(txtCap_id.Text) = "" _
      And Trim$(txtRunning.Text) = "" And Trim$(txtYear.Text) = "" And Trim$(txtRegNo.Text) = "" Then
         Call MsgBox(GetMsg(Require_Condition), vbExclamation)
         mLock.UnlockUI
         txtEng_id.SetFocus
         GoTo BEFORE_EXIT
   End If
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE", sEQ_TYPE_CODE) Then GoTo BEFORE_EXIT
   If Trim$(sEQ_MAKE_CODE) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "EQ_MAKE_CODE", sEQ_MAKE_CODE) Then GoTo BEFORE_EXIT
   End If
   If Trim$(sEQ_CAP_CODE) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "EQ_CAP_CODE", sEQ_CAP_CODE) Then GoTo BEFORE_EXIT
   End If
   If Trim$(sEQ_NUM) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "EQ_NUM", sEQ_NUM) Then GoTo BEFORE_EXIT
   End If
   If Trim$(sEQ_YY) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "EQ_YY", sEQ_YY) Then GoTo BEFORE_EXIT
   End If
   If Trim$(sLICENSE_NUM) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "LICENSE_NUM", sLICENSE_NUM) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "LICENSE_NUM_LIKE", sLICENSE_NUM_LIKE) Then GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "RENT_ID", mRENT_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_LEVEL", gUser.Org_Level) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_CENTER", gUser.Org_Center) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   
   If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E2_LstRentEquipNum", pSASD, 60)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E2_LstRentEquipNum" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If

   If Not CallService(gSASc, "E2_LstRentEquipNum", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
    If Not SASDShow_Return_Get(gSASc, rcode) Then GoTo BEFORE_EXIT

   'Output Data
   lngRowCount = SASDGetValue(gSASc, rcode, row_count)
   lngColCount = SASDGetValue(gSASc, rcode, COL_COUNT)
   ReDim pDataReturn(lngColCount - 1) As String
   ReDim pData(CONST_COL_COUNT - 1) As String

   For i = 0 To lngRowCount - 1
      Call GetData_Record_Array(gSASc, rcode, pDataReturn, i)
      pData(CONST_DOH_ID) = pDataReturn(0)
      pData(CONST_DOH_NO) = Format_Machine(pDataReturn(1))
      pData(CONST_CON_EFF_DATE) = UserDateToThai(pDataReturn(2))
      pData(CONST_CON_EXP_DATE) = UserDateToThai(pDataReturn(3))
      pData(CONST_CON_END_DATE) = UserDateToThai(pDataReturn(4))
      Select Case pDataReturn(5)
         Case gSTATUS_OK
            pData(CONST_FLAG_APPR) = Check_True
         Case gSTATUS_CANCEL
            pData(CONST_FLAG_APPR) = Check_False
      End Select
      mArray.Add pData
   Next i

   mGridEX.Rebind
   LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function
Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
Dim sFormat As String

   ValidateData = False
   
   If Trim$(txtEng_id.Text) <> "" Then
      If Not ValidateEng_id Then GoTo BEFORE_EXIT
   End If
   If Trim$(txtMake_id.Text) <> "" Then If Not ValidateMake_id Then GoTo BEFORE_EXIT
   If Trim$(txtCap_id.Text) <> "" Then If Not ValidateCap_id Then GoTo BEFORE_EXIT

   If Trim$(txtRunning.Text) <> "" Then 'ปี
      If Not IsNumeric(txtRunning.Text) Or Len(txtRunning.Text) <> 4 Then
         Call GetResMsg(0, GetMsg(Invalid_Data, Label5.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtRunning.Enabled Then txtRunning.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If

   If Trim$(txtYear.Text) <> "" Then 'ปี
      If Not IsNumeric(txtYear.Text) Or Len(txtYear.Text) <> 4 Or val(txtYear.Text) > val(gConstYearLimit) Then
         Call GetResMsg(0, GetMsg(Invalid_Data, Label6.Caption, " [YYYY ไม่น้อยกว่า " & gConstYearLimit & "]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtYear.Enabled Then txtYear.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If

   ValidateData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function
Private Function MyChooseClick() As Boolean
On Error GoTo ErrHandle

   MyChooseClick = False
   
   If mArray.ItemCount <> 0 Then
      mDOH_NO = mArray.data(GridEX1.RowIndex(GridEX1.row), CONST_DOH_NO)
      mDOH_ID = mArray.data(GridEX1.RowIndex(GridEX1.row), CONST_DOH_ID)
      mEFF_DATE = mArray.data(GridEX1.RowIndex(GridEX1.row), CONST_CON_EFF_DATE)
      mEXP_DATE = mArray.data(GridEX1.RowIndex(GridEX1.row), CONST_CON_EXP_DATE)
      mEND_DATE = mArray.data(GridEX1.RowIndex(GridEX1.row), CONST_CON_END_DATE)
      m_Cancel = False
      Unload Me
   End If

   MyChooseClick = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyChooseClick")
   Err.Raise gErrhandler.LastErrNo, "MyChooseClick", gErrhandler.LastErrMsg
End Function

Private Sub txtCap_id_Change()
On Error GoTo ErrHandle
   txtCap_name.Text = ""
   mArray.Clear
   mGridEX.Rebind
   cmdChoose.Enabled = False
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCap_id_Change")
   Err.Raise gErrhandler.LastErrNo, "txtCap_id_Change", gErrhandler.LastErrMsg
End Sub

Private Sub txtCap_id_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtCap_id)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCap_id_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtCap_id_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtCap_id_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyCode = 13 Then
      If Trim$(txtCap_id.Text) = "" Then GoTo BEFORE_EXIT
      If Not ValidateEng_id Then txtCap_id.Text = "": GoTo BEFORE_EXIT
      If Not ValidateCap_id Then GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtCap_id_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub txtEng_id_Change()
On Error GoTo ErrHandle

   txtEng_name.Text = ""
   txtCap_id.Text = ""
   txtCap_name.Text = ""
   mArray.Clear
   mGridEX.Rebind
   cmdChoose.Enabled = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEng_id_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub txtEng_id_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtEng_id)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEng_id_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub txtEng_id_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If KeyCode = 13 Then
      If Trim$(txtEng_id.Text) = "" Then GoTo BEFORE_EXIT
      If Not ValidateEng_id Then GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEng_id_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Function ValidateEng_id() As Boolean
On Error GoTo ErrHandle
Dim sEngName As String

   ValidateEng_id = False

   If Not Validate_Engid(txtEng_id.Text, Label1.Caption) Then
      mLock.UnlockUI: If txtEng_id.Enabled Then txtEng_id.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not LoadData_Engid(txtEng_id.Text, sEngName, Label1.Caption) Then
      mLock.UnlockUI: If txtEng_id.Enabled Then txtEng_id.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   txtEng_name.Text = sEngName
   
   ValidateEng_id = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData_id")
   Err.Raise gErrhandler.LastErrNo, "ValidateData_id", gErrhandler.LastErrMsg
End Function
Private Sub txtMake_id_Change()
On Error GoTo ErrHandle
   txtMake_name.Text = ""
   mArray.Clear
   mGridEX.Rebind
   cmdChoose.Enabled = False
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMake_id_Change")
   Err.Raise gErrhandler.LastErrNo, "txtMake_id_Change", gErrhandler.LastErrMsg
End Sub
Private Sub txtMake_id_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtMake_id)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMake_id_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtMake_id_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtMake_id_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode = 13 Then
      If Trim$(txtMake_id.Text) = "" Then
         GoTo BEFORE_EXIT
      End If
      If Not ValidateMake_id Then GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtMake_id_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Function ValidateMake_id() As Boolean
On Error GoTo ErrHandle
Dim sName As String
ValidateMake_id = False

   If txtMake_id.Locked = True Then ValidateMake_id = True: GoTo BEFORE_EXIT

   If Trim$(txtMake_id.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, Label2.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtMake_id.Enabled Then txtMake_id.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not IsNumeric(txtMake_id.Text) Or Len(Trim$(txtMake_id.Text)) <> 3 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, Label2.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtMake_id.Enabled Then txtMake_id.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not LoadDataMake_id(txtMake_id.Text, Label2.Caption, sName) Then
      mLock.UnlockUI
      If txtMake_id.Enabled Then txtMake_id.SetFocus
      GoTo BEFORE_EXIT
   Else
      txtMake_name.Text = sName
   End If
      
ValidateMake_id = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateMake_id")
   Err.Raise gErrhandler.LastErrNo, "ValidateMake_id", gErrhandler.LastErrMsg
End Function
Private Function LoadDataMake_id(ByRef sModel As String, ByRef sLabel As String, ByRef sName As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim sChek As String
Dim sBrandId As String

   LoadDataMake_id = False
   
   sBrandId = Trim$(sModel)

   pSASD = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   'input Data
   If Not SASDAddVar(gSASc, pSASD, "EQ_MAKE_CODE", sBrandId) Then GoTo BEFORE_EXIT
   If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E1_GetEquipMake", pSASD, 60)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E1_GetEquipMake" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   
   If Not CallService(gSASc, "E1_GetEquipMake", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
   If Not SASDShow_Return_Get(gSASc, rcode, , , , sLabel) Then GoTo BEFORE_EXIT

   'Output Data
'   If gSASc.SASDGetValue(rcode, "STATUS") = gSTATUS_CANCEL Then
'      Call GetResMsg(0, "ข้อมูล" & sLabel & "ไม่สามารถใช้งานได้โปรดระบุใหม่", "เนื่องจากข้อมูล" & sLabel & "เป็นสถานะยกเลิกใช้งาน" _
'                      , vbExclamation, MSG_TITLE_EXCLAMATION)
'      GoTo BEFORE_EXIT
'   Else
      sName = gSASc.SASDGetValue(rcode, "EQ_MAKE_NAME")
'   End If
  
   LoadDataMake_id = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataMake_id")
   Err.Raise gErrhandler.LastErrNo, "LoadDataMake_id", gErrhandler.LastErrMsg
End Function
Private Function ValidateCap_id() As Boolean
On Error GoTo ErrHandle
ValidateCap_id = False

   If txtCap_id.Locked = True Then ValidateCap_id = True: GoTo BEFORE_EXIT

   Select Case Len(Trim$(txtCap_id.Text))
      Case Is = 0
         Call GetResMsg(0, GetMsg(Missing_Data, "รหัสสมรรถนะ", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtCap_id.Enabled Then txtCap_id.SetFocus
         GoTo BEFORE_EXIT
      Case Is < 1 Or Not IsNumeric(txtCap_id.Text)
         Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสสมรรถนะ", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtCap_id.Enabled Then txtCap_id.SetFocus
         GoTo BEFORE_EXIT
   End Select
     
   If Not LoadDataCap_id Then
      mLock.UnlockUI
      If txtCap_id.Enabled Then txtCap_id.SetFocus
      GoTo BEFORE_EXIT
   End If
   
ValidateCap_id = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateCap_id")
   Err.Raise gErrhandler.LastErrNo, "ValidateCap_id", gErrhandler.LastErrMsg
End Function
Private Function LoadDataCap_id() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim sChek As String
Dim sID As String
Dim sCode As String

   LoadDataCap_id = False

   sID = Trim$(txtEng_id.Text)
   sCode = Trim$(txtCap_id.Text)

   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE", sID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "EQ_CAP_CODE", sCode) Then GoTo BEFORE_EXIT
   If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E1_GetEquipCap", pSASD, 60)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If

   If Not CallService(gSASc, "E1_GetEquipCap", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

'  Check data
   If Not SASDShow_Return_Get(gSASc, rcode, , , , "รหัสสมรรถนะ") Then GoTo BEFORE_EXIT

   'Output Data
'   If gSASc.SASDGetValue(rcode, "STATUS") = gSTATUS_CANCEL Then
'      Call GetResMsg(0, "ข้อมูลรหัสสมรรถนะไม่สามารถใช้งานได้โปรดระบุใหม่", "เนื่องจากข้อมูลรหัสสมรรถนะเป็นสถานะยกเลิกใช้งาน" _
'                      , vbExclamation, MSG_TITLE_EXCLAMATION)
'      GoTo BEFORE_EXIT
'   Else
      txtCap_name.Text = gSASc.SASDGetValue(rcode, "EQ_CAP_NAME")
'   End If

   LoadDataCap_id = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataCap_id")
   Err.Raise gErrhandler.LastErrNo, "LoadDataCap_id", gErrhandler.LastErrMsg
End Function
Private Sub txtRegNo_Click()
On Error GoTo ErrHandle
   mArray.Clear
   mGridEX.Rebind
   cmdChoose.Enabled = False
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRegNo_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRegNo_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtRegNo)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRegNo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRunning_Change()
On Error GoTo ErrHandle
   mArray.Clear
   mGridEX.Rebind
   cmdChoose.Enabled = False
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRunning_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub txtRunning_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtRunning)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRunning_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_Change()
On Error GoTo ErrHandle
   mArray.Clear
   mGridEX.Rebind
   cmdChoose.Enabled = False
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtYear)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
