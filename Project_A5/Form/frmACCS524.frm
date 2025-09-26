VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS524 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาเลขที่อ้างอิงการลงบัญชี [ACCS524]"
   ClientHeight    =   6030
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   9390
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6030
   ScaleWidth      =   9390
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   6015
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   9375
      Begin VB.CommandButton cmdExit 
         Caption         =   "ปิด"
         Height          =   375
         Left            =   8025
         TabIndex        =   5
         Top             =   5520
         Width           =   1095
      End
      Begin VB.CommandButton cmdSelect 
         Caption         =   "เลือก"
         Height          =   375
         Left            =   240
         TabIndex        =   4
         Top             =   5520
         Width           =   1095
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   2000
         Left            =   240
         TabIndex        =   1
         Top             =   120
         Width           =   8880
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   0
            Left            =   2610
            Style           =   1  'Graphical
            TabIndex        =   18
            TabStop         =   0   'False
            Top             =   1440
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   1
            Left            =   6210
            Style           =   1  'Graphical
            TabIndex        =   17
            TabStop         =   0   'False
            Top             =   1440
            Width           =   375
         End
         Begin EMS.SmartTextBox txtAccount_NO 
            Height          =   315
            Left            =   5100
            TabIndex        =   16
            Top             =   1080
            Width           =   1800
            _ExtentX        =   3175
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
         Begin EMS.SmartTextBox txtInvoice_NO 
            Height          =   315
            Left            =   1500
            TabIndex        =   15
            Top             =   1080
            Width           =   1800
            _ExtentX        =   3175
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
         Begin VB.ComboBox cboInvoiceType 
            Height          =   315
            Left            =   1500
            Style           =   2  'Dropdown List
            TabIndex        =   14
            Top             =   720
            Width           =   2400
         End
         Begin VB.CommandButton cmdDivision 
            Caption         =   "..."
            Height          =   330
            Left            =   2200
            TabIndex        =   7
            Top             =   350
            Width           =   375
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   375
            Left            =   7560
            TabIndex        =   3
            Top             =   840
            Width           =   1100
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   375
            Left            =   7560
            TabIndex        =   2
            Top             =   360
            Width           =   1100
         End
         Begin EMS.SmartTextBox txtDivision_Name 
            Height          =   315
            Left            =   2600
            TabIndex        =   8
            Top             =   360
            Width           =   4300
            _ExtentX        =   7594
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
            Left            =   1500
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   0
            Left            =   1500
            TabIndex        =   19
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
            Left            =   5100
            TabIndex        =   20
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
         Begin VB.Label lblDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่ใบสำคัญ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   480
            TabIndex        =   22
            Top             =   1493
            Width           =   915
         End
         Begin VB.Label lbl 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ถึง"
            Height          =   195
            Left            =   4865
            TabIndex        =   21
            Top             =   1493
            Width           =   180
         End
         Begin VB.Label lblAccount_NO 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่อ้างอิงการลงบัญชี"
            Height          =   195
            Left            =   3500
            TabIndex        =   13
            Top             =   1140
            Width           =   1545
         End
         Begin VB.Label lblInvoice_NO 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ใบสำคัญเลขที่"
            Height          =   195
            Left            =   435
            TabIndex        =   12
            Top             =   1140
            Width           =   960
         End
         Begin VB.Label lblInvoiceType 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ประเภทใบสำคัญ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   240
            TabIndex        =   11
            Top             =   780
            Width           =   1155
         End
         Begin VB.Label lblDepartment 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "หน่วยงาน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   705
            TabIndex        =   10
            Top             =   420
            Width           =   690
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   3300
         Left            =   240
         TabIndex        =   6
         Top             =   2180
         Width           =   8880
         _ExtentX        =   15663
         _ExtentY        =   5821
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
         FormatStyle(1)  =   "frmACCS524.frx":0000
         FormatStyle(2)  =   "frmACCS524.frx":00E0
         FormatStyle(3)  =   "frmACCS524.frx":023C
         FormatStyle(4)  =   "frmACCS524.frx":02EC
         FormatStyle(5)  =   "frmACCS524.frx":03A0
         FormatStyle(6)  =   "frmACCS524.frx":0478
         FormatStyle(7)  =   "frmACCS524.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS524.frx":0550
      End
   End
End
Attribute VB_Name = "frmACCS524"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmACCS524"
Private Const SCREEN_ID = "ACCS524"
Private Const TITLE_NAME = "ใบสำคัญเลขอ้างอิงการลงบัญชี [ACCS524]"

Private Enum InvoiceDate
   STARTDATE = 0
   endDate = 1
End Enum

Private mLock As clsLockUI
Private mCArray As CgrdArray
Private mCGridEX As CGridEX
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

Private Sub AddData()

   Dim Data(5) As String

   Data(0) = "1"
   Data(1) = "01/07/2553"
   Data(2) = "ใบสำคัญเจ้าหนี้"
   Data(3) = "P16"
   Data(4) = "EF10-240-53-000016"
   mCArray.Add (Data)
   
   Data(0) = "2"
   Data(1) = "01/07/2553"
   Data(2) = "ใบสำคัญเจ้าหนี้"
   Data(3) = "P17"
   Data(4) = "EF10-240-53-000017"
   mCArray.Add (Data)
   
   Data(0) = "3"
   Data(1) = "02/07/2553"
   Data(2) = "ใบสำคัญเจ้าหนี้"
   Data(3) = "P23"
   Data(4) = "EF10-240-53-000023"
   mCArray.Add (Data)
   
   Data(0) = "4"
   Data(1) = "02/07/2553"
   Data(2) = "ใบสำคัญเจ้าหนี้"
   Data(3) = "P24"
   Data(4) = "EF10-240-53-000024"
   mCArray.Add (Data)
   
   Data(0) = "5"
   Data(1) = "05/07/0223"
   Data(2) = "ใบสำคัญเจ้าหนี้"
   Data(3) = "P27"
   Data(4) = "EF10-240-53-000027"
   mCArray.Add (Data)
   
   '================================================
   
   cboInvoiceType.AddItem ("ใบสั่งจ่ายเช็ค (EF1)")
   cboInvoiceType.AddItem ("ใบนำฝากธนาคาร (EF3)")
   cboInvoiceType.AddItem ("ใบสำคัญเงินสดจ่าย (EF6)")
   cboInvoiceType.AddItem ("ใบสำคัญเงินสดรับ (EF8)")
   cboInvoiceType.AddItem ("ใบสำคัญเจ้าหนี้ (EF10)")
   cboInvoiceType.AddItem ("ใบสำคัญเงินรองจ่าย (EF13)")
   cboInvoiceType.AddItem ("ใบแจ้งหนี้ค่าเช่า (EF15)")
   cboInvoiceType.AddItem ("ใบเพิ่มหนี้ค่าเช่า (EF15/1)")
   cboInvoiceType.AddItem ("ใบลดหนี้ค่าเช่า (EF15/2)")
   cboInvoiceType.AddItem ("ใบเสร็จรับเงิน")
   
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ใบสำคัญ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทใบสำคัญ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ใบสำคัญเลขที่", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่อ้างอิงการลงบัญชี", 4, jgexAlignLeft)
   
   m_TotalWidth = 18
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   
   Call mCArray.Init(5)
   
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
   cboInvoiceType.ListIndex = 4
   
   cmdDate(InvoiceDate.STARTDATE).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(InvoiceDate.endDate).Picture = LoadResPicture("CALENDAR", 0)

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
   acc_code = Trim$(mCArray.Data(grdData.RowIndex(grdData.Row), 0))
   acc_name = Trim$(mCArray.Data(grdData.RowIndex(grdData.Row), 1))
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
