VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS513s 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ข้อมูลการปิดบัญชีสิ้นเดือน [ACCS531]"
   ClientHeight    =   6030
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   9390
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6030
   ScaleWidth      =   9390
   StartUpPosition =   3  'Windows Default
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
         Left            =   8040
         TabIndex        =   8
         Top             =   5520
         Width           =   1095
      End
      Begin VB.CommandButton cmdSelect 
         Caption         =   "เลือก"
         Height          =   375
         Left            =   240
         TabIndex        =   7
         Top             =   5520
         Width           =   1095
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   1560
         Left            =   240
         TabIndex        =   1
         Top             =   120
         Width           =   8895
         Begin EMS.SmartTextBox txtYear 
            Height          =   315
            Left            =   1560
            TabIndex        =   14
            Top             =   720
            Width           =   700
            _ExtentX        =   1244
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   0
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
         Begin VB.CommandButton cmdDivision 
            Caption         =   "..."
            Height          =   320
            Left            =   2295
            TabIndex        =   10
            Top             =   360
            Width           =   375
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   375
            Left            =   7560
            TabIndex        =   4
            Top             =   720
            Width           =   1095
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   375
            Left            =   7560
            TabIndex        =   3
            Top             =   240
            Width           =   1095
         End
         Begin VB.ComboBox cboMonth 
            Height          =   315
            Left            =   1530
            Style           =   2  'Dropdown List
            TabIndex        =   2
            Top             =   1080
            Width           =   1900
         End
         Begin EMS.SmartTextBox txtDivision_Name 
            Height          =   315
            Left            =   2700
            TabIndex        =   11
            Top             =   360
            Width           =   4095
            _ExtentX        =   7223
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "แขวงการทางสงขลาที่ 1"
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
            Left            =   1560
            TabIndex        =   12
            Top             =   360
            Width           =   700
            _ExtentX        =   1244
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin VB.Label lblDepartment 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "หน่วยงาน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   800
            TabIndex        =   13
            Top             =   420
            Width           =   690
         End
         Begin VB.Label lblMonth 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เดือน"
            Height          =   195
            Left            =   1100
            TabIndex        =   6
            Top             =   1140
            Width           =   390
         End
         Begin VB.Label lblYear 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ปีงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   620
            TabIndex        =   5
            Top             =   780
            Width           =   870
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   3700
         Left            =   240
         TabIndex        =   9
         Top             =   1740
         Width           =   8880
         _ExtentX        =   15663
         _ExtentY        =   6535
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
         FormatStyle(1)  =   "frmACCS513s.frx":0000
         FormatStyle(2)  =   "frmACCS513s.frx":00E0
         FormatStyle(3)  =   "frmACCS513s.frx":023C
         FormatStyle(4)  =   "frmACCS513s.frx":02EC
         FormatStyle(5)  =   "frmACCS513s.frx":03A0
         FormatStyle(6)  =   "frmACCS513s.frx":0478
         FormatStyle(7)  =   "frmACCS513s.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS513s.frx":0550
      End
   End
End
Attribute VB_Name = "frmACCS513s"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmACCS513s"
Private Const SCREEN_ID = "ACCS513s"
Private Const TITLE_NAME = "ข้อมูลการปิดบัญชีสิ้นเดือน"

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

Private Sub AddData()

   Dim data(5) As String

   data(0) = "ต.ค.-51"
   data(1) = "03/11/2551"
   data(2) = "งามตา ใจใส"
   data(3) = "ตรวจสอบแล้ว"
   data(4) = ""
   mCArray.Add (data)
   
   data(0) = "พ.ย.-51"
   data(1) = "01/12/2551"
   data(2) = "งามตา ใจใส"
   data(3) = "ตรวจสอบแล้ว"
   data(4) = ""
   mCArray.Add (data)
   
   data(0) = "ธ.ค.-51"
   data(1) = "01/01/2552"
   data(2) = "งามตา ใจใส"
   data(3) = "ตรวจสอบแล้ว"
   data(4) = ""
   mCArray.Add (data)
   
   data(0) = "ม.ค.-52"
   data(1) = "02/02/2552"
   data(2) = "งามตา ใจใส"
   data(3) = "ตรวจสอบแล้ว"
   data(4) = ""
   mCArray.Add (data)
   
   data(0) = "ก.พ.-52"
   data(1) = "03/03/2552"
   data(2) = "งามตา ใจใส"
   data(3) = "ตรวจสอบแล้ว"
   data(4) = ""
   mCArray.Add (data)
   
   data(0) = "มี.ค.-52"
   data(1) = "01/04/2552"
   data(2) = "งามตา ใจใส"
   data(3) = "ตรวจสอบแล้ว"
   data(4) = ""
   mCArray.Add (data)
   
   data(0) = "เม.ย.-52"
   data(1) = "01/05/2552"
   data(2) = "งามตา ใจใส"
   data(3) = "ตรวจสอบแล้ว"
   data(4) = ""
   mCArray.Add (data)
   
   data(0) = "พ.ค.-52"
   data(1) = "02/06/2552"
   data(2) = "งามตา ใจใส"
   data(3) = "ตรวจสอบแล้ว"
   data(4) = ""
   mCArray.Add (data)
   
   data(0) = "มิ.ย.-52"
   data(1) = "01/07/2552"
   data(2) = "งามตา ใจใส"
   data(3) = "ตรวจสอบแล้ว"
   data(4) = ""
   mCArray.Add (data)
   
   data(0) = "ก.ค.-52"
   data(1) = "01/08/2552"
   data(2) = "งามตา ใจใส"
   data(3) = "ตรวจสอบแล้ว"
   data(4) = ""
   mCArray.Add (data)
   
   data(0) = "ส.ค.-52"
   data(1) = "03/09/2552"
   data(2) = "งามตา ใจใส"
   data(3) = "ตรวจสอบแล้ว"
   data(4) = ""
   mCArray.Add (data)
   
   data(0) = "ก.ย.-52"
   data(1) = "01/10/2552"
   data(2) = "งามตา ใจใส"
   data(3) = "ตรวจสอบแล้ว"
   data(4) = ""
   mCArray.Add (data)
   
   data(0) = "ต.ค.-52"
   data(1) = "02/11/2552"
   data(2) = "ยุภา มีดี"
   data(3) = "ตรวจสอบแล้ว"
   data(4) = ""
   mCArray.Add (data)
   
   '==============================================================
   
   cboMonth.AddItem ("ตุลาคม")
   cboMonth.AddItem ("พฤศจิกายน")
   cboMonth.AddItem ("ธันวาคม")
   cboMonth.AddItem ("มกราคม")
   cboMonth.AddItem ("กุมภาพันธ์")
   cboMonth.AddItem ("มีนาคม")
   cboMonth.AddItem ("เมษายน")
   cboMonth.AddItem ("พฤษภาคม")
   cboMonth.AddItem ("มิถุนายน")
   cboMonth.AddItem ("กรกฏาคม")
   cboMonth.AddItem ("สิงหาคม")
   cboMonth.AddItem ("กันยายน")
   
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เดือน/ ปี", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ปิดบัญชี", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ฃื่อผู้ปิดบัญชี", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายละเอียด", 4, jgexAlignLeft)
   
   m_TotalWidth = 18
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 600)
   
   
   Call mCArray.init(5)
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
