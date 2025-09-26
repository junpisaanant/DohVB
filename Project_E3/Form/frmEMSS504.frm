VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmEMSS504 
   Appearance      =   0  'Flat
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "สอบถามข้อมูลเครื่องจักรกลที่ขอจำหน่าย"
   ClientHeight    =   7095
   ClientLeft      =   1905
   ClientTop       =   2775
   ClientWidth     =   12810
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7095
   ScaleWidth      =   12810
   ShowInTaskbar   =   0   'False
   Begin VB.Frame fraButtom 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "Frame4"
      Height          =   510
      Left            =   45
      TabIndex        =   21
      Top             =   6615
      Width           =   11445
      Begin VB.CommandButton cmdRunResult 
         Caption         =   "ประมวลผลซ่อมปรับปรุงสภาพ"
         Height          =   375
         Left            =   270
         TabIndex        =   17
         Top             =   45
         Width           =   2625
      End
      Begin VB.CommandButton cmdPrint 
         Caption         =   "พิมพ์"
         Height          =   375
         Left            =   2970
         TabIndex        =   18
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "ออก"
         Height          =   375
         Left            =   10080
         TabIndex        =   19
         Top             =   45
         Width           =   1335
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6675
      Left            =   0
      TabIndex        =   20
      Top             =   -45
      Width           =   11550
      Begin VB.Frame fraCondition 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลือกเงื่อนไข"
         Height          =   1155
         Left            =   150
         TabIndex        =   22
         Top             =   150
         Width           =   11280
         Begin VB.CommandButton cmdFindOwner 
            Caption         =   "..."
            Height          =   315
            Index           =   0
            Left            =   4605
            TabIndex        =   2
            TabStop         =   0   'False
            Top             =   645
            Width           =   375
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   345
            Left            =   9810
            TabIndex        =   5
            Top             =   675
            Width           =   1260
         End
         Begin VB.CommandButton cmdSerach 
            Caption         =   "ค้นหา"
            Height          =   345
            Left            =   9810
            TabIndex        =   4
            Top             =   270
            Width           =   1260
         End
         Begin EMS.SmartTextBox txtDescOwner 
            Height          =   315
            Index           =   0
            Left            =   5040
            TabIndex        =   3
            TabStop         =   0   'False
            Top             =   645
            Width           =   2940
            _ExtentX        =   5186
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
            Left            =   3900
            TabIndex        =   0
            Top             =   300
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   0
            MaxLength       =   4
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
         Begin MSMask.MaskEdBox MskAddressOwner 
            Height          =   285
            Index           =   0
            Left            =   3900
            TabIndex        =   1
            Top             =   675
            Width           =   660
            _ExtentX        =   1164
            _ExtentY        =   503
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ศูนย์เครื่องจักรกล"
            ForeColor       =   &H00FF0000&
            Height          =   330
            Left            =   2310
            TabIndex        =   24
            Top             =   690
            Width           =   1530
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ประจำปีงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   330
            Left            =   2010
            TabIndex        =   23
            Top             =   330
            Width           =   1830
         End
      End
      Begin VB.Frame fraGrid 
         BackColor       =   &H00FFFFFF&
         Height          =   4875
         Left            =   150
         TabIndex        =   25
         Top             =   1680
         Width           =   11265
         Begin GridEX20.GridEX grdEX_Plan 
            Height          =   4575
            Left            =   90
            TabIndex        =   7
            Top             =   210
            Width           =   9000
            _ExtentX        =   15875
            _ExtentY        =   8070
            Version         =   "2.0"
            BoundColumnIndex=   ""
            ReplaceColumnIndex=   ""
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
            FormatStyle(1)  =   "frmEMSS504.frx":0000
            FormatStyle(2)  =   "frmEMSS504.frx":015C
            FormatStyle(3)  =   "frmEMSS504.frx":020C
            FormatStyle(4)  =   "frmEMSS504.frx":02C0
            FormatStyle(5)  =   "frmEMSS504.frx":0398
            FormatStyle(6)  =   "frmEMSS504.frx":0450
            ImageCount      =   0
            PrinterProperties=   "frmEMSS504.frx":0530
         End
         Begin GridEX20.GridEX grdEX_Plan_D 
            Height          =   4575
            Left            =   9150
            TabIndex        =   8
            TabStop         =   0   'False
            Top             =   210
            Width           =   2025
            _ExtentX        =   3572
            _ExtentY        =   8070
            Version         =   "2.0"
            BoundColumnIndex=   ""
            ReplaceColumnIndex=   ""
            EmptyRows       =   -1  'True
            HeaderStyle     =   3
            MethodHoldFields=   -1  'True
            AllowColumnDrag =   0   'False
            AllowEdit       =   0   'False
            BorderStyle     =   3
            GroupByBoxVisible=   0   'False
            DataMode        =   99
            ColumnHeaderHeight=   285
            IntProp1        =   0
            IntProp2        =   0
            IntProp7        =   0
            FormatStylesCount=   6
            FormatStyle(1)  =   "frmEMSS504.frx":0708
            FormatStyle(2)  =   "frmEMSS504.frx":0864
            FormatStyle(3)  =   "frmEMSS504.frx":0914
            FormatStyle(4)  =   "frmEMSS504.frx":09C8
            FormatStyle(5)  =   "frmEMSS504.frx":0AA0
            FormatStyle(6)  =   "frmEMSS504.frx":0B58
            ImageCount      =   0
            PrinterProperties=   "frmEMSS504.frx":0C38
         End
      End
      Begin VB.Frame fraSign 
         BackColor       =   &H00FFFFFF&
         Height          =   4875
         Left            =   150
         TabIndex        =   26
         Top             =   1680
         Width           =   11265
         Begin VB.Frame fraPS 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ผู้รับรอง"
            Height          =   1665
            Left            =   6180
            TabIndex        =   31
            Top             =   1410
            Width           =   3225
            Begin VB.CommandButton cmdCalen 
               Enabled         =   0   'False
               Height          =   315
               Index           =   1
               Left            =   2160
               Picture         =   "frmEMSS504.frx":0E10
               Style           =   1  'Graphical
               TabIndex        =   16
               TabStop         =   0   'False
               Top             =   1140
               Width           =   375
            End
            Begin EMS.ComboSelect cboPS 
               Height          =   315
               Left            =   300
               TabIndex        =   13
               Top             =   360
               Width           =   2625
               _ExtentX        =   4630
               _ExtentY        =   556
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               BackColor       =   16777215
            End
            Begin MSMask.MaskEdBox mskDate 
               Height          =   315
               Index           =   1
               Left            =   990
               TabIndex        =   15
               Top             =   1155
               Width           =   1140
               _ExtentX        =   2011
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               Enabled         =   0   'False
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin EMS.SmartTextBox txtPSPos 
               Height          =   315
               Left            =   990
               TabIndex        =   14
               Top             =   750
               Width           =   1935
               _ExtentX        =   3413
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
               MaxValue        =   0
               MaxLength       =   100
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
            Begin VB.Label Label4 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ตำแหน่ง "
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   315
               TabIndex        =   27
               Top             =   810
               Width           =   645
            End
            Begin VB.Label Label3 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "วันที่ "
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   600
               TabIndex        =   32
               Top             =   1200
               Width           =   360
            End
         End
         Begin VB.Frame fraDSign 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ผู้ทำรายงาน"
            Height          =   1665
            Left            =   2010
            TabIndex        =   28
            Top             =   1410
            Width           =   3225
            Begin VB.CommandButton cmdCalen 
               Enabled         =   0   'False
               Height          =   315
               Index           =   0
               Left            =   2160
               Picture         =   "frmEMSS504.frx":1510
               Style           =   1  'Graphical
               TabIndex        =   12
               TabStop         =   0   'False
               Top             =   1140
               Width           =   375
            End
            Begin EMS.ComboSelect cboSign 
               Height          =   315
               Left            =   300
               TabIndex        =   9
               Top             =   360
               Width           =   2625
               _ExtentX        =   4630
               _ExtentY        =   556
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               BackColor       =   16777215
            End
            Begin MSMask.MaskEdBox mskDate 
               Height          =   315
               Index           =   0
               Left            =   990
               TabIndex        =   11
               Top             =   1155
               Width           =   1140
               _ExtentX        =   2011
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               Enabled         =   0   'False
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin EMS.SmartTextBox txtSignPos 
               Height          =   315
               Left            =   990
               TabIndex        =   10
               Top             =   750
               Width           =   1935
               _ExtentX        =   3413
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
               MaxValue        =   0
               MaxLength       =   100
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
            Begin VB.Label Label2 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "วันที่ "
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   600
               TabIndex        =   30
               Top             =   1200
               Width           =   360
            End
            Begin VB.Label Label18 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ตำแหน่ง "
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   315
               TabIndex        =   29
               Top             =   810
               Width           =   645
            End
         End
      End
      Begin EMS_Control.SmartTab stbSelect 
         Height          =   555
         Left            =   150
         TabIndex        =   6
         Top             =   1320
         Width           =   9465
         _ExtentX        =   16695
         _ExtentY        =   979
         CaptionColor    =   4210752
         BeginProperty CaptionFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         DisableCaptionColor=   14737632
         FocusLineColor  =   0
         MenuStyle       =   0
         FixWidth        =   0   'False
      End
   End
End
Attribute VB_Name = "frmEMSS504"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mScreenNo As String
Private mMode As Enum_ScrMode

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS504"
Private Const SCREEN_ID = "EMSS504"
Private Const TITLE_NAME = "ติดตามผลการซ่อมปรับปรุงสภาพ"

'######################    Plan ##################################

Private Const CONST_COL_COUNT = 35
Private Const CONST_DOH_NO = 0            '[n]  หมายเลขเครื่องจักรกล
Private Const CONST_DOH_NAME = 1          '[n]   ชื่อเครื่องจักรกล
Private Const CONST_EQ_MAKE_NAME_MODEL_NAME = 2       '[n]   ยี่ห้อ / '[n]  รุ่น
Private Const CONST_OWNER_ORG_CODE_SCODE = 3         '[n] สังกัดหน่วยงาน
Private Const CONST_ORG_CODE_SCODE_REPAIR = 4  '[n]   รหัส ของหน่วยงานที่ซ่อม Y: ต้นสังกัดซ่อมN: หน่วยงานอื่นซ่อม
Private Const CONST_PLAN_ACTUAL_NAME = 5      '[n]   แผน/ผล
Private Const CONST_METER = 6                        '[n] มิเตอร์
Private Const CONST_EXCEED_NAME = 7                  '[n]   เกิน อายุที่ VB ถ้า EXCEED[i] > 0 ให้แสดง เกิน
Private Const CONST_EQ_ORDER = 8          '[n]   ความสำคัญในการซ่อมใหญ่
Private Const CONST_MONTH10 = 9          '[n] เดือนที่คาดว่าจะซ่อม เดือน 10Y = ซ่อม / N = ไม่ซ่อม
Private Const CONST_MONTH11 = 10          '[n] เดือนที่คาดว่าจะซ่อม เดือน 11Y = ซ่อม / N = ไม่ซ่อม
Private Const CONST_MONTH12 = 11          '[n] เดือนที่คาดว่าจะซ่อม เดือน 12Y = ซ่อม / N = ไม่ซ่อม
Private Const CONST_MONTH1 = 12           '[n]  เดือนที่คาดว่าจะซ่อม เดือน 1Y = ซ่อม / N = ไม่ซ่อม
Private Const CONST_MONTH2 = 13           '[n]  เดือนที่คาดว่าจะซ่อม เดือน 2Y = ซ่อม / N = ไม่ซ่อม
Private Const CONST_MONTH3 = 14           '[n]  เดือนที่คาดว่าจะซ่อม เดือน 3Y = ซ่อม / N = ไม่ซ่อม
Private Const CONST_MONTH4 = 15           '[n]  เดือนที่คาดว่าจะซ่อม เดือน 4Y = ซ่อม / N = ไม่ซ่อม
Private Const CONST_MONTH5 = 16           '[n]  เดือนที่คาดว่าจะซ่อม เดือน 5Y = ซ่อม / N = ไม่ซ่อม
Private Const CONST_MONTH6 = 17           '[n]  เดือนที่คาดว่าจะซ่อม เดือน 6Y = ซ่อม / N = ไม่ซ่อม
Private Const CONST_MONTH7 = 18           '[n]  เดือนที่คาดว่าจะซ่อม เดือน 7Y = ซ่อม / N = ไม่ซ่อม
Private Const CONST_MONTH8 = 19           '[n]  เดือนที่คาดว่าจะซ่อม เดือน 8Y = ซ่อม / N = ไม่ซ่อม
Private Const CONST_MONTH9 = 20           '[n]  เดือนที่คาดว่าจะซ่อม เดือน 9Y = ซ่อม / N = ไม่ซ่อม
Private Const CONST_TOTAL = 21                        'ประมาณค่าจ่างซ่อม + ประมาณค่าอะไหล่
Private Const CONST_EFFORT = 22           '[n]  เวลาทำการ (คน / วัน)
Private Const CONST_EST_REPAIR_EXPENSE = 23  '[n]  ประมาณค่าจ่างซ่อม
Private Const CONST_EST_PART_EXPENSE = 24    '[n] ประมาณค่าอะไหล่
Private Const CONST_DOH_ID = 25            '[n]  ID ของ เครื่องจักรกล
Private Const CONST_MAJOR_ID = 26          '[n]   ID ของ MAJOR_ID
Private Const CONST_FLAG_YEARLY = 27       '[n]   Flag ประจำปีY: ประจำปีN: ระหว่างปี
Private Const CONST_OWNER_ORG_ID = 28      '[n]  สังกัดหน่วยงาน(ID)
Private Const CONST_EXCEED = 29       '[n]  เกิน อายุที่ VB ถ้า EXCEED[I] > 0 แสดง "เกิน"
Private Const CONST_FLAG_OWNER_REPAIR = 30   '[n]  Y: ต้นสังกัดซ่อมN: หน่วยงานอื่นซ่อม
Private Const CONST_ORG_ID_REPAIR = 31     '[n]   ID ของหน่วยงานที่ซ่อม
Private Const CONST_PLAN_ACTUAL = 32      '[n]   แผน/ผล
Private Const CONST_STANDARD = 33  'อายุมาตราฐาน
Private Const CONST_PERCENT = 34  '%ความก้าวหน้า

Private mCArray_Plan As CGrdArray
Private mCGridEx_Plan As CGridEX

'######################    Plan Detail ##################################
Private Const CONST_COL_COUNT_D = 6
Private Const CONST_EQ_SYSTEM_CODE_D = 0  'ระบบ
Private Const CONST_PLAN_NAME_D = 1 'แผน
Private Const CONST_ACTUAL_NAME_D = 2 'ผล
Private Const CONST_PLAN_ACTUAL_D = 3 'แผน/ผล
Private Const CONST_DOH_NO_D = 4
Private Const CONST_MAJOR_ID_D = 5

Private mCArray_Plan_D As CGrdArray
Private mCGridEx_Plan_D As CGridEX
Private mClsPlan_D As clsActualPlan

Private Sub cboPS_Click()
   txtPSPos.Text = cboPS.Text2
End Sub

Private Sub cboPS_Change()
   txtPSPos.Text = cboPS.Text2
End Sub

Private Sub cboSign_Click()
  txtSignPos.Text = cboSign.Text2
End Sub

Private Sub cboSign_Change()
   txtSignPos.Text = cboSign.Text2
End Sub

Private Sub cmdCalen_Click(Index As Integer)
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call ClickCalendar(mskDate(Index))
   If Not mLock Is Nothing Then mLock.UnlockUI
   mskDate(Index).SetFocus
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCalen_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub cmdClear_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call ClearData
Call Chk_Enable_Master(RET_DATA_NOT_FOUND)
mLock.UnlockUI
If txtYear.Enabled Then txtYear.SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearData(Optional ByVal exTxtYear As Boolean = False)
On Error GoTo ErrHandle

If Not exTxtYear Then
   txtYear.Text = ""
End If

If gUser.Org_Center = "Y" Then
   MskAddressOwner(0).Text = gConstOrgAddressFormat
   MskAddressOwner(0).tag = ""
   txtDescOwner(0).Text = ""
End If

cboSign.Text = ""
cboPS.Text = ""
txtSignPos.Text = ""
txtPSPos.Text = ""
mskDate(0).Text = gConstMskDate
mskDate(1).Text = gConstMskDate

Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearData")
   err.Raise gErrhandler.LastErrNo, "ClearData", gErrhandler.LastErrMsg
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

    Unload Me
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdFindOwner_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call ShowPopUpOrg_Addresss(MskAddressOwner(Index))

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFindOwner_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub ShowPopUpOrg_Addresss(mskAd As MaskEdBox)
On Error GoTo ErrHandle
Dim frm As frmEMSS815
Dim sOrgCode As String
Set frm = New frmEMSS815

frm.gService_Type = gUser.Org_Level
frm.gService_Option = gOrgIntType.Internal
frm.gWITH_IN_ORG_LOGIN = FLAG_N
frm.gINCLUDE_SUB_ORG = FLAG_Y
frm.gAMPHUR_LEVEL = FLAG_N
frm.gCase = gConstCaseE5_EMSS504
frm.gStatus = FLAG_Y
frm.gSCREEN_ID = "EMSS815"
frm.gTITLE_NAME = "ค้นหาหน่วยงาน"
frm.show vbModal
If Not frm.SelectCancel Then
   sOrgCode = frm.gOrg_Code
   sOrgCode = sOrgCode & "-" & frm.gORG_SUBCODE
   mskAd.Text = sOrgCode
   mskAd.tag = frm.gOrg_ID
   If mskAd.name = "MskAddressOwner" Then   'สังกัด
      txtDescOwner(mskAd.Index).Text = frm.gOrg_Name
   End If
   mLock.UnlockUI
   If mskAd.Enabled Then mskAd.SetFocus
End If

Unload frm

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpOrg_Addresss")
   err.Raise gErrhandler.LastErrNo, "ShowPopUpOrg_Addresss", gErrhandler.LastErrMsg
End Sub


Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
Dim Errcode As Long
Dim mClsReport As clsReport
Dim sDateTime As String
Dim mCArryAllDetail As CGrdArray
 
   Set mCArryAllDetail = New CGrdArray
   Call mCArryAllDetail.init(CONST_COL_COUNT_D)
   Call mClsPlan_D.ActionAllData(mCArryAllDetail)
 
    sDateTime = GetServerUserDate

    Set mClsReport = New clsRptEMSF504
'************** load form preview *******************
    Load frmPreview
    mClsReport.CGridArrayIndex = 0    ' master
    Set mClsReport.CGridArray = mCArray_Plan
    mClsReport.CGridArrayIndex = 1    ' All Detail
    Set mClsReport.CGridArray = mCArryAllDetail
    
    Set mClsReport.VSPrinter = frmPreview.mSVSP
    
    Call mClsReport.AddParam(Trim$(txtDescOwner(0).Text), "ORG_NAME")
    Call mClsReport.AddParam(MskAddressOwner(0).Text, "ORG_CODE")
    Call mClsReport.AddParam(sDateTime, "DATE_TIME")
    Call mClsReport.AddParam(txtYear.Text, "YEAR_REPORT")

    Call mClsReport.AddParam(cboSign.Text, "REPORT_NAME")
    Call mClsReport.AddParam(txtSignPos.Text, "REPORT_POS")
    If mskDate(0).Text <> gConstMskDate Then
      Call mClsReport.AddParam(mskDate(0).Text, "REPORT_DATE")
    Else
      Call mClsReport.AddParam("", "REPORT_DATE")
    End If
    Call mClsReport.AddParam(cboPS.Text, "PS_NAME")
    Call mClsReport.AddParam(txtPSPos.Text, "PS_POS")
   If mskDate(1).Text <> gConstMskDate Then
      Call mClsReport.AddParam(mskDate(1).Text, "PS_DATE")
    Else
      Call mClsReport.AddParam("", "PS_DATE")
    End If
    
'************* Preview Report *********************
   If Not mClsReport.Previews(Errcode) Then GoTo BEFORE_EXIT
'************** Show Report ************************
   Call Openform_Child(frmPreview, frmMain.hwnd, True)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrint_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdRunResult_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim mblnAllOrg As Boolean
Dim sYear As String, sOrg_ID As String

sYear = Trim$(txtYear.Text)
sOrg_ID = Trim$(MskAddressOwner(0).tag)

If Not Chk_Org(mblnAllOrg) Then
   Call MsgBox("หน่วยงานนี้ไม่สามารถประมวลผลซ่อมปรับปรุงสภาพได้", vbInformation, MSG_TITLE_INFORMATION)
   GoTo BEFORE_EXIT
End If
      
If MsgBox("ต้องการประมวลผลซ่อมปรับปรุงสภาพหรือไม่", vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   If Not ConfirmUpdate_ToDB(sYear, sOrg_ID) Then GoTo BEFORE_EXIT
   mLock.UnlockUI
   Call CmdSerach_Click
   
'   Call ShowPopUp(mblnAllOrg)

'   frmEMSS504s.Show vbModal
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdRunResult_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function Chk_Org(ByRef blnAllOrg As Boolean) As Boolean
On Error GoTo ErrHandle

Chk_Org = False

If gUser.Org_Center = gOrgCenter.Org_Center_Y_Code Then   '     ให้ค้นหาได้ทุกหน่วยงาน
   If gUser.Org_Level = gOrgLevel.Region And gUser.ORG_TASK = gOrgTask.Support Then       'R  And S
      blnAllOrg = True
      Chk_Org = True
      GoTo BEFORE_EXIT
   Else
      GoTo BEFORE_EXIT
   End If
End If

If gUser.Org_Level = gOrgLevel.Region Then  'R
   If gUser.ORG_TASK <> gOrgTask.Maintenance Then  'M
      Chk_Org = False
      GoTo BEFORE_EXIT
   Else
      blnAllOrg = False
      Chk_Org = True
      GoTo BEFORE_EXIT
   End If
End If

If gUser.Org_Level = gOrgLevel.Province Then    ' "P"
   If gUser.ORG_TASK <> gOrgTask.Constract Then     ' "C"
      Chk_Org = False
      GoTo BEFORE_EXIT
   Else
      blnAllOrg = False
      Chk_Org = True
      GoTo BEFORE_EXIT
   End If
End If


BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Chk_Org")
   err.Raise gErrhandler.LastErrNo, "Chk_Org", gErrhandler.LastErrMsg
End Function

Private Sub ShowPopUp(ByVal mblnAllOrg As Boolean)
On Error GoTo ErrHandle
Dim frm As frmEMSS504s
Dim sOrg_ID As String
Dim sOrg_Code As String
Dim sOrg_name As String
Dim sOrg_Center As String
Dim sYear As String
Dim sMajor_ID As String
Dim mFlagYearly As String
Dim Errcode As Long
Set frm = New frmEMSS504s
frm.gAllOrg = mblnAllOrg
frm.gOrg_Code = gUser.Org_Code & "-" & gUser.Org_SubCode
frm.gOrg_Name = gUser.ORG_NAME
frm.gCase = gConstCaseE5_EMSS504
Load frm
frm.show vbModal
If frm.gConfirm Then
   sOrg_ID = frm.gOrg_ID
   sOrg_Code = frm.gOrg_Code
   sOrg_name = frm.gOrg_Name
   sOrg_Center = frm.gOrg_Center
   sYear = frm.gYear
   Unload frm
   If Not ConfirmUpdate_ToDB(sYear, sOrg_ID) Then GoTo BEFORE_EXIT
   mLock.UnlockUI
   Call CmdSerach_Click
Else
   Unload frm
End If

BEFORE_EXIT:
   If Not frm Is Nothing Then Set frm = Nothing
   Exit Sub
ErrHandle:
   If Not frm Is Nothing Then Set frm = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUp")
   err.Raise gErrhandler.LastErrNo, "ShowPopUp", gErrhandler.LastErrMsg
End Sub

Private Function LoadData_Plan(ByRef Errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String, sGetValue As String
Dim sFlag As String, sMskDate As String
Dim in_BUDGET_YEAR As String, in_ORG_ID As String
Dim blnFlagOverLimitRows As Boolean
Dim i As Long
Dim mServiceName As String
LoadData_Plan = False
mCArray_Plan.Clear
mCArray_Plan_D.Clear
If Not mClsPlan_D Is Nothing Then Set mClsPlan_D = Nothing
Set mClsPlan_D = New clsActualPlan


in_BUDGET_YEAR = Trim$(txtYear.Text)
in_ORG_ID = Trim$(MskAddressOwner(0).tag)

pSASD = gSASc.SASDAlloc
If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", in_BUDGET_YEAR) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_ID", in_ORG_ID) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", "1") Then GoTo BEFORE_EXIT

If Not modUtil.CallService(gSASc, "E5_GetPlanActualRep", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

If Not SASDShow_Return_Get(gSASc, rcode) Then GoTo BEFORE_EXIT

Call GetData_Array(gSASc, rcode)

mCGridEx_Plan.Rebind

LoadData_Plan = True


BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData_Plan")
   err.Raise gErrhandler.LastErrNo, "LoadData_Plan", gErrhandler.LastErrMsg
End Function

Private Sub GetData_Array(ByRef mSASc As SASc5CLI.SASc_5, ByVal rcode As Long)
On Error GoTo ErrHandle
Dim sGetValue As String
Dim sData As String
Dim i As Long, RowCount As Long
Dim pData() As String
Dim blnEOF As Boolean

Dim lng_EST_REPAIR_EXPENSE_P As Double
Dim lng_EST_PART_EXPENSE_P As Double
Dim lng_EST_REPAIR_EXPENSE_A As Double
Dim lng_EST_PART_EXPENSE_A As Double
Dim lng_PERCENT As Double

Dim out_MAJOR_ID As String, out_FLAG_YEARLY As String
Dim out_ORG_ID_REPAIR As String, out_ORG_CODE_SCODE_REPAIR As String
Dim out_EQ_ORDER As String, out_DOH_ID As String
Dim out_doh_no As String, out_DOH_NAME As String
Dim out_EQ_MAKE_NAME As String, out_EQ_MODEL_NAME As String
Dim out_OWNER_ORG_ID As String, out_owner_org_code_scode As String
Dim out_METER As String, out_EXCEED As String, out_STANDARD As String
Dim out_FLAG_OWNER_REPAIR As String, out_PLAN_ACTUAL As String
Dim out_MONTH10 As String, out_MONTH11 As String
Dim out_MONTH12 As String, out_MONTH1 As String
Dim out_MONTH2 As String, out_MONTH3 As String
Dim out_MONTH4 As String, out_MONTH5 As String
Dim out_MONTH6 As String, out_MONTH7 As String
Dim out_MONTH8 As String, out_MONTH9 As String
Dim out_EFFORT As String, out_EST_REPAIR_EXPENSE As String
Dim out_EST_PART_EXPENSE As String

Dim lng_MAJOR_ID As Long, lng_FLAG_YEARLY As Long
Dim lng_ORG_ID_REPAIR As Long, lng_ORG_CODE_SCODE_REPAIR As Long
Dim lng_EQ_ORDER As Long, lng_DOH_ID As Long
Dim lng_doh_no As Long, lng_DOH_NAME As Long
Dim lng_EQ_MAKE_NAME As Long, lng_EQ_MODEL_NAME As Long
Dim lng_OWNER_ORG_ID As Long, lng_owner_org_code_scode As Long
Dim lng_METER As Long, lng_EXCEED As Long, lng_STANDARD As Long
Dim lng_FLAG_OWNER_REPAIR As Long, lng_PLAN_ACTUAL As Long
Dim lng_MONTH10 As Long, lng_MONTH11 As Long
Dim lng_MONTH12 As Long, lng_MONTH1 As Long
Dim lng_MONTH2 As Long, lng_MONTH3 As Long
Dim lng_MONTH4 As Long, lng_MONTH5 As Long
Dim lng_MONTH6 As Long, lng_MONTH7 As Long
Dim lng_MONTH8 As Long, lng_MONTH9 As Long
Dim lng_EFFORT As Long, lng_EST_REPAIR_EXPENSE As Long
Dim lng_EST_PART_EXPENSE As Long

'################ รายละเอียดระบบ ##################
Dim out_MAJOR_ID_D As String
Dim out_PLAN_ACTUAL_D As String
Dim out_DOH_NO_D As String
Dim out_EQ_SYSTEM_CODE_D As String

Dim REPORT_NAME As String
Dim REPORT_POS As String
Dim REPORT_DATE As String
Dim PS_NAME As String
Dim PS_POS As String
Dim PS_Date As String

Dim lng_MAJOR_ID_D As Long
Dim lng_PLAN_ACTUAL_D As Long
Dim lng_DOH_NO_D As Long
Dim lng_EQ_SYSTEM_CODE_D As Long

sData = mSASc.SASDGetValue(rcode, ROW_COUNT)
RowCount = val(sData)
ReDim pData(CONST_COL_COUNT - 1) As String

lng_MAJOR_ID = 1: lng_FLAG_YEARLY = 1
lng_ORG_ID_REPAIR = 1: lng_ORG_CODE_SCODE_REPAIR = 1
lng_EQ_ORDER = 1: lng_DOH_ID = 1
lng_doh_no = 1: lng_DOH_NAME = 1
lng_EQ_MAKE_NAME = 1: lng_EQ_MODEL_NAME = 1
lng_OWNER_ORG_ID = 1: lng_owner_org_code_scode = 1
lng_METER = 1: lng_EXCEED = 1: lng_STANDARD = 1
lng_FLAG_OWNER_REPAIR = 1: lng_PLAN_ACTUAL = 1
lng_MONTH10 = 1: lng_MONTH11 = 1
lng_MONTH12 = 1: lng_MONTH1 = 1
lng_MONTH2 = 1: lng_MONTH3 = 1
lng_MONTH4 = 1: lng_MONTH5 = 1
lng_MONTH6 = 1: lng_MONTH7 = 1
lng_MONTH8 = 1: lng_MONTH9 = 1
lng_EFFORT = 1: lng_EST_REPAIR_EXPENSE = 1
lng_EST_PART_EXPENSE = 1

out_MAJOR_ID = SASDGetValue(mSASc, rcode, "MAJOR_ID")
out_FLAG_YEARLY = SASDGetValue(mSASc, rcode, "FLAG_YEARLY")
out_ORG_ID_REPAIR = SASDGetValue(mSASc, rcode, "ORG_ID_REPAIR")
out_ORG_CODE_SCODE_REPAIR = SASDGetValue(mSASc, rcode, "ORG_CODE_SCODE_REPAIR")
out_EQ_ORDER = SASDGetValue(mSASc, rcode, "EQ_ORDER")
out_DOH_ID = SASDGetValue(mSASc, rcode, "DOH_ID")
out_doh_no = SASDGetValue(mSASc, rcode, "DOH_NO")
out_DOH_NAME = SASDGetValue(mSASc, rcode, "DOH_NAME")
out_EQ_MAKE_NAME = SASDGetValue(mSASc, rcode, "EQ_MAKE_NAME")
out_EQ_MODEL_NAME = SASDGetValue(mSASc, rcode, "EQ_MODEL_NAME")
out_OWNER_ORG_ID = SASDGetValue(mSASc, rcode, "OWNER_ORG_ID")
out_owner_org_code_scode = SASDGetValue(mSASc, rcode, "OWNER_ORG_CODE_SCODE")
out_METER = SASDGetValue(mSASc, rcode, "METER")
out_EXCEED = SASDGetValue(mSASc, rcode, "EXCEED")
out_STANDARD = SASDGetValue(mSASc, rcode, "ECO_LIFE_DOH")
out_FLAG_OWNER_REPAIR = SASDGetValue(mSASc, rcode, "FLAG_OWNER_REPAIR")
out_PLAN_ACTUAL = SASDGetValue(mSASc, rcode, "PLAN_ACTUAL")
out_MONTH10 = SASDGetValue(mSASc, rcode, "MONTH10")
out_MONTH11 = SASDGetValue(mSASc, rcode, "MONTH11")
out_MONTH12 = SASDGetValue(mSASc, rcode, "MONTH12")
out_MONTH1 = SASDGetValue(mSASc, rcode, "MONTH1")
out_MONTH2 = SASDGetValue(mSASc, rcode, "MONTH2")
out_MONTH3 = SASDGetValue(mSASc, rcode, "MONTH3")
out_MONTH4 = SASDGetValue(mSASc, rcode, "MONTH4")
out_MONTH5 = SASDGetValue(mSASc, rcode, "MONTH5")
out_MONTH6 = SASDGetValue(mSASc, rcode, "MONTH6")
out_MONTH7 = SASDGetValue(mSASc, rcode, "MONTH7")
out_MONTH8 = SASDGetValue(mSASc, rcode, "MONTH8")
out_MONTH9 = SASDGetValue(mSASc, rcode, "MONTH9")
out_EFFORT = SASDGetValue(mSASc, rcode, "EFFORT")
out_EST_REPAIR_EXPENSE = SASDGetValue(mSASc, rcode, "EST_REPAIR_EXPENSE")
out_EST_PART_EXPENSE = SASDGetValue(mSASc, rcode, "EST_PART_EXPENSE")

 REPORT_NAME = SASDGetValue(mSASc, rcode, "REPORT_NAME")
 REPORT_POS = SASDGetValue(mSASc, rcode, "REPORT_POS")
 REPORT_DATE = SASDGetValue(mSASc, rcode, "REPORT_DATE")
 If REPORT_DATE <> "" Then
   REPORT_DATE = ThaiDate(REPORT_DATE)
   mskDate(0).Text = REPORT_DATE
 End If
 PS_NAME = SASDGetValue(mSASc, rcode, "PS_NAME")
 PS_POS = SASDGetValue(mSASc, rcode, "PS_POS")
 PS_Date = SASDGetValue(mSASc, rcode, "PS_DATE")
 
 cboSign.Text = REPORT_NAME
 txtSignPos.Text = REPORT_POS
 cboPS.Text = PS_NAME
 txtPSPos.Text = PS_POS
 
 If PS_Date <> "" Then
   PS_Date = ThaiDate(PS_Date)
   mskDate(1).Text = PS_Date
 End If
For i = 0 To RowCount - 1
   
   pData(CONST_OWNER_ORG_CODE_SCODE) = Format_OrgAddress(GetParam(out_owner_org_code_scode, lng_owner_org_code_scode, blnEOF), True)
   pData(CONST_OWNER_ORG_ID) = GetParam(out_OWNER_ORG_ID, lng_OWNER_ORG_ID, blnEOF)
   
   pData(CONST_ORG_ID_REPAIR) = GetParam(out_ORG_ID_REPAIR, lng_ORG_ID_REPAIR, blnEOF)
   pData(CONST_ORG_CODE_SCODE_REPAIR) = Format_OrgAddress(GetParam(out_ORG_CODE_SCODE_REPAIR, lng_ORG_CODE_SCODE_REPAIR, blnEOF), True)
   
   pData(CONST_FLAG_OWNER_REPAIR) = GetParam(out_FLAG_OWNER_REPAIR, lng_FLAG_OWNER_REPAIR, blnEOF)
   If Trim$(pData(CONST_FLAG_OWNER_REPAIR)) = FLAG_Y Then   ' สังกัดตัวเองซ่อม
      pData(CONST_ORG_CODE_SCODE_REPAIR) = pData(CONST_OWNER_ORG_CODE_SCODE)
   End If
   
   pData(CONST_EQ_ORDER) = GetParam(out_EQ_ORDER, lng_EQ_ORDER, blnEOF)
   pData(CONST_DOH_NO) = Format_Machine(GetParam(out_doh_no, lng_doh_no, blnEOF), True)
   pData(CONST_DOH_NAME) = GetParam(out_DOH_NAME, lng_DOH_NAME, blnEOF)
   sGetValue = GetParam(out_EQ_MAKE_NAME, lng_EQ_MAKE_NAME, blnEOF)
   pData(CONST_EQ_MAKE_NAME_MODEL_NAME) = sGetValue & "/" & GetParam(out_EQ_MODEL_NAME, lng_EQ_MODEL_NAME, blnEOF)
   
   pData(CONST_METER) = Format_Meter(GetParam(out_METER, lng_METER, blnEOF))
   pData(CONST_EXCEED) = Format_Number(GetParam(out_EXCEED, lng_EXCEED, blnEOF), 0, False)
   pData(CONST_STANDARD) = Format_Number(GetParam(out_STANDARD, lng_STANDARD, blnEOF), 0, False)
'   pData(CONST_STANDARD) = SASDGetValue_Array(mSASc, rcode, "ECO_LIFE_DOH", i)
   If val(Trim$(pData(CONST_EXCEED))) > 0 Then
      pData(CONST_EXCEED_NAME) = gConstFLAG_EXCEED_Y
   Else
      pData(CONST_EXCEED_NAME) = gConstFLAG_EXCEED_N
   End If
   
   pData(CONST_PLAN_ACTUAL) = GetParam(out_PLAN_ACTUAL, lng_PLAN_ACTUAL, blnEOF)
   If Trim$(pData(CONST_PLAN_ACTUAL)) = gConstFLAG_PLAN Then
       pData(CONST_PLAN_ACTUAL_NAME) = gConstFLAG_PLAN_NAME
   ElseIf Trim$(pData(CONST_PLAN_ACTUAL)) = gConstFLAG_ACTUAL Then
       pData(CONST_PLAN_ACTUAL_NAME) = gConstFLAG_ACTUAL_NAME
   Else
      pData(CONST_PLAN_ACTUAL_NAME) = ""
   End If
   
   sGetValue = GetParam(out_MONTH10, lng_MONTH10, blnEOF)
   If Trim$(sGetValue) = FLAG_Y Then
      pData(CONST_MONTH10) = gConstREPAIR_VALUE
   Else
      pData(CONST_MONTH10) = ""
   End If
   
   sGetValue = GetParam(out_MONTH11, lng_MONTH11, blnEOF)
   If Trim$(sGetValue) = FLAG_Y Then
      pData(CONST_MONTH11) = gConstREPAIR_VALUE
   Else
      pData(CONST_MONTH11) = ""
   End If
   
   sGetValue = GetParam(out_MONTH12, lng_MONTH12, blnEOF)
   If Trim$(sGetValue) = FLAG_Y Then
      pData(CONST_MONTH12) = gConstREPAIR_VALUE
   Else
      pData(CONST_MONTH12) = ""
   End If
   
   sGetValue = GetParam(out_MONTH1, lng_MONTH1, blnEOF)
   If Trim$(sGetValue) = FLAG_Y Then
      pData(CONST_MONTH1) = gConstREPAIR_VALUE
   Else
      pData(CONST_MONTH1) = ""
   End If
   
   sGetValue = GetParam(out_MONTH2, lng_MONTH2, blnEOF)
   If Trim$(sGetValue) = FLAG_Y Then
      pData(CONST_MONTH2) = gConstREPAIR_VALUE
   Else
      pData(CONST_MONTH2) = ""
   End If
   
   sGetValue = GetParam(out_MONTH3, lng_MONTH3, blnEOF)
   If Trim$(sGetValue) = FLAG_Y Then
      pData(CONST_MONTH3) = gConstREPAIR_VALUE
   Else
      pData(CONST_MONTH3) = ""
   End If
   
   sGetValue = GetParam(out_MONTH4, lng_MONTH4, blnEOF)
   If Trim$(sGetValue) = FLAG_Y Then
      pData(CONST_MONTH4) = gConstREPAIR_VALUE
   Else
      pData(CONST_MONTH4) = ""
   End If
   
   sGetValue = GetParam(out_MONTH5, lng_MONTH5, blnEOF)
   If Trim$(sGetValue) = FLAG_Y Then
      pData(CONST_MONTH5) = gConstREPAIR_VALUE
   Else
      pData(CONST_MONTH5) = ""
   End If
   
   sGetValue = GetParam(out_MONTH6, lng_MONTH6, blnEOF)
   If Trim$(sGetValue) = FLAG_Y Then
      pData(CONST_MONTH6) = gConstREPAIR_VALUE
   Else
      pData(CONST_MONTH6) = ""
   End If
   
   sGetValue = GetParam(out_MONTH7, lng_MONTH7, blnEOF)
   If Trim$(sGetValue) = FLAG_Y Then
      pData(CONST_MONTH7) = gConstREPAIR_VALUE
   Else
      pData(CONST_MONTH7) = ""
   End If
   
   sGetValue = GetParam(out_MONTH8, lng_MONTH8, blnEOF)
   If Trim$(sGetValue) = FLAG_Y Then
      pData(CONST_MONTH8) = gConstREPAIR_VALUE
   Else
      pData(CONST_MONTH8) = ""
   End If
   
   sGetValue = GetParam(out_MONTH9, lng_MONTH9, blnEOF)
   If Trim$(sGetValue) = FLAG_Y Then
      pData(CONST_MONTH9) = gConstREPAIR_VALUE
   Else
      pData(CONST_MONTH9) = ""
   End If
   
   pData(CONST_EFFORT) = Format_Number(GetParam(out_EFFORT, lng_EFFORT, blnEOF), 0, True)
   
   pData(CONST_EST_REPAIR_EXPENSE) = Format_Number(GetParam(out_EST_REPAIR_EXPENSE, lng_EST_REPAIR_EXPENSE, blnEOF), 2, True)
   pData(CONST_EST_PART_EXPENSE) = Format_Number(GetParam(out_EST_PART_EXPENSE, lng_EST_PART_EXPENSE, blnEOF), 2, True)
   pData(CONST_TOTAL) = val(Format_Number(pData(CONST_EST_REPAIR_EXPENSE), 2, False)) + val(Format_Number(pData(CONST_EST_PART_EXPENSE), 2, False))
   pData(CONST_TOTAL) = Format_Number(pData(CONST_TOTAL), 2, True)
   pData(CONST_DOH_ID) = GetParam(out_DOH_ID, lng_DOH_ID, blnEOF)
   pData(CONST_MAJOR_ID) = GetParam(out_MAJOR_ID, lng_MAJOR_ID, blnEOF)


   If pData(CONST_PLAN_ACTUAL_NAME) <> "" Then
      If Trim$(pData(CONST_PLAN_ACTUAL)) = gConstFLAG_PLAN Then
         lng_EST_REPAIR_EXPENSE_P = val(Replace(pData(CONST_EST_REPAIR_EXPENSE), ",", ""))
         lng_EST_PART_EXPENSE_P = val(Replace(pData(CONST_EST_PART_EXPENSE), ",", ""))
      ElseIf Trim$(pData(CONST_PLAN_ACTUAL)) = gConstFLAG_ACTUAL Then
         lng_EST_REPAIR_EXPENSE_A = val(Replace(pData(CONST_EST_REPAIR_EXPENSE), ",", ""))
         lng_EST_PART_EXPENSE_A = val(Replace(pData(CONST_EST_PART_EXPENSE), ",", ""))
         
         If (lng_EST_REPAIR_EXPENSE_P + lng_EST_PART_EXPENSE_P) > 0 Then
            lng_PERCENT = ((lng_EST_REPAIR_EXPENSE_A + lng_EST_PART_EXPENSE_A) * 100) / (lng_EST_REPAIR_EXPENSE_P + lng_EST_PART_EXPENSE_P)
         End If
         pData(CONST_PERCENT) = Format_Number(Format_Number(Trim(lng_PERCENT & ""), 2, False))
         
         lng_EST_REPAIR_EXPENSE_P = 0
         lng_EST_PART_EXPENSE_P = 0
         lng_EST_REPAIR_EXPENSE_A = 0
         lng_EST_PART_EXPENSE_A = 0
         lng_PERCENT = 0
      Else
         lng_EST_REPAIR_EXPENSE_P = 0
         lng_EST_PART_EXPENSE_P = 0
         lng_EST_REPAIR_EXPENSE_A = 0
         lng_EST_PART_EXPENSE_A = 0
         lng_PERCENT = 0
      End If
   Else
      lng_EST_REPAIR_EXPENSE_P = 0
      lng_EST_PART_EXPENSE_P = 0
      lng_EST_REPAIR_EXPENSE_A = 0
      lng_EST_PART_EXPENSE_A = 0
      lng_PERCENT = 0
   End If
'
'   If Trim$(pData(CONST_PLAN_ACTUAL)) = gConstFLAG_PLAN Then
'       pData(CONST_PLAN_ACTUAL_NAME) = gConstFLAG_PLAN_NAME
'   ElseIf Trim$(pData(CONST_PLAN_ACTUAL)) = gConstFLAG_ACTUAL Then
'       pData(CONST_PLAN_ACTUAL_NAME) = gConstFLAG_ACTUAL_NAME
'   Else
'      pData(CONST_PLAN_ACTUAL_NAME) = ""
'   End If
   
'   Dim sDOH_NO As String
'Dim sTempDOH_NO As String
'Dim lng_EST_REPAIR_EXPENSE_P As Double
'Dim lng_EST_PART_EXPENSE_P As Double
'Dim lng_EST_REPAIR_EXPENSE_A As Double
'Dim lng_EST_PART_EXPENSE_A As Double
'Dim lng_PERCENT As Double

   mCArray_Plan.Add pData
Next

sData = mSASc.SASDGetValue(rcode, "ROW_COUNT_D")
RowCount = val(sData)
ReDim pData(CONST_COL_COUNT_D - 1) As String

out_MAJOR_ID_D = SASDGetValue(mSASc, rcode, "MAJOR_ID_D")
out_PLAN_ACTUAL_D = SASDGetValue(mSASc, rcode, "PLAN_ACTUAL_D")
out_DOH_NO_D = SASDGetValue(mSASc, rcode, "DOH_NO_D")
out_EQ_SYSTEM_CODE_D = SASDGetValue(mSASc, rcode, "EQ_SYSTEM_CODE_D")

lng_EQ_SYSTEM_CODE_D = 1: lng_PLAN_ACTUAL_D = 1
lng_DOH_NO_D = 1: lng_MAJOR_ID_D = 1

For i = 0 To RowCount - 1

   pData(CONST_EQ_SYSTEM_CODE_D) = GetParam(out_EQ_SYSTEM_CODE_D, lng_EQ_SYSTEM_CODE_D, blnEOF)
   pData(CONST_PLAN_ACTUAL_D) = GetParam(out_PLAN_ACTUAL_D, lng_PLAN_ACTUAL_D, blnEOF)
   pData(CONST_DOH_NO_D) = GetParam(out_DOH_NO_D, lng_DOH_NO_D, blnEOF)
   pData(CONST_MAJOR_ID_D) = GetParam(out_MAJOR_ID_D, lng_MAJOR_ID_D, blnEOF)
   pData(CONST_DOH_NO_D) = pData(CONST_DOH_NO_D)
   If Trim$(pData(CONST_PLAN_ACTUAL_D)) = gConstFLAG_ACTUAL Then
      pData(CONST_ACTUAL_NAME_D) = gConstREPAIR_VALUE
      pData(CONST_PLAN_NAME_D) = ""
   ElseIf Trim$(pData(CONST_PLAN_ACTUAL_D)) = gConstFLAG_PLAN Then
      pData(CONST_PLAN_NAME_D) = gConstREPAIR_VALUE
      pData(CONST_ACTUAL_NAME_D) = ""
   Else
      pData(CONST_PLAN_NAME_D) = ""
      pData(CONST_ACTUAL_NAME_D) = ""
   End If
   
   mClsPlan_D.AddData pData

Next
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetData_Array")
   err.Raise gErrhandler.LastErrNo, "GetData_Array", gErrhandler.LastErrMsg
End Sub


Private Function GetOrg_ID(mskAd As MaskEdBox, ByVal pCaption As String, txtDesc As SmartTextBox) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pData(10) As String
Dim mServiceName As String
Dim sOrg_Code As String, sOrgSubCode As String
GetOrg_ID = False

Call SplitOrg_Code(mskAd.Text, sOrg_Code, sOrgSubCode)
pSASD = gSASc.SASDAlloc
If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_INT_TYPE", "I") Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_CODE", sOrg_Code) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_SUBCODE", sOrgSubCode) Then GoTo BEFORE_EXIT


mServiceName = "E1_GetOrg"
If Not CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

sData = gSASc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DATA_NOT_FOUND Then
   txtDesc.Text = ""
   Call GetResMsg(0, GetMsg(No_Data_Found, pCaption), , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

pData(0) = SASDGetValue(gSASc, rcode, "ORG_ID")
pData(1) = SASDGetValue(gSASc, rcode, "ORG_NAME")
pData(2) = SASDGetValue(gSASc, rcode, "ORG_CENTER")
pData(3) = SASDGetValue(gSASc, rcode, "ORG_TASK")
pData(4) = SASDGetValue(gSASc, rcode, "ORG_LEVEL")
pData(5) = SASDGetValue(gSASc, rcode, "PRV_ID")
'แก้ไขเกี่ยวกับ ADDRESS แต่ไม่ต้องการให้ index เลื่อน
'pData(6) = SASDGetValue(gSASc, rcode, "ADDR1")
'pData(7) = SASDGetValue(gSASc, rcode, "ADDR2")
pData(6) = ""
pData(7) = ""
pData(8) = SASDGetValue(gSASc, rcode, "ORG_PORTION")
pData(9) = SASDGetValue(gSASc, rcode, "STATUS")
pData(10) = SASDGetValue(gSASc, rcode, "ORG_ID_PARENT")

mskAd.Text = sOrg_Code & "-" & sOrgSubCode
mskAd.tag = Trim$(pData(0))
txtDesc.Text = pData(1)

GetOrg_ID = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetOrg_ID")
   err.Raise gErrhandler.LastErrNo, "GetOrg_ID", gErrhandler.LastErrMsg
End Function

Private Sub SplitOrg_Code(ByVal pData As String, ByRef sOrgCode As String, ByRef sOrgSubCode As String)
On Error GoTo ErrHandle
Dim i As Integer

sOrgCode = mID$(pData, 1, 3)
sOrgSubCode = mID$(pData, 5, 2)

sOrgCode = Replace(sOrgCode, "_", "0")
sOrgSubCode = Replace(sOrgSubCode, "_", "0")

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SplitOrg_Code")
   err.Raise gErrhandler.LastErrNo, "SplitOrg_Code", gErrhandler.LastErrMsg
End Sub

Private Function ConfirmUpdate_ToDB(ByVal sYear As String, ByVal sOrg_ID As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim i As Long, lngCount As Long
Dim sData As String, sMsg As String
Dim sThaiDetail As String
Dim mServiceName As String
Dim cls As clsValidateCboOfficer
Set cls = New clsValidateCboOfficer

ConfirmUpdate_ToDB = False
sMsg = "ไม่สามารถประมวลผลซ่อมปรับปรุงสภาพได้"

If Not Validate_Date(mskDate(0).Text, False, , "วนที่ผู้ทำรายงาน", , False) Then
   mLock.UnlockUI
   stbSelect.Selected(1) = True
   If mskDate(0).Enabled Then mskDate(0).SetFocus
   GoTo BEFORE_EXIT
End If

If Not Validate_Date(mskDate(1).Text, False, , "วันที่PS", , False) Then
   mLock.UnlockUI
   stbSelect.Selected(1) = True
   If mskDate(1).Enabled Then mskDate(1).SetFocus
   GoTo BEFORE_EXIT
End If

Call cls.AddCombo(cboSign)
Call cls.AddCombo(cboPS)
If Not cls.Validate Then
   mLock.UnlockUI
   stbSelect.Selected(1) = True
   ConfirmUpdate_ToDB = False
   GoTo BEFORE_EXIT
End If

pSASD = gSASc.SASDAlloc
If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", "1") Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", sYear) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_ID", sOrg_ID) Then GoTo BEFORE_EXIT

If Not SASDAddVar(gSASc, pSASD, "RES_REPORT_NAME", cboSign.Text) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "RES_REPORT_POS", txtSignPos.Text) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "RES_REPORT_DATE", DateDMY2YMD(mskDate(0).Text)) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "RES_PS_NAME", cboPS.Text) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "RES_PS_POS", txtPSPos.Text) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "RES_PS_DATE", DateDMY2YMD(mskDate(1).Text)) Then GoTo BEFORE_EXIT

mServiceName = "E5_UpdActualPlan"
If Not CallService(gSASc, mServiceName, pSASD, rcode) Then
   GoTo BEFORE_EXIT
End If
   
If rcode <= 0 Then
   Call GetResMsg(0, sMsg, mServiceName & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSASc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DATA_NOT_FOUND Then
   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
   sMsg = sMsg & "เนื่องจาก" & vbNewLine & "ไม่พบข้อมูลเครื่องจักรกล"
   ConfirmUpdate_ToDB = True
   'Call GetResMsg(0, sMsg, sData, vbInformation, MSG_TITLE_INFORMATION)
   GoTo BEFORE_EXIT
   
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sThaiDetail = gSASc.SASDGetValue(rcode, RET_MSG_TH)
   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(0, sMsg, sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

ConfirmUpdate_ToDB = True


BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "ConfirmUpdate_ToDB")
   err.Raise gErrhandler.LastErrNo, "ConfirmUpdate_ToDB", gErrhandler.LastErrMsg
End Function


Private Function bSetUI(enScrMode As Enum_ScrMode) As Boolean
On Error GoTo ErrHandle
Dim UI As control

For Each UI In Controls
   If TypeOf UI Is SmartTextBox Then
      UI.Text = ""
      UI.tag = ""
   ElseIf TypeOf UI Is MaskEdBox Then
      If UI.name = "MskAddressOwner" Or UI.name = "MskAddressRepair" Then
         UI.Text = gConstOrgAddressFormat
      End If
   ElseIf TypeOf UI Is CommandButton Then
      If UI.name = cmdRunResult.name Then
         UI.Enabled = False
      ElseIf UI.name = cmdPrint.name Then
         UI.Visible = False
         UI.Enabled = False
      ElseIf UI.name = cmdCalen(0).name Or UI.name = cmdCalen(1).name Then
         UI.Enabled = False
      End If
   ElseIf TypeOf UI Is ComboSelect Then
      UI.Locked = True
      UI.Enabled = False
   End If
Next

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "bSetUI")
   err.Raise gErrhandler.LastErrNo, "bSetUI", gErrhandler.LastErrMsg
End Function


Private Sub CmdSerach_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim Errcode As Long
Dim sMajor_ID As String

If Not Validate_Data Then GoTo BEFORE_EXIT
If Not LoadData_Plan(Errcode) Then GoTo BEFORE_EXIT
Call Chk_Enable_Master(Errcode)
If grdEX_Plan.ItemCount > 0 Then grdEX_Plan.row = 1
Call FillData
If Errcode <> ERR_CODE_NO_DATA Then
   mLock.UnlockUI
   stbSelect.Selected(0) = True
   If grdEX_Plan.Enabled Then grdEX_Plan.SetFocus
Else
   mLock.UnlockUI
   If txtYear.Enabled Then txtYear.SetFocus
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSerach_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub FillData()
On Error GoTo ErrHandle
Dim sDoh_No As String
Dim sActualPlan As String

sDoh_No = Format_Machine(Trim$(mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_DOH_NO)), False)
Call Make_Action_Plan_D(sDoh_No)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillData")
   err.Raise gErrhandler.LastErrNo, "FillData", gErrhandler.LastErrMsg
End Sub

Private Function Validate_Data() As Boolean
On Error GoTo ErrHandle
Dim sOrgCode As String, sOrgSubCode As String
Dim Index As Long
Dim sMsg As String
Validate_Data = False

If Not Validate_Year(txtYear, True) Then
   mLock.UnlockUI
   If txtYear.Enabled Then txtYear.SetFocus
   GoTo BEFORE_EXIT
End If

Index = 0
If Index = 0 Then sMsg = "หน่วยงาน"

If MskAddressOwner(Index).Text <> gConstOrgAddressFormat Then
   Call SplitOrg_Code(MskAddressOwner(Index).Text, sOrgCode, sOrgSubCode)
   MskAddressOwner(Index).Text = sOrgCode & "-" & sOrgSubCode
End If

If Not Validate_MskOrgAddress(MskAddressOwner(Index), True, sMsg) Then
   mLock.UnlockUI
   If MskAddressOwner(Index).Enabled Then MskAddressOwner(Index).SetFocus
   GoTo BEFORE_EXIT
Else
   If Not GetOrg_ID(MskAddressOwner(Index), sMsg, txtDescOwner(Index)) Then
      mLock.UnlockUI
      If MskAddressOwner(Index).Enabled Then MskAddressOwner(Index).SetFocus
      GoTo BEFORE_EXIT
   End If
End If
   
   
   
''############################## หน่วยงานสังกัด ########################################
'
'Index = 0   ' จาก
'If Index = 0 Then sMsg = "หน่วยงานสังกัดจาก" Else sMsg = "หน่วยงานสังกัดถึง"
'
'If MskAddressOwner(Index).Text <> gConstOrgAddressFormat Then
'   Call SplitOrg_Code(MskAddressOwner(Index).Text, sOrgCode, sOrgSubCode)
'   MskAddressOwner(Index).Text = sOrgCode & "-" & sOrgSubCode
'End If
'
'If Not Validate_MskOrgAddress(MskAddressOwner(Index), True, sMsg) Then
'   mLock.UnlockUI
'   If MskAddressOwner(Index).Enabled Then MskAddressOwner(Index).SetFocus
'   GoTo BEFORE_EXIT
'Else
'   If Not GetOrg_ID(MskAddressOwner(Index), sMsg, txtDescOwner(Index)) Then
'      mLock.UnlockUI
'      If MskAddressOwner(Index).Enabled Then MskAddressOwner(Index).SetFocus
'      GoTo BEFORE_EXIT
'   End If
'End If
'
'Index = 1  'ถึง
'If Index = 0 Then sMsg = "หน่วยงานสังกัดจาก" Else sMsg = "หน่วยงานสังกัดถึง"
'
'If MskAddressOwner(Index).Text = gConstOrgAddressFormat Then
'   MskAddressOwner(Index).Text = MskAddressOwner(0).Text   ' set  หน่วยงาน จาก ให้ ถึง
'   txtDescOwner(Index).Text = txtDescOwner(0).Text
'   GoTo STEP_2
'End If
'
'Call SplitOrg_Code(MskAddressOwner(Index).Text, sOrgCode, sOrgSubCode)
'MskAddressOwner(Index).Text = sOrgCode & "-" & sOrgSubCode
'
'If Not Validate_MskOrgAddress(MskAddressOwner(Index), True, sMsg) Then
'   mLock.UnlockUI
'   If MskAddressOwner(Index).Enabled Then MskAddressOwner(Index).SetFocus
'   GoTo BEFORE_EXIT
'Else
'   If Not GetOrg_ID(MskAddressOwner(Index), sMsg, txtDescOwner(Index)) Then
'      mLock.UnlockUI
'      If MskAddressOwner(Index).Enabled Then MskAddressOwner(Index).SetFocus
'      GoTo BEFORE_EXIT
'   End If
'End If
'
'STEP_2:
'
'If val(Replace(Replace(MskAddressOwner(0).Text, "-", ""), "_", "")) > val(Replace(Replace(MskAddressOwner(1).Text, "-", ""), "_", "")) Then
'   Call GetResMsg(0, "ข้อมูลไม่ถูกต้องหน่วยงานสังกัด จาก มากกว่า ถึง", , vbExclamation, MSG_TITLE_EXCLAMATION)
'   mLock.UnlockUI
'   If MskAddressOwner(0).Enabled Then MskAddressOwner(0).SetFocus
'   GoTo BEFORE_EXIT
'End If
'
''############################## หน่วยงานซ่อม ########################################
'
'Index = 0  'จาก
'If Index = 0 Then sMsg = "หน่วยงานซ่อมจาก" Else sMsg = "หน่วยงานซ่อมถึง"
'
'If MskAddressRepair(Index).Text <> gConstOrgAddressFormat Then
'   Call SplitOrg_Code(MskAddressRepair(Index).Text, sOrgCode, sOrgSubCode)
'   MskAddressRepair(Index).Text = sOrgCode & "-" & sOrgSubCode
'End If
'
'If Not Validate_MskOrgAddress(MskAddressRepair(Index), True, sMsg) Then
'   mLock.UnlockUI
'   If MskAddressRepair(Index).Enabled Then MskAddressRepair(Index).SetFocus
'   GoTo BEFORE_EXIT
'Else
'   If Not GetOrg_ID(MskAddressRepair(Index), sMsg, txtDescRepair(Index)) Then
'      mLock.UnlockUI
'      If MskAddressRepair(Index).Enabled Then MskAddressRepair(Index).SetFocus
'      GoTo BEFORE_EXIT
'   End If
'End If
'
'
'Index = 1 'ถึง
'If Index = 0 Then sMsg = "หน่วยงานซ่อมจาก" Else sMsg = "หน่วยงานซ่อมถึง"
'
'If MskAddressRepair(Index).Text = gConstOrgAddressFormat Then
'   MskAddressRepair(Index).Text = MskAddressRepair(0).Text   ' set  หน่วยงาน จาก ให้ ถึง
'   txtDescRepair(Index).Text = txtDescRepair(0).Text
'   GoTo STEP_3
'End If
'
'Call SplitOrg_Code(MskAddressRepair(Index).Text, sOrgCode, sOrgSubCode)
'MskAddressRepair(Index).Text = sOrgCode & "-" & sOrgSubCode
'
'If Not Validate_MskOrgAddress(MskAddressRepair(Index), True, sMsg) Then
'   mLock.UnlockUI
'   If MskAddressRepair(Index).Enabled Then MskAddressRepair(Index).SetFocus
'   GoTo BEFORE_EXIT
'Else
'   If Not GetOrg_ID(MskAddressRepair(Index), sMsg, txtDescRepair(Index)) Then
'      mLock.UnlockUI
'      If MskAddressRepair(Index).Enabled Then MskAddressRepair(Index).SetFocus
'      GoTo BEFORE_EXIT
'   End If
'End If
'
'STEP_3:
'
'If val(Replace(Replace(MskAddressRepair(0).Text, "-", ""), "_", "")) > val(Replace(Replace(MskAddressRepair(1).Text, "-", ""), "_", "")) Then
'   Call GetResMsg(0, "ข้อมูลไม่ถูกต้องหน่วยงานซ่อมจาก มากกว่า ถึง", , vbExclamation, MSG_TITLE_EXCLAMATION)
'   mLock.UnlockUI
'   If MskAddressRepair(0).Enabled Then MskAddressRepair(0).SetFocus
'   GoTo BEFORE_EXIT
'End If

Validate_Data = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Data")
   err.Raise gErrhandler.LastErrNo, "Validate_Data", gErrhandler.LastErrMsg
End Function


Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = mScreenNo
   Call Refresh_Tab_Control(Me)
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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   Call stbSelect.UsrTabTerminate_EX
   If Not mClsPlan_D Is Nothing Then Set mClsPlan_D = Nothing
   If Not mCArray_Plan Is Nothing Then Set mCArray_Plan = Nothing
   If Not mCGridEx_Plan Is Nothing Then Set mCGridEx_Plan = Nothing
   If Not mCArray_Plan_D Is Nothing Then Set mCArray_Plan_D = Nothing
   If Not mCGridEx_Plan_D Is Nothing Then Set mCGridEx_Plan_D = Nothing
   If Not mLock Is Nothing Then Set mLock = Nothing
   If Not frmEMSS504 Is Nothing Then Set frmEMSS504 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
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

   mScreenNo = SCREEN_ID & "-" & gCurrBudgetEquipType
   Me.tag = mScreenNo
   cmdRunResult.tag = "EDIT"
   cmdSerach.tag = "SEARCH"
   cmdPrint.tag = "PRINT"
   cmdClear.tag = "SEARCH"
   Call InitForm_Style(Me, True, True, True)

   If Not mClsPlan_D Is Nothing Then Set mClsPlan_D = Nothing
   Set mClsPlan_D = New clsActualPlan
   Call InitGrid
   Call InitGridDetail
   Call bSetUI(Initial)
   Call Chk_Enable_Master(RET_DATA_NOT_FOUND)
   Call SET_UI
   
   stbSelect.AddMenu ("รายละเอียดผลการซ่อม")
   stbSelect.AddMenu ("ข้อมูลการลงนาม")
   stbSelect.ShowMenu
   stbSelect.Selected(0) = True
   
   If gCboOfficer Is Nothing Then GoTo BEFORE_EXIT
   cboSign.Clone = gCboOfficer
   cboPS.Clone = gCboOfficer
   cboSign.LockLevel = cbsOffice
   cboPS.LockLevel = cbsOffice
   
   fraGrid.BackColor = COLOR_TAB_PANEL
   fraSign.BackColor = COLOR_TAB_PANEL
   fraDSign.BackColor = COLOR_TAB_PANEL
   fraPS.BackColor = COLOR_TAB_PANEL
   
   fraCondition.Enabled = cBoolTag(cmdSerach.tag)
   
   If gUser.Org_Center <> "Y" Then
      MskAddressOwner(0).Enabled = False
      cmdFindOwner(0).Enabled = False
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

Private Sub SET_UI()
On Error GoTo ErrHandle
Dim mblnAllOrg As Boolean

'   If Not Chk_Org(mblnAllOrg) Then
'      mblnAllOrg = False
'   End If
   
'   If mblnAllOrg Then
      MskAddressOwner(0).Enabled = True
      cmdFindOwner(0).Enabled = True
      MskAddressOwner(0).Text = gUser.Org_Code & "-" & gUser.Org_SubCode
      MskAddressOwner(0).tag = gUser.ORG_ID
      txtDescOwner(0).Text = gUser.ORG_NAME
 '  Else
'      MskAddressOwner(0).Text = gUser.Org_Code & "-" & gUser.Org_SubCode
'      txtDescOwner(0).Text = gUser.Org_Name
'      MskAddressOwner(0).Enabled = False
'      cmdFindOwner(0).Enabled = False
'   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SET_UI")
   err.Raise gErrhandler.LastErrNo, "SET_UI", gErrhandler.LastErrMsg
End Sub

Private Sub Chk_Enable_Master(ByVal Errcode As Long)
On Error GoTo ErrHandle
   cboSign.Locked = False
   cboPS.Locked = False
If Errcode = ERR_CODE_NO_DATA Or Errcode = RET_DATA_NOT_FOUND Then
   cmdRunResult.Visible = False
   cmdRunResult.Enabled = False
   cmdPrint.Enabled = False
   cmdPrint.Visible = False
   cboSign.Enabled = False
   cboPS.Enabled = False
   txtSignPos.Enabled = False
   txtPSPos.Enabled = False
   mskDate(0).Enabled = False
   mskDate(1).Enabled = False
   cmdCalen(0).Enabled = False
   cmdCalen(1).Enabled = False
   cboSign.Locked = True
   cboPS.Locked = True
Else
   cmdRunResult.Visible = True
   cmdRunResult.Enabled = cBoolTag(cmdRunResult.tag)
   cmdPrint.Visible = True
   cmdPrint.Enabled = cBoolTag(cmdPrint.tag)
   cboSign.Enabled = True
   cboPS.Enabled = True
   txtSignPos.Enabled = True
   txtPSPos.Enabled = True
   mskDate(0).Enabled = True
   mskDate(1).Enabled = True
   cmdCalen(0).Enabled = True
   cmdCalen(1).Enabled = True
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Chk_Enable_Master")
   err.Raise gErrhandler.LastErrNo, "Chk_Enable_Master", gErrhandler.LastErrMsg
End Sub


Private Sub InitGrid()
On Error GoTo ErrHandle


Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Call Grid_Init_Default(grdEX_Plan, False, True, True)


Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditTextBox, "หมายเลขเครื่องจักรกล", 7, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditTextBox, "ชื่อเครื่องจักรกล", 8, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditTextBox, "ยี่ห้อ/รุ่น", 8, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สังกัด", 4, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เครื่องจักรกลผู้ซ่อม", 7, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "แผน/ผล", 4, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "มิเตอร์", 4, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เกินอายุ", 4, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ความสำคัญ", 0, jgexAlignCenter, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "10", 1, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "11", 1, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "12", 1, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "1", 1, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "2", 1, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "3", 1, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "4", 1, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "5", 1, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "6", 1, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "7", 1, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "8", 1, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "9", 1, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รวมประมาณราคาซ่อม", 6, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เวลาทำการ", 5, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าจ้างซ่อม", 6, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าอะไหล่", 6, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "DOH_ID", 0, jgexAlignCenter, jgexNoButton, , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "MAJOR_ID", 0, jgexAlignCenter, jgexNoButton, , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "FLAG_YEARLY", 0, jgexAlignCenter, jgexNoButton, , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "OWNER_ORG_ID", 0, jgexAlignCenter, jgexNoButton, , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "EXCEED", 0, jgexAlignCenter, jgexNoButton, , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "FLAG_OWNER_REPAIR", 0, jgexAlignCenter, jgexNoButton, , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ORG_ID_REPAIR", 0, jgexAlignCenter, jgexNoButton, , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PLAN_ACTUAL", 0, jgexAlignCenter, jgexNoButton, , False)

m_TotalWidth = 36


Call CrateGrid(grdEX_Plan, m_GXColumns, m_TotalWidth)

Set mCGridEx_Plan = New CGridEX
Set mCArray_Plan = New CGrdArray
Call mCArray_Plan.init(CONST_COL_COUNT)
Call mCGridEx_Plan.InitObject(grdEX_Plan, mCArray_Plan, , False)
mCGridEx_Plan.AutoSortColumn = False
mCGridEx_Plan.NotColumnResize = True


'Dim i As Integer
'Dim j As Integer
'Dim colNew As JSColumn
'
'   Set colNew = grdEX_Plan.Columns.Add("หน่วยงานผู้ซ่อม", jgexText, , "") 'หน่วยงาน
'   colNew.Width = 1200
'   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
'
'   Set colNew = grdEX_Plan.Columns.Add("ความสำคัญ", jgexText, , "") 'ความสำคัญ
'   colNew.Width = 1000
'   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
'
'   Set colNew = grdEX_Plan.Columns.Add("หมายเลขเครื่องจักรกล", jgexText, , "") 'หมายเลขเครื่องจักรกล
'   colNew.Width = 1500
'   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
'
'   Set colNew = grdEX_Plan.Columns.Add("ยี่ห้อ", jgexText, , "") 'ยี่ห้อ
'   colNew.Width = 1500
'   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
'
'   Set colNew = grdEX_Plan.Columns.Add("สังกัด", jgexText, , "") 'สังกัด
'   colNew.Width = 600
'   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
'
'   Set colNew = grdEX_Plan.Columns.Add("มิเตอร์", jgexText, , "") 'มิเตอร์
'   colNew.Width = 600
'   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
'
'   Set colNew = grdEX_Plan.Columns.Add("เกินอายุ", jgexText, , "") 'เกินอายุ
'   colNew.Width = 650
'   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
'
'   Set colNew = grdEX_Plan.Columns.Add("แผน/ผล", jgexText, , "") 'แผน/ผล
'   colNew.Width = 800
'   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
'
'   Set colNew = grdEX_Plan.Columns.Add("10", jgexText, , "")  '10
'   colNew.Width = 230
'   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
'
'   Set colNew = grdEX_Plan.Columns.Add("11", jgexText, , "") '11
'   colNew.Width = 230
'   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
'
'   Set colNew = grdEX_Plan.Columns.Add("12", jgexText, , "") '10
'   colNew.Width = 230
'   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
'
'   Set colNew = grdEX_Plan.Columns.Add("1", jgexText, , "") '10
'   colNew.Width = 230
'   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
'
'   Set colNew = grdEX_Plan.Columns.Add("2", jgexText, , "") '10
'   colNew.Width = 230
'   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
'
'   Set colNew = grdEX_Plan.Columns.Add("3", jgexText, , "") '10
'   colNew.Width = 230
'   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
'
'   Set colNew = grdEX_Plan.Columns.Add("4", jgexText, , "") '10
'   colNew.Width = 230
'   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
'
'   Set colNew = grdEX_Plan.Columns.Add("5", jgexText, , "") '10
'   colNew.Width = 230
'   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
'
'   Set colNew = grdEX_Plan.Columns.Add("6", jgexText, , "") '10
'   colNew.Width = 230
'   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
'
'   Set colNew = grdEX_Plan.Columns.Add("7", jgexText, , "") '10
'   colNew.Width = 230
'   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
'
'   Set colNew = grdEX_Plan.Columns.Add("8", jgexText, , "") '10
'   colNew.Width = 230
'   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
'
'   Set colNew = grdEX_Plan.Columns.Add("9", jgexText, , "") '10
'   colNew.Width = 230
'   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
'
'   Set colNew = grdEX_Plan.Columns.Add("เวลาทำการ", jgexText, , "") 'เวลาทำการ
'   colNew.Width = 900
'   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
'
'   Set colNew = grdEX_Plan.Columns.Add("ค่าจ้างซ่อม", jgexText, , "") 'ค่าจ้างซ่อม
'   colNew.Width = 1500
'   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
'
'   Set colNew = grdEX_Plan.Columns.Add("ค่าอะไหล่", jgexText, , "") 'ค่าอะไหล่
'   colNew.Width = 1500
'   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
'
'    mRowCount = 2
'
'    ReDim mavarData(1 To 21, 1 To mRowCount)
'    For i = 7 To 18
'         For j = 1 To 2
'            mavarData(i, j) = "X"
'         Next j
'    Next i

   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub InitGridDetail()
On Error GoTo ErrHandle

Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Call Grid_Init_Default(grdEX_Plan_D, False, True, True)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ระบบ", 3, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "แผน", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผล", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PLAN_ACTUAL", 0, jgexAlignCenter, jgexNoButton, , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "DOH_NO_D", 0, jgexAlignCenter, jgexNoButton, , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "MAJOR_ID_D", 0, jgexAlignCenter, jgexNoButton, , False)

m_TotalWidth = 7

Call CrateGrid(grdEX_Plan_D, m_GXColumns, m_TotalWidth)

Set mCGridEx_Plan_D = New CGridEX
Set mCArray_Plan_D = New CGrdArray
Call mCArray_Plan_D.init(CONST_COL_COUNT_D)
Call mCGridEx_Plan_D.InitObject(grdEX_Plan_D, mCArray_Plan_D, , False)
mCGridEx_Plan_D.AutoSortColumn = False
mCGridEx_Plan_D.NotColumnResize = False
grdEX_Plan_D.ColumnAutoResize = True

'
'Dim colNew As JSColumn
'
'   Set colNew = grdEX_Plan_D.Columns.Add("ระบบ", jgexText, , "") 'ระบบ
'   colNew.Width = 500
'   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
'
'   Set colNew = grdEX_Plan_D.Columns.Add("แผน", jgexText, , "") 'แผน
'   colNew.Width = 500
'   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
'
'   Set colNew = grdEX_Plan_D.Columns.Add("ผล", jgexText, , "") 'ผล
'   colNew.Width = 500
'   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGridDetail")
   err.Raise gErrhandler.LastErrNo, "InitGridDetail", gErrhandler.LastErrMsg
End Sub

Private Sub grdEX_Plan_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

If grdEX_Plan.ItemCount = 1 Then
   Call FillData
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdEX_Plan_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Make_Action_Plan_D(ByVal sDoh_No As String)
On Error GoTo ErrHandle

   mCArray_Plan_D.Clear
   mCGridEx_Plan_D.Rebind
   Call mClsPlan_D.ActionData(sDoh_No, mCArray_Plan_D)
   mCGridEx_Plan_D.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Make_Action_Plan_D")
   err.Raise gErrhandler.LastErrNo, "Make_Action_Plan_D", gErrhandler.LastErrMsg
End Sub


Private Sub grdEX_Plan_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

If grdEX_Plan.ItemCount > 1 Then
   Call FillData
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdEX_Plan_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskAddressOwner_Change(Index As Integer)
On Error GoTo ErrHandle

Call ClearGrid
cboSign.Text = ""
cboPS.Text = ""
txtSignPos.Text = ""
txtPSPos.Text = ""
mskDate(0).Text = gConstMskDate
mskDate(1).Text = gConstMskDate
txtDescOwner(0).Text = ""
Call Chk_Enable_Master(RET_DATA_NOT_FOUND)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskAddressOwner_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskAddressOwner_GotFocus(Index As Integer)
On Error GoTo ErrHandle

Call SetHighLightMaskEdBox(MskAddressOwner(Index))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskAddressOwner_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskAddressOwner_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim sMsg As String
sMsg = "หน่วยงาน"
If KeyCode = vbKeyReturn Then
   If MskAddressOwner(Index).Text <> gConstOrgAddressFormat Then
      If Not GetOrg_ID(MskAddressOwner(Index), sMsg, txtDescOwner(Index)) Then GoTo BEFORE_EXIT
   End If
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskAddressOwner_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskAddressRepair_Change(Index As Integer)
On Error GoTo ErrHandle

Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskAddressRepair_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub stbSelect_Click(Index As Integer)
On Error GoTo ErrHandle

   If Index = 0 Then
       fraGrid.Visible = True
       fraSign.Visible = False
   ElseIf Index = 1 Then
      fraGrid.Visible = False
       fraSign.Visible = True
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SmartTab1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_Change()
On Error GoTo ErrHandle

cboSign.Text = ""
cboPS.Text = ""
txtSignPos.Text = ""
txtPSPos.Text = ""
mskDate(0).Text = gConstMskDate
mskDate(1).Text = gConstMskDate
Call ClearGrid
If grdEX_Plan_D.RowCount > 0 Then
   mCArray_Plan_D.Clear
   mCGridEx_Plan_D.Rebind
End If

Call Chk_Enable_Master(RET_DATA_NOT_FOUND)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle


If mCArray_Plan.ItemCount > 0 Then
   mCArray_Plan.Clear
   mCGridEx_Plan.Rebind
End If

If mCArray_Plan_D.ItemCount > 0 Then
   mCArray_Plan_D.Clear
   mCGridEx_Plan_D.Rebind
End If
If Not mClsPlan_D Is Nothing Then Set mClsPlan_D = Nothing
Set mClsPlan_D = New clsActualPlan

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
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
