VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS354 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "&H00E0E0E0&"
   ClientHeight    =   7050
   ClientLeft      =   1890
   ClientTop       =   2460
   ClientWidth     =   11655
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7050
   ScaleWidth      =   11655
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame4 
      BackColor       =   &H00FFFFFF&
      Caption         =   "การให้บริการครั้งสุดท้าย"
      Height          =   1005
      Left            =   1260
      TabIndex        =   12
      Top             =   930
      Width           =   9015
      Begin EMS.SmartTextBox txtLastDate 
         Height          =   315
         Left            =   3120
         TabIndex        =   13
         Top             =   600
         Width           =   1635
         _ExtentX        =   2884
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         Enabled         =   0   'False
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
      Begin EMS.SmartTextBox txtLastMeterActual 
         Height          =   315
         Left            =   5820
         TabIndex        =   14
         Top             =   240
         Width           =   1635
         _ExtentX        =   2884
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         Enabled         =   0   'False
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
      Begin EMS.SmartTextBox txtLastServiceCode 
         Height          =   315
         Left            =   5820
         TabIndex        =   15
         Top             =   600
         Width           =   675
         _ExtentX        =   1191
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         Enabled         =   0   'False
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
      Begin EMS.SmartTextBox txtLastMeterDefine 
         Height          =   315
         Left            =   3120
         TabIndex        =   19
         Top             =   240
         Width           =   1635
         _ExtentX        =   2884
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         Enabled         =   0   'False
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
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "กำหนดบริการ"
         Height          =   255
         Left            =   1800
         TabIndex        =   20
         Top             =   240
         Width           =   1215
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่"
         Height          =   255
         Left            =   2490
         TabIndex        =   18
         Top             =   600
         Width           =   555
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ทำจริง"
         Height          =   255
         Left            =   5100
         TabIndex        =   17
         Top             =   240
         Width           =   435
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสบริการ"
         Height          =   255
         Left            =   4860
         TabIndex        =   16
         Top             =   600
         Width           =   855
      End
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00FFFFFF&
      Height          =   2025
      Left            =   0
      TabIndex        =   4
      Top             =   0
      Width           =   11655
      Begin EMS.SmartTextBox txtSpDesc 
         Height          =   315
         Left            =   6360
         TabIndex        =   28
         Top             =   600
         Width           =   3885
         _ExtentX        =   6853
         _ExtentY        =   556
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
      Begin EMS.SmartTextBox txtCycle 
         Height          =   315
         Left            =   4380
         TabIndex        =   27
         Top             =   600
         Width           =   1395
         _ExtentX        =   2461
         _ExtentY        =   556
         Alignment       =   1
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
      Begin VB.CommandButton cmdMachineCode 
         Caption         =   "..."
         Height          =   300
         Left            =   3060
         TabIndex        =   5
         Top             =   240
         Width           =   300
      End
      Begin MSMask.MaskEdBox mskMachineCode 
         Height          =   300
         Left            =   1800
         TabIndex        =   6
         Top             =   240
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         BackColor       =   16777215
         MaxLength       =   12
         Mask            =   "##-####-##-#"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtMakeName 
         Height          =   315
         Left            =   4380
         TabIndex        =   8
         Top             =   240
         Width           =   1395
         _ExtentX        =   2461
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         Enabled         =   0   'False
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
      Begin EMS.SmartTextBox txtModelName 
         Height          =   315
         Left            =   6360
         TabIndex        =   10
         Top             =   240
         Width           =   1425
         _ExtentX        =   2514
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         Enabled         =   0   'False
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
      Begin VB.Label Label10 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ชนิด"
         Height          =   255
         Left            =   5880
         TabIndex        =   26
         Top             =   600
         Width           =   405
      End
      Begin VB.Label Label8 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "รอบบริการ"
         Height          =   255
         Left            =   3540
         TabIndex        =   21
         Top             =   600
         Width           =   795
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "รุ่น"
         Height          =   255
         Left            =   5940
         TabIndex        =   11
         Top             =   240
         Width           =   375
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ยี่ห้อ"
         Height          =   255
         Left            =   3900
         TabIndex        =   9
         Top             =   240
         Width           =   435
      End
      Begin VB.Label lblMachine 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเลขเครื่องจักรกล"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   150
         TabIndex        =   7
         Top             =   240
         Width           =   1605
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   4485
      Left            =   30
      TabIndex        =   2
      Top             =   2100
      Width           =   11595
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Height          =   675
         Left            =   120
         TabIndex        =   22
         Top             =   120
         Width           =   11385
         Begin VB.CommandButton cmdList 
            Caption         =   "แสดงข้อมูล"
            Height          =   300
            Left            =   9240
            TabIndex        =   23
            Top             =   270
            Width           =   1755
         End
         Begin EMS.SmartTextBox txtMeterDefine 
            Height          =   315
            Left            =   1800
            TabIndex        =   25
            Top             =   240
            Width           =   1635
            _ExtentX        =   2884
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   0
            MaxLength       =   9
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
         Begin VB.Label Label9 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "เริ่มพิมพ์จากมิเตอร์"
            Height          =   255
            Left            =   150
            TabIndex        =   24
            Top             =   270
            Width           =   1515
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   3465
         Left            =   120
         TabIndex        =   3
         Top             =   870
         Width           =   11385
         _ExtentX        =   20082
         _ExtentY        =   6112
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         MethodHoldFields=   -1  'True
         GroupByBoxVisible=   0   'False
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   8
         Column(1)       =   "frmEMSS354.frx":0000
         Column(2)       =   "frmEMSS354.frx":0150
         Column(3)       =   "frmEMSS354.frx":0264
         Column(4)       =   "frmEMSS354.frx":0368
         Column(5)       =   "frmEMSS354.frx":0474
         Column(6)       =   "frmEMSS354.frx":0584
         Column(7)       =   "frmEMSS354.frx":0690
         Column(8)       =   "frmEMSS354.frx":07A8
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmEMSS354.frx":08BC
         FormatStyle(2)  =   "frmEMSS354.frx":099C
         FormatStyle(3)  =   "frmEMSS354.frx":0AF8
         FormatStyle(4)  =   "frmEMSS354.frx":0BA8
         FormatStyle(5)  =   "frmEMSS354.frx":0C5C
         FormatStyle(6)  =   "frmEMSS354.frx":0D34
         ImageCount      =   0
         PrinterProperties=   "frmEMSS354.frx":0DEC
      End
   End
   Begin VB.CommandButton cmdExit 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ออก"
      Height          =   300
      Left            =   10440
      TabIndex        =   1
      Top             =   6660
      Width           =   1100
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   300
      Left            =   150
      TabIndex        =   0
      Top             =   6660
      Width           =   1100
   End
End
Attribute VB_Name = "frmEMSS354"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MAX_ROW_SHOW = 8

Private Const CONST_COL_COUNT = 9

Private Const CONST_ORDER = 0
Private Const CONST_DOC_DATE = 1
Private Const CONST_SERVICE_CODE = 2
Private Const CONST_METER_DEFINE = 3
Private Const CONST_METER_ACTUAL_TD = 4
Private Const CONST_ORG_CODE_SCODE_RENT = 5
Private Const CONST_OBSTACLE = 6

Private Const CONST_METER_ACTUAL_T = 7
Private Const CONST_METER_ACTUAL_D = 8

Private mCGridEx As CGridEX
Private mCArray As CgrdArray

Private mSpId As String
Private mDohId As String
Private mCycle As Long

Private mScreenNo As String
Private Const MODULE_NAME = "frmEMSS354"
Private mLock As New clsLockUI
Private Const TITLE_NAME = "จัดพิมพ์บัตรบริการ"

Private Sub InitGrid()
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่เอกสาร", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสบริการ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "มิเตอร์ที่กำหนด", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "มิเตอร์ที่ทำบริการ", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เครื่องจักรกลผู้เช่า", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชี้แจงอุปสรรค", 3, jgexAlignLeft)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "METER_ACTUAL_T", 0, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "METER_ACTUAL_D", 0, jgexAlignCenter, jgexNoButton, , False)
 
   m_TotalWidth = 21

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = False
   grdData.AllowEdit = False
   grdData.ColumnAutoResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub cmdList_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim obj As control
   
   If txtMeterDefine.Locked Then
   
      cmdPrint.enabled = False
      mCArray.Clear
      mCGridEx.Rebind
      grdData.ColumnAutoResize = True
      
      For Each obj In Me
         If TypeOf obj Is SmartTextBox Then
            obj.Text = ""
         End If
      Next
      
      If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then
         mskMachineCode.Text = gConstMachineFormat9
      ElseIf gCurrBudgetEquipType = gBudgetEquipType.Gov_Code Then
         mskMachineCode.Text = gConstMachineFormat8
      End If
      
      txtMeterDefine.Locked = False
      cmdMachineCode.enabled = True
      mskMachineCode.enabled = True
      cmdList.Caption = "แสดงข้อมูล"
      
      Me.enabled = True
      If mskMachineCode.enabled Then
         mskMachineCode.SetFocus
      End If
   Else
   
      If Not ValidateData Then
         GoTo BEFORE_EXIT
      End If
      
      If Not GetServiceCard Then
         GoTo BEFORE_EXIT
      End If
      
      If mCArray.ItemCount > 0 Then
         cmdPrint.enabled = cBoolTag(cmdPrint.tag)
      Else
         cmdPrint.enabled = False
      End If
      
      txtMeterDefine.Locked = True
      cmdMachineCode.enabled = False
      mskMachineCode.enabled = False
      cmdList.Caption = "เปลี่ยนเงื่อนไข"
      
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdList_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdMachineCode_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call SelectDOH

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdMachineCode_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function SelectDOH() As Boolean
On Error GoTo ErrHandle

   Dim blnSelect As Boolean
   Dim strID As String
   Dim strNo As String
   
   SelectDOH = False
   
   frmEMSS_301.show vbModal
   
      blnSelect = frmEMSS_301.gConfirm
      strNo = frmEMSS_301.gDOH_NO
      strID = frmEMSS_301.gDOH_ID
      
   Unload frmEMSS_301
   
   If Not blnSelect Then
      GoTo BEFORE_EXIT
   End If
   
   mskMachineCode.Text = strNo
   mDohId = strID
   
   If Not GetLastServiceForCard Then
      GoTo BEFORE_EXIT
   End If

   SelectDOH = True

BEFORE_EXIT:

   Me.enabled = True
   If mskMachineCode.enabled Then
      mskMachineCode.SetFocus
   End If
   
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectDOH")
   err.Raise gErrhandler.LastErrNo, "SelectDOH", gErrhandler.LastErrMsg
End Function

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

Private Function PrintReport(ErrCode As Long) As Boolean
On Error GoTo ErrHandle
Dim clsReport As clsReport

   PrintReport = False

   Set clsReport = New clsRptEMSF306
   Load frmPreview
   Set clsReport.VSPrinter = frmPreview.mSVSP
  
   
   Call clsReport.AddParam(mDohId, "DOH_ID")
   Call clsReport.AddParam(Format(txtMeterDefine.Text, "###0"), "METER_DEFINE")
   Call clsReport.AddParam(Trim$(mskMachineCode.Text), "DOH_NO")
   
   If Not clsReport.Prints(ErrCode) Then GoTo BEFORE_EXIT
   
   PrintReport = True
   
BEFORE_EXIT:
   Set clsReport = Nothing
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintReport")
   err.Raise gErrhandler.LastErrNo, "PrintReport", gErrhandler.LastErrMsg
End Function

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
Dim ErrCode As Long


   If Not ValidateData Then GoTo BEFORE_EXIT
   
   If Not PrintReport(ErrCode) Then GoTo BEFORE_EXIT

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

Private Sub Form_Activate()
On Error GoTo ErrHandle

   frmMain.cStatusBar1.FormNo = mScreenNo
   frmMain.lblScreenName.Caption = TITLE_NAME
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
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

   mScreenNo = SCREENNO(MODULE_NAME) & "-" & gCurrBudgetEquipType
   Me.tag = mScreenNo
   cmdList.tag = "SEARCH"
   cmdPrint.tag = "PRINT"
   cmdMachineCode.tag = "SEARCH"
   Call InitForm_Style(Me)
   Call InitGrid
    
   Call InitMaskMachine(mskMachineCode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set frmEMSS354 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function GetServiceCard() As Boolean
On Error GoTo ErrHandle

   Dim i As Long
   Dim lngRecordCount As Long
   Dim lngRow As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim pData() As String
   
   Dim lngMeterDefine As Long
   Dim strOrg As String

   GetServiceCard = False
   
   strServiceName = "E3_GetServiceCard"
   
   mCArray.Clear
   mCGridEx.Rebind
         
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "DOH_ID", mDohId) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "METER_DEFINE", CStr(val(txtMeterDefine.Text))) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_List(gSASc, lngSout, , , True) Then
      GoTo BEFORE_EXIT
   End If

   ReDim pData(CONST_COL_COUNT - 1) As String

   lngRecordCount = val(SASDGetValue(gSASc, lngSout, "RECORD_COUNT"))
   For i = 1 To MAX_ROW_SHOW

      pData(CONST_ORDER) = CStr(i)
      If i <= lngRecordCount Then
         lngRow = i - 1
         pData(CONST_DOC_DATE) = UserDateToThai(SASDGetValue_Array(gSASc, lngSout, "DOC_DATE", lngRow))
         pData(CONST_SERVICE_CODE) = SASDGetValue_Array(gSASc, lngSout, "SERVICE_CODE", lngRow)
         pData(CONST_METER_DEFINE) = SASDGetValue_Array(gSASc, lngSout, "METER_DEFINE", lngRow)
         strOrg = SASDGetValue_Array(gSASc, lngSout, "ORG_CODE_SCODE_RENT", lngRow)
         If Len(strOrg) > 0 Then
            strOrg = Format_OrgAddress(strOrg, True)
         Else
            strOrg = ""
         End If
         pData(CONST_ORG_CODE_SCODE_RENT) = strOrg
         pData(CONST_OBSTACLE) = SASDGetValue_Array(gSASc, lngSout, "OBSTACLE", lngRow)
         pData(CONST_METER_ACTUAL_T) = SASDGetValue_Array(gSASc, lngSout, "METER_ACTUAL_T", lngRow)
         pData(CONST_METER_ACTUAL_D) = SASDGetValue_Array(gSASc, lngSout, "METER_ACTUAL_D", lngRow)
         pData(CONST_METER_ACTUAL_TD) = FormatMeter(pData(CONST_METER_ACTUAL_T), pData(CONST_METER_ACTUAL_D), mSpId)
      End If
      
      If Not mCArray.Add(pData) Then
         GoTo BEFORE_EXIT
      End If
      
   Next i
   
   mCGridEx.Rebind
   grdData.ColumnAutoResize = True

   GetServiceCard = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetServiceCard")
   err.Raise gErrhandler.LastErrNo, "GetServiceCard", gErrhandler.LastErrMsg
End Function

Private Function GetLastServiceForCard() As Boolean
On Error GoTo ErrHandle

   Dim i As Long
   Dim lngRecordCount As Long
   Dim lngRow As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim pData() As String
   
   Dim strMeterT As String
   Dim strMeterD As String

   GetLastServiceForCard = False
   
   strServiceName = "E3_GetLastServiceForCard"
         
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "DOH_NO", Format_Machine(mskMachineCode.Text, False)) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_Get(gSASc, lngSout, , , True) Then
      GoTo BEFORE_EXIT
   End If
   
   mDohId = SASDGetValue(gSASc, lngSout, "DOH_ID")
   
   txtMakeName.Text = SASDGetValue(gSASc, lngSout, "EQ_MAKE_NAME")
   txtModelName.Text = SASDGetValue(gSASc, lngSout, "EQ_MODEL_NAME")
   txtCycle.Text = SASDGetValue(gSASc, lngSout, "LUBRICATE_CYCLE")
   mSpId = SASDGetValue(gSASc, lngSout, "SP_ID")
   txtSpDesc.Text = GetSP_DESC(val(mSpId))
   
   txtLastServiceCode.Text = SASDGetValue(gSASc, lngSout, "SERVICE_CODE")
   txtLastMeterDefine.Text = SASDGetValue(gSASc, lngSout, "METER_DEFINE")
   strMeterD = SASDGetValue(gSASc, lngSout, "METER_ACTUAL_D")
   strMeterT = SASDGetValue(gSASc, lngSout, "METER_ACTUAL_T")
   txtLastMeterActual.Text = FormatMeter(strMeterT, strMeterD, mSpId)
   txtLastDate.Text = UserDateToThai(SASDGetValue(gSASc, lngSout, "DOC_DATE"), True)

   'SASDGetValue(gSASc, lngSout, "SERVICE_TABLE_ID")
   
   GetLastServiceForCard = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetLastServiceForCard")
   err.Raise gErrhandler.LastErrNo, "GetLastServiceForCard", gErrhandler.LastErrMsg
End Function

Private Sub cmdMachineCode_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskMachineCode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdMachineCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdMachineCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> 13 Then
      GoTo BEFORE_EXIT
   End If
   'if not get--- then
   '   GoTo BEFORE_EXIT
   'End If
   

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdMachineCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
   
   ValidateData = False
   
   If Not Validate_MskMachine(mskMachineCode, True, "หมายเลขเครื่องจักรกล") Then
      Me.enabled = True
      If mskMachineCode.enabled Then
         mskMachineCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtMakeName.Text)) = 0 Then
      If Not GetLastServiceForCard Then
         Me.enabled = True
         If mskMachineCode.enabled Then
            mskMachineCode.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
      
   If Len(Trim$(txtMeterDefine.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "เริ่มพิมพ์จากมิเตอร์"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.enabled = True
      If txtMeterDefine.enabled Then
         txtMeterDefine.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   If val(txtMeterDefine.Text) = 0 Or Not IsNumeric(txtMeterDefine.Text) Then
      MsgBox GetMsg(Invalid_Data, "เริ่มพิมพ์จากมิเตอร์"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.enabled = True
      If txtMeterDefine.enabled Then
         txtMeterDefine.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   ValidateData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub mskMachineCode_Change()
On Error GoTo ErrHandle

   mDohId = ""
   txtMakeName.Text = ""
   txtModelName.Text = ""
   txtCycle.Text = ""
   txtSpDesc.Text = ""
   mSpId = ""
   
   txtLastMeterDefine.Text = ""
   txtLastMeterActual.Text = ""
   txtLastServiceCode.Text = ""
   txtLastDate.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskMachineCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskMachineCode_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskMachineCode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskMachineCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskMachineCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> 13 Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CheckKeyPress_Permission(cmdList.tag, KeyAscii) Then GoTo BEFORE_EXIT

   If mskMachineCode.Text = gConstMachineFormat8 Or mskMachineCode.Text = gConstMachineFormat9 Then
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_MskMachine(mskMachineCode, True, "หมายเลขเครื่องจักรกล") Then
      Me.enabled = True
      If mskMachineCode.enabled Then
         mskMachineCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   If Not GetLastServiceForCard Then
      If mskMachineCode.enabled Then
         mskMachineCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   Me.enabled = True
   If mskMachineCode.enabled Then
      Call SetHighLightMaskEdBox(mskMachineCode)
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskMachineCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
