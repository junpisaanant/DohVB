VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS211s 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "ค้นหาใบแจ้งเตือนการค้างชำระค่าเช่า [frmACCS207s]"
   ClientHeight    =   6570
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   9885
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6570
   ScaleWidth      =   9885
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   90
      TabIndex        =   19
      Top             =   6150
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   8430
      TabIndex        =   20
      Top             =   6150
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6165
      Left            =   -210
      TabIndex        =   21
      Top             =   -60
      Width           =   11000
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         ForeColor       =   &H00000000&
         Height          =   2175
         Left            =   300
         TabIndex        =   22
         Top             =   150
         Width           =   9735
         Begin VB.CommandButton cmdOrg 
            Caption         =   "..."
            Enabled         =   0   'False
            Height          =   320
            Left            =   4140
            TabIndex        =   2
            Top             =   270
            Width           =   375
         End
         Begin VB.CommandButton cmdRenter 
            Caption         =   "..."
            Enabled         =   0   'False
            Height          =   330
            Left            =   4140
            TabIndex        =   6
            Top             =   630
            Width           =   375
         End
         Begin VB.ComboBox cboRenterType 
            Height          =   315
            Left            =   1440
            Style           =   2  'Dropdown List
            TabIndex        =   4
            Top             =   630
            Width           =   1980
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   315
            Left            =   8340
            TabIndex        =   17
            Top             =   630
            Width           =   1245
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   315
            Left            =   8340
            TabIndex        =   16
            Top             =   270
            Width           =   1245
         End
         Begin VB.ComboBox cboStepFlag 
            Height          =   315
            Left            =   5685
            Style           =   2  'Dropdown List
            TabIndex        =   9
            Top             =   990
            Width           =   1635
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   1
            Left            =   6870
            Style           =   1  'Graphical
            TabIndex        =   13
            Top             =   1350
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   0
            Left            =   2550
            Style           =   1  'Graphical
            TabIndex        =   11
            Top             =   1350
            Width           =   375
         End
         Begin EMS.SmartTextBox txtBudgetYear 
            Height          =   315
            Left            =   1920
            TabIndex        =   0
            Top             =   270
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   9999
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
         Begin EMS.SmartTextBox txtPurInvNo 
            Height          =   315
            Left            =   1440
            TabIndex        =   8
            Top             =   990
            Width           =   2655
            _ExtentX        =   4683
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   20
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
         Begin EMS.SmartTextBox txtRefDocNo 
            Height          =   315
            Left            =   1440
            TabIndex        =   14
            Top             =   1680
            Width           =   2415
            _ExtentX        =   4260
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   20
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
         Begin EMS.SmartTextBox txtDocNo 
            Height          =   315
            Left            =   5685
            TabIndex        =   15
            Top             =   1680
            Width           =   2655
            _ExtentX        =   4683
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   0
            Left            =   1440
            TabIndex        =   10
            Top             =   1350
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
            Left            =   5685
            TabIndex        =   12
            Top             =   1350
            Width           =   1155
            _ExtentX        =   2037
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            AllowPrompt     =   -1  'True
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtRenterName 
            Height          =   315
            Left            =   4530
            TabIndex        =   7
            TabStop         =   0   'False
            Top             =   630
            Width           =   3630
            _ExtentX        =   6403
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin EMS.SmartTextBox txtRenterCode 
            Height          =   315
            Left            =   3420
            TabIndex        =   5
            Top             =   630
            Width           =   705
            _ExtentX        =   1244
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   5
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
         Begin MSMask.MaskEdBox mskOrg 
            Height          =   315
            Left            =   3420
            TabIndex        =   1
            Top             =   270
            Width           =   705
            _ExtentX        =   1244
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtRentOrgName 
            Height          =   315
            Left            =   4530
            TabIndex        =   3
            TabStop         =   0   'False
            Top             =   300
            Width           =   3630
            _ExtentX        =   6403
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin VB.Label lblOrg 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ให้เช่า"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   2820
            TabIndex        =   31
            Top             =   330
            Width           =   600
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ขั้นตอน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5085
            TabIndex        =   30
            Top             =   1050
            Width           =   525
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ผู้เช่า"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1020
            TabIndex        =   29
            Top             =   690
            Width           =   360
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5430
            TabIndex        =   28
            Top             =   1403
            Width           =   180
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่จัดทำ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   690
            TabIndex        =   27
            Top             =   1403
            Width           =   690
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่หนังสืออ้างอิง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4365
            TabIndex        =   26
            Top             =   1740
            Width           =   1245
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่เอกสารอ้างอิง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   90
            TabIndex        =   25
            Top             =   1740
            Width           =   1290
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่ใบแจ้งเตือน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   150
            TabIndex        =   24
            Top             =   1050
            Width           =   1230
         End
         Begin VB.Label lblYear 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ค่าเช่าประจำปีงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   150
            TabIndex        =   23
            Top             =   330
            Width           =   1740
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   3735
         Left            =   300
         TabIndex        =   18
         Top             =   2370
         Width           =   9735
         _ExtentX        =   17171
         _ExtentY        =   6588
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
         FormatStyle(1)  =   "frmACCS211s.frx":0000
         FormatStyle(2)  =   "frmACCS211s.frx":015C
         FormatStyle(3)  =   "frmACCS211s.frx":020C
         FormatStyle(4)  =   "frmACCS211s.frx":02C0
         FormatStyle(5)  =   "frmACCS211s.frx":0398
         FormatStyle(6)  =   "frmACCS211s.frx":0450
         FormatStyle(7)  =   "frmACCS211s.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS211s.frx":0550
      End
   End
End
Attribute VB_Name = "frmACCS211s"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const TITLE_NAME As String = "ค้นหาใบแจ้งเตือนการค้างชำระค่าเช่า"
Private Const SCREEN_ID As String = "ACCS211s"
Private Const MODULE_NAME As String = "frmACCS211s"

Private Const STEP_FLAG_ALL_DESC As String = "ทั้งหมด"
Private Const STEP_FLAG_M_DESC As String = "จัดทำเอกสาร"
Private Const STEP_FLAG_A_DESC As String = "ออกเลขแล้ว"
Private Const STEP_FLAG_RE_DESC As String = "ตอบรับแล้ว"

Private mClsOrg As clsOrg

Private mLock As ClsLockUI
Private m_OPTION_STATUS As Boolean
Private mCancel As Boolean
Private mPurInvNo As String
Private sORG_ID As String
Private mStepFlag As String

Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Private Enum COL
   pur_inv_date
   pur_inv_no
   RENT_ORG_NAME
   RENTER_NAME
   STEP_FLAG
   pur_inv_id
   count
End Enum

Public Property Get pPUR_INV_NO() As String
   pPUR_INV_NO = mPurInvNo
End Property

Public Property Get pCancel() As Boolean
   pCancel = mCancel
End Property

Public Property Get pORG_ID() As String
   pORG_ID = sORG_ID
End Property

Public Property Get pStepFlag() As String
   pStepFlag = mStepFlag
End Property

Public Property Let pORG_ID(val As String)
   sORG_ID = val
End Property


Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, True, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่แจ้งเตือน", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบแจ้งเตือน", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยงานผู้ให้เช่า", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "แจ้งเตือนไปยังผู้เช่า", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 2, jgexAlignCenter)
      
   m_TotalWidth = 12
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   
   Call mCArray.Init(COL.count)
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub cboRenterType_Change()
On Error GoTo ErrHandle
   txtRenterCode.Text = ""
   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboRenterType_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboRenterType_Click()
On Error GoTo ErrHandle
   txtRenterCode.Text = ""
   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboRenterType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboStepFlag_Change()
On Error GoTo ErrHandle

   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboStepFlag_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboStepFlag_Click()
On Error GoTo ErrHandle

   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboStepFlag_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle

     Call DoExit

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub cmdClear_Click()
On Error GoTo ErrHandle
   
   Dim ctrl As control
   If Not mLock.LockUI Then
      Exit Sub
   End If

   
   For Each ctrl In Me.Controls
      Call ClearControlData(ctrl)
   Next ctrl
   
   mCArray.Clear
   mCGridEx.Rebind
   
   txtBudgetYear.Text = gUser.Default_Budget_Year
   cboRenterType.listindex = 0
   cboStepFlag.listindex = 0
   
    If Not gUser.IsOrgCenter Then
         Call DefaultOrg
         mskOrg.Mask = gConstOrg
         mskOrg.Enabled = False
         mskOrg.TabStop = False
         
         cmdOrg.Enabled = False
         cmdOrg.TabStop = False
         
         txtRentOrgName.Enabled = False
         txtRentOrgName.TabStop = False
         txtRentOrgName.alignment = vbLeftJustify
   End If
   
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

Private Sub cmdOrg_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not OnCmdOrgClick(mskOrg, txtRentOrgName) Then
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrg_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdRenter_Click()
On Error GoTo ErrHandle
   Dim mCls As clsRenter
   Call OnCmdRenterClick(txtRenterCode, txtRenterName, cboRenterType, mCls)
   If mCls Is Nothing Then GoTo BEFORE_EXIT
   txtRenterCode.tag = mCls.gRenterID
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdRenter_Click")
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
   cmdSelect.Enabled = A2_LstPursueInvoice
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
Private Sub ChooseData()
On Error GoTo ErrHandle
   
   If grdData.row < 1 Or mCArray.ItemCount <= 0 Then GoTo BEFORE_EXIT
   mCancel = False
   mPurInvNo = mCArray(grdData.row, COL.pur_inv_no)
   
   Select Case mCArray(grdData.row, COL.STEP_FLAG)
      Case STEP_FLAG_M_DESC
         mStepFlag = "M"
      Case STEP_FLAG_A_DESC
         mStepFlag = "A"
         
   End Select
   Me.Hide
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChooseData")
   err.Raise gErrhandler.LastErrNo, "ChooseData", gErrhandler.LastErrMsg
End Sub

Private Sub cmdSelect_Click()
On Error GoTo ErrHandle
   Call ChooseData
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSelect_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub DefaultOrg()
On Error GoTo ErrHandle

   mskOrg.Text = Format_Org(gUser.org_fullcode)
   mskOrg.tag = gUser.ORG_ID
   txtRentOrgName.Text = gUser.org_name

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DefaultOrg")
   err.Raise gErrhandler.LastErrNo, "DefaultOrg", gErrhandler.LastErrMsg
End Sub
Private Sub Form_Load()
On Error GoTo ErrHandle
   Dim i As Integer
   Set mLock = New ClsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray

   Me.tag = MODULE_NAME
   Me.Caption = TITLE_NAME & "[" & SCREEN_ID & "]"
   
   Call InitForm_Style(Me, True, True)
   Call CenterForm(Me)
   Call initGrid
   
   For i = 0 To cmdDate.count - 1
      cmdDate(i).Picture = LoadResPicture("CALENDAR", 0)
   Next i
   
   mCancel = True
   cboStepFlag.Clear
   cboStepFlag.AddItem STEP_FLAG_ALL_DESC
   cboStepFlag.AddItem STEP_FLAG_M_DESC
   cboStepFlag.AddItem STEP_FLAG_A_DESC
   cboStepFlag.AddItem STEP_FLAG_RE_DESC
   cboStepFlag.listindex = 0
   
   cboRenterType.Clear
   cboRenterType.AddItem RENTER_TYPE_DESC_A
   cboRenterType.AddItem RENTER_TYPE_DESC_B
   cboRenterType.AddItem RENTER_TYPE_DESC_C
   cboRenterType.AddItem RENTER_TYPE_DESC_D
   cboRenterType.listindex = 0
   
   
   txtBudgetYear.Text = gUser.Default_Budget_Year
   
   If Not gUser.IsOrgCenter Then
         Call DefaultOrg
         mskOrg.Mask = gConstOrg
         mskOrg.Enabled = False
         mskOrg.TabStop = False
         
         cmdOrg.Enabled = False
         cmdOrg.TabStop = False
         
         txtRentOrgName.Enabled = False
         txtRentOrgName.TabStop = False
         txtRentOrgName.alignment = vbLeftJustify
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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCArray = Nothing
   Set mCGridEx = Nothing
   Set frmACCS211s = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
   Dim errType As Enum_ErrorType
   
   If Not AccValidate_Lengh(txtBudgetYear.Text, lblYear.Caption, 4, 4, True) Then
      mLock.UnlockUI
      If txtBudgetYear.Enabled Then txtBudgetYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Org_Ex(mskOrg, txtRentOrgName, "ผู้ให้เช่า", False) Then
      mLock.UnlockUI
      If mskOrg.Visible And mskOrg.Enabled Then
         mskOrg.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
       
   If Not AccValidate_Date_FromTo(mskDate(0).Text, mskDate(1).Text, "", "", , , , errType) Then
      mLock.UnlockUI
      If errType = ERR_TYPE_FROM Then
         mskDate(0).SetFocus
      Else
         mskDate(1).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
      
   If Not AccValidate_Renter_Ex(cboRenterType, txtRenterCode, txtRenterName, "ผู้เช่า", , errType) Then
      mLock.UnlockUI
      If errType = ERR_TYPE_FROM Then
         cboRenterType.SetFocus
      Else
         txtRenterCode.SetFocus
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

Private Function AddVar(pSASD As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim stepFlag As String

   Select Case cboStepFlag.Text
      Case STEP_FLAG_ALL_DESC: stepFlag = ""
      Case STEP_FLAG_M_DESC: stepFlag = "M"
      Case STEP_FLAG_A_DESC: stepFlag = "A"
      Case STEP_FLAG_RE_DESC: stepFlag = "R"
      Case Else: stepFlag = ""
   End Select

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", txtBudgetYear.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENTER_TYPE", GetRenterTypeCode(cboRenterType.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENTER_ID", txtRenterCode.tag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENT_ORG_ID", mskOrg.tag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PUR_INV_NO", Trim(txtPurInvNo.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REF_DOC_NO", Trim(txtRefDocNo.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", Trim(txtDocNo.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "STEP_FLAG", stepFlag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PUR_INV_DATE_FR", DateDMY2YMD(mskDate(0).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PUR_INV_DATE_TO", DateDMY2YMD(mskDate(1).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CENTER", gUser.ORG_CENTER) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENT_ORG_ID", mskOrg.tag) Then GoTo BEFORE_EXIT
   
   
   AddVar = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVar")
   err.Raise gErrhandler.LastErrNo, "AddVar", gErrhandler.LastErrMsg
End Function

Private Function A2_LstPursueInvoice() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim sData As String
   Dim i As Long
   Dim pCode As String
   Dim cls As clsPipeData
   Dim pData() As String
   
   
   A2_LstPursueInvoice = False
   pSASD = gSaSc.SASDAlloc
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A2_LstPursueInvoice", pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   mCArray.Clear
   RowCount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))
   Set cls = New clsPipeData
   Call cls.Init(gSaSc, ColumnPipe, RowCount, COL.count, rcode)
   Call cls.SetValue(COL.pur_inv_date, "PUR_INV_DATE")
   Call cls.SetValue(COL.pur_inv_no, "PUR_INV_NO")
   Call cls.SetValue(COL.RENTER_NAME, "RENTER_NAME")
   Call cls.SetValue(COL.STEP_FLAG, "STEP_FLAG")
   Call cls.SetValue(COL.pur_inv_id, "PUR_INV_ID")
   Call cls.SetValue(COL.RENT_ORG_NAME, "RENT_ORG_NAME")
      
   For i = 0 To RowCount - 1
      ReDim pData(0 To COL.count) As String
      pData(COL.pur_inv_date) = ThaiDate(cls.GetValue(COL.pur_inv_date))
      pData(COL.pur_inv_no) = cls.GetValue(COL.pur_inv_no)
      pData(COL.RENT_ORG_NAME) = cls.GetValue(COL.RENT_ORG_NAME)
      pData(COL.RENTER_NAME) = cls.GetValue(COL.RENTER_NAME)
      pData(COL.STEP_FLAG) = cls.GetValue(COL.STEP_FLAG)
      pData(COL.pur_inv_id) = cls.GetValue(COL.pur_inv_id)
      mCArray.Add pData
   Next i
   
   A2_LstPursueInvoice = True
BEFORE_EXIT:
   mCGridEx.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_LstPursueInvoice")
   err.Raise gErrhandler.LastErrNo, "A2_LstPursueInvoice", gErrhandler.LastErrMsg
End Function


Private Sub grdData_DblClick()
On Error GoTo ErrHandle
   Call ChooseData
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Sub mskDate_Change(Index As Integer)
On Error GoTo ErrHandle

   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_Change()
On Error GoTo ErrHandle
   
   txtRentOrgName.Text = ""
   mskOrg.tag = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskOrg)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Set mClsOrg = New clsOrg
   If KeyAscii <> vbKeyReturn Then GoTo BEFORE_EXIT
   
   Call GetOrg_Acc(mClsOrg, mskOrg)
   mskOrg.Text = mClsOrg.org_fullcode
   mskOrg.tag = mClsOrg.ORG_ID
   txtRentOrgName.Text = mClsOrg.org_name
   
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtBudgetYear_Change()
On Error GoTo ErrHandle
   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBudgetYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtDocNo_Change()
On Error GoTo ErrHandle

   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtPurInvNo_Change()
On Error GoTo ErrHandle

   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPurInvNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtRefDocNo_Change()
On Error GoTo ErrHandle

   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRefDocNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRenterCode_Change()
On Error GoTo ErrHandle

   txtRenterName.Text = ""
   txtRenterCode.tag = ""
   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRenterCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRenterCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If


   If KeyAscii <> vbKeyReturn Then GoTo BEFORE_EXIT
   Call OnGetRenter
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtRenterCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub OnGetRenter()
On Error GoTo ErrHandle
   
   Dim cls As clsRenter
   Set cls = New clsRenter
   
   If Not AccGetRenter(cboRenterType, txtRenterCode, txtRenterName, cls) Then GoTo BEFORE_EXIT
   txtRenterCode.tag = cls.gRenterID
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnGetRenter")
   err.Raise gErrhandler.LastErrNo, "OnGetRenter", gErrhandler.LastErrMsg
End Sub
Private Sub ClearGrid()
On Error GoTo ErrHandle
   
   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEx.Rebind
   End If
   
   cmdSelect.Enabled = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub
