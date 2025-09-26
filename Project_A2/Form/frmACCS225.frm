VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS225 
   BackColor       =   &H80000014&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ข้อมูลใบแจ้งหนี้ค่าเช่า / ใบเพิ่มหนี้ [ACCS225]"
   ClientHeight    =   6750
   ClientLeft      =   105
   ClientTop       =   675
   ClientWidth     =   9060
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6750
   ScaleWidth      =   9060
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   6800
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   9705
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   2085
         Left            =   90
         TabIndex        =   3
         Top             =   60
         Width           =   8925
         Begin EMS.SmartTextBox txtRentOrgName 
            Height          =   315
            Left            =   2330
            TabIndex        =   29
            TabStop         =   0   'False
            Top             =   600
            Width           =   4815
            _ExtentX        =   8493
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
         Begin VB.CommandButton cmdRentOrg 
            Caption         =   "..."
            Height          =   320
            Left            =   1920
            TabIndex        =   27
            Top             =   597
            Width           =   375
         End
         Begin EMS.SmartTextBox txtYear 
            Height          =   315
            Left            =   2055
            TabIndex        =   25
            Top             =   240
            Width           =   735
            _ExtentX        =   1296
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
         Begin VB.ComboBox cboDocType 
            Height          =   315
            Left            =   4800
            Style           =   2  'Dropdown List
            TabIndex        =   23
            Top             =   240
            Width           =   2385
         End
         Begin VB.CommandButton cmdRenter 
            Caption         =   "..."
            Height          =   320
            Left            =   3780
            TabIndex        =   21
            Top             =   1680
            Width           =   375
         End
         Begin VB.ComboBox cboRenter 
            Height          =   315
            Left            =   1230
            Style           =   2  'Dropdown List
            TabIndex        =   20
            Top             =   1680
            Width           =   1815
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   375
            Left            =   7350
            TabIndex        =   7
            Top             =   210
            Width           =   1335
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   375
            Left            =   7350
            TabIndex        =   6
            Top             =   660
            Width           =   1335
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   0
            Left            =   5910
            Style           =   1  'Graphical
            TabIndex        =   5
            TabStop         =   0   'False
            Top             =   967
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   1
            Left            =   5910
            Style           =   1  'Graphical
            TabIndex        =   4
            TabStop         =   0   'False
            Top             =   1327
            Width           =   375
         End
         Begin EMS.SmartTextBox txtBookNO 
            Height          =   315
            Left            =   1230
            TabIndex        =   8
            Top             =   1320
            Width           =   1815
            _ExtentX        =   3201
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
         Begin EMS.SmartTextBox txtRenterName 
            Height          =   315
            Left            =   4170
            TabIndex        =   9
            TabStop         =   0   'False
            Top             =   1680
            Width           =   2985
            _ExtentX        =   5265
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
         Begin EMS.SmartTextBox txtDocNO 
            Height          =   315
            Left            =   1230
            TabIndex        =   10
            Top             =   960
            Width           =   1815
            _ExtentX        =   3201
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   0
            Left            =   4800
            TabIndex        =   11
            Top             =   960
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            AllowPrompt     =   -1  'True
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   1
            Left            =   4800
            TabIndex        =   12
            Top             =   1320
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            AllowPrompt     =   -1  'True
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtRenterCode 
            Height          =   315
            Left            =   3060
            TabIndex        =   22
            Top             =   1680
            Width           =   705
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
         Begin MSMask.MaskEdBox mskRentOrgCode 
            Height          =   315
            Left            =   1230
            TabIndex        =   28
            Top             =   600
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ศูนยฯ ผู้ให้เช่า"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   135
            TabIndex        =   26
            Top             =   660
            Width           =   1035
         End
         Begin VB.Label lblYear 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ค่าเช่าประจำปีงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   260
            TabIndex        =   24
            Top             =   300
            Width           =   1740
         End
         Begin VB.Label lblBook_NO 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่หนังสือ"
            Height          =   195
            Left            =   330
            TabIndex        =   18
            Top             =   1380
            Width           =   840
         End
         Begin VB.Label lblDocType 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ประเภทเอกสาร"
            Height          =   195
            Left            =   3660
            TabIndex        =   17
            Top             =   300
            Width           =   1080
         End
         Begin VB.Label lblDoc_NO 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่ใบแจ้งหนี้"
            Height          =   195
            Left            =   105
            TabIndex        =   16
            Top             =   1020
            Width           =   1065
         End
         Begin VB.Label lblRenter 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ผู้เช่า"
            Height          =   195
            Left            =   810
            TabIndex        =   15
            Top             =   1740
            Width           =   360
         End
         Begin VB.Label lblStartDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่แจ้งหนี้"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3900
            TabIndex        =   14
            Top             =   1020
            Width           =   825
         End
         Begin VB.Label lblEndDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ถึงวันที่"
            Height          =   195
            Left            =   4245
            TabIndex        =   13
            Top             =   1380
            Width           =   495
         End
      End
      Begin VB.CommandButton cmdSelect 
         Caption         =   "เลือก"
         Height          =   375
         Left            =   120
         TabIndex        =   2
         Top             =   6315
         Width           =   1335
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "ปิด"
         Height          =   375
         Left            =   7620
         TabIndex        =   1
         Top             =   6315
         Width           =   1335
      End
      Begin GridEX20.GridEX grdData 
         Height          =   4125
         Left            =   90
         TabIndex        =   19
         Top             =   2175
         Width           =   8910
         _ExtentX        =   15716
         _ExtentY        =   7276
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
         FormatStyle(1)  =   "frmACCS225.frx":0000
         FormatStyle(2)  =   "frmACCS225.frx":015C
         FormatStyle(3)  =   "frmACCS225.frx":020C
         FormatStyle(4)  =   "frmACCS225.frx":02C0
         FormatStyle(5)  =   "frmACCS225.frx":0398
         FormatStyle(6)  =   "frmACCS225.frx":0450
         FormatStyle(7)  =   "frmACCS225.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS225.frx":0550
      End
   End
End
Attribute VB_Name = "frmACCS225"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmACCS225"
Private Const SCREEN_ID = "ACCS225"
Private Const TITLE_NAME = " ข้อมูลใบแจ้งหนี้ / ใบเพิ่มหนี้ค่าเช่า"

Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Private mLock As ClsLockUI
Private m_FromCloseInvoice As Boolean
Private m_STEP_FLAG As String
Private m_BUDGET_YEAR As String
Private m_DOC_NO As String
Private m_ORG_ID As String
Private m_ORG_CODE As String
Private m_ORG_NAME As String
Private m_CANCEL As Boolean
Private mClsRentOrg As clsOrg

Private Const DOC_TYPE_ALL = "A"
Private Const DOC_TYPE_INV = "I"
Private Const DOC_TYPE_DCC = "D"

Private Const DOC_STATUS_NOT_PAY = "Y"
Private Const DOC_STATUS_PAY = "N"
Private Const DOC_STATUS_CLOSE = "C"

Private Enum COL
   C_INV_DOC_DATE
   C_INV_DOC_NO
   C_DOC_NO
   C_DOC_DATE
   C_RENTER_NAME
   C_INV_AMT
   C_PAY_AMT
   C_REMAIN_AMT
   C_INV_ID
   C_DCC_ID
   C_COUNT
End Enum

Public Property Let P_IN_BUDGET_YEAR(pValue As String)
   m_BUDGET_YEAR = pValue
End Property

Public Property Let P_FROM_CLOSE_INVOICE(pValue As Boolean)
   m_FromCloseInvoice = pValue
End Property

Public Property Let P_STEP_FLAG(pValue As String)
   m_STEP_FLAG = pValue
End Property

Public Property Get P_SELECT_CANCEL() As Boolean
   P_SELECT_CANCEL = m_CANCEL
End Property

Public Property Get P_BUDGET_YEAR() As String
   P_BUDGET_YEAR = m_BUDGET_YEAR
End Property

Public Property Get P_DOC_NO() As String
   P_DOC_NO = m_DOC_NO
End Property

Public Property Get P_ORG_CODE() As String
   P_ORG_CODE = m_ORG_CODE
End Property

Public Property Get P_ORG_NAME() As String
   P_ORG_NAME = m_ORG_NAME
End Property

'================================= Sub Program =================================
Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub ClearCondition()
On Error GoTo ErrHandle

   txtYear.Text = ""
   cboDocType.listindex = 2
   txtDocNO.Text = ""
   txtBookNO.Text = ""
   mskDate(0).Text = gConstMskDate
   mskDate(1).Text = gConstMskDate
   cboRenter.listindex = 0
   txtRenterCode.Text = ""
   txtRenterName.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearCondition")
   err.Raise gErrhandler.LastErrNo, "ClearCondition", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle

   If grdData.RowCount > 0 Then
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

Private Sub SetProperty()
On Error GoTo ErrHandle
   
   txtYear.Enabled = True
   txtYear.TabStop = True
   txtYear.alignment = vbCenter
   txtYear.InputStyle = eNumberOnly
   txtYear.MaxLength = 4
   txtYear.MaxValue = 0
   
   cboDocType.Enabled = True
   cboDocType.TabStop = True
   
   txtDocNO.Enabled = True
   txtDocNO.TabStop = True
   txtDocNO.alignment = vbLeftJustify
   txtDocNO.InputStyle = eNormal
   txtDocNO.MaxLength = 20
   txtDocNO.MaxValue = 0
   
   txtBookNO.Enabled = True
   txtBookNO.TabStop = True
   txtBookNO.alignment = vbLeftJustify
   txtBookNO.InputStyle = eNormal
   txtBookNO.MaxLength = 40
   txtBookNO.MaxValue = 0
   
   mskDate(0).Enabled = True
   mskDate(0).TabStop = True
   cmdDate(0).TabStop = True
   
   mskDate(1).Enabled = True
   mskDate(1).TabStop = True
   cmdDate(1).TabStop = True
   
   cboRenter.Enabled = True
   cboRenter.TabStop = True
   
   txtRenterCode.Enabled = True
   txtRenterCode.TabStop = True
   txtRenterCode.alignment = vbCenter
   txtRenterCode.InputStyle = eNormal
   txtRenterCode.MaxLength = 5
   txtRenterCode.MaxValue = 0
   
   cmdRenter.TabStop = True
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetProperty")
   err.Raise gErrhandler.LastErrNo, "SetProperty", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle

   Dim Index As Integer
   
   Index = 0
   txtYear.tabIndex = Index
   Index = Index + 1
   cboDocType.tabIndex = Index
   Index = Index + 1
   mskRentOrgCode.tabIndex = Index
   Index = Index + 1
   cmdRentOrg.tabIndex = Index
   Index = Index + 1
   txtDocNO.tabIndex = Index
   Index = Index + 1
   mskDate(0).tabIndex = Index
   Index = Index + 1
   cmdDate(0).tabIndex = Index
   Index = Index + 1
   txtBookNO.tabIndex = Index
   Index = Index + 1
   mskDate(1).tabIndex = Index
   Index = Index + 1
   cmdDate(1).tabIndex = Index
   Index = Index + 1
   cboRenter.tabIndex = Index
   Index = Index + 1
   txtRenterCode.tabIndex = Index
   Index = Index + 1
   cmdRenter.tabIndex = Index
   Index = Index + 1
   cmdSearch.tabIndex = Index
   Index = Index + 1
   cmdClear.tabIndex = Index
   Index = Index + 1
   grdData.tabIndex = Index
   Index = Index + 1
   cmdSelect.tabIndex = Index
   Index = Index + 1
   cmdExit.tabIndex = Index

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub InitData()
On Error GoTo ErrHandle

   Call InitForm_Style(Me, True, True, True)
   
   m_CANCEL = True
   
   If Len(m_BUDGET_YEAR) = 4 Then
      txtYear.Text = m_BUDGET_YEAR
   End If
   
   cmdDate(0).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(1).Picture = LoadResPicture("CALENDAR", 0)
   
   cboDocType.Clear
   cboDocType.AddItem "ใบแจ้งหนี้ค่าเช่า (EF15)"
   cboDocType.AddItem "ใบเพิ่มหนี้ค่าเช่า (EF15/1)"
   cboDocType.AddItem "ทั้งหมด"
   cboDocType.listindex = 2
   
   cboRenter.Clear
   cboRenter.AddItem RENTER_TYPE_DESC_A
   cboRenter.AddItem RENTER_TYPE_DESC_B
   cboRenter.AddItem RENTER_TYPE_DESC_C
   cboRenter.AddItem RENTER_TYPE_DESC_D
   cboRenter.listindex = 0
   
   mskRentOrgCode.Text = Format_Org(gUser.org_fullcode)
   txtRentOrgName.Text = gUser.org_name
   
   If gUser.IsOrgCenter Then
      mskRentOrgCode.Enabled = True
      cmdRentOrg.Enabled = True
   Else
      mskRentOrgCode.Enabled = False
      cmdRentOrg.Enabled = False
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitData")
   err.Raise gErrhandler.LastErrNo, "InitData", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่แจ้งหนี้ ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบแจ้งหนี้", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่หนังสือ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่หนังสือ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้เช่า", 7, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่แจ้งหนี้", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ชำระแล้ว", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ค้างชำระ", 4, jgexAlignRight)
      
   m_TotalWidth = 20
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
      
   Call mCArray.Init(11)
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub SelectData()
On Error GoTo ErrHandle

   If Not grdData.Row > 0 Then
      GoTo BEFORE_EXIT
   End If
   
   m_BUDGET_YEAR = txtYear.Text
   m_DOC_NO = mCArray(grdData.Row, COL.C_INV_DOC_NO)
   m_ORG_ID = mskRentOrgCode.tag
   m_ORG_CODE = Unformat_Org(Unformat_Org(mskRentOrgCode.Text))
   m_ORG_NAME = txtRentOrgName.Text
   m_CANCEL = False
   
   Call DoExit
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectData")
   err.Raise gErrhandler.LastErrNo, "SelectData", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False
   
   Dim eERR As Enum_ErrorType
   Dim cls As clsRenter
   Set cls = New clsRenter
   
   If Len(txtYear.Text) <> 4 Then
         If txtYear.Text = "" Then
            MsgBox GetMsg(Missing_Data, lblYear.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
         Else
            MsgBox GetMsg(Invalid_Data, lblYear.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
         End If
         mLock.UnlockUI
         If txtYear.Visible And txtYear.Enabled Then
            txtYear.SetFocus
         End If
         GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Org_Ex(mskRentOrgCode, txtRentOrgName, "ศูนย์ฯ ผู้ให้เช่า") Then
      mLock.UnlockUI
      If mskRentOrgCode.Visible And mskRentOrgCode.Enabled Then
         mskRentOrgCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
      
   If Not AccValidate_Date_FromTo_Ex(mskDate(0), mskDate(1), "วันที่เอกสาร", "วันที่เอกสารถึง", False, False, False, eERR) Then
         mLock.UnlockUI
         If eERR = ERR_TYPE_FROM Then
            If mskDate(0).Visible And mskDate(0).Enabled Then
               mskDate(0).SetFocus
            End If
         Else
            If mskDate(1).Visible And mskDate(1).Enabled Then
               mskDate(1).SetFocus
            End If
         End If
         GoTo BEFORE_EXIT
   End If
        
      If Not AccValidate_Renter_Ex(cboRenter, txtRenterCode, txtRenterName, "ผู้เช่า", cls, , False) Then
         mLock.UnlockUI
         If txtRenterCode.Visible And txtRenterCode.Enabled Then
            txtRenterCode.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   
   ValidateData = True

BEFORE_EXIT:
   Set cls = Nothing
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function LoadData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim pData(COL.C_COUNT) As String
   Dim i As Long
   Dim cls As clsPipeData
   
   Dim sBUDGET_YEAR As String
   Dim sSTEP_FLAG As String
   Dim sDOC_TYPE As String
   Dim sDOC_TYPE_NO As String
   Dim sDOC_NO As String
   Dim sDOC_TYPE_DATE_FROM As String
   Dim sDOC_TYPE_DATE_TO As String
   Dim sRENTER_TYPE As String
   Dim sRENTER_ID As String
   Dim sORG_CENTER As String
   Dim sORG_ID As String

   LoadData = False
   
   sBUDGET_YEAR = txtYear.Text
   sSTEP_FLAG = m_STEP_FLAG
   
   Select Case cboDocType.listindex
      Case 0
         sDOC_TYPE = DOC_TYPE_INV
      Case 1
         sDOC_TYPE = DOC_TYPE_DCC
      Case 2
         sDOC_TYPE = DOC_TYPE_ALL
   End Select
      
   sDOC_TYPE_NO = txtDocNO.Text
   sDOC_NO = txtBookNO.Text
   sDOC_TYPE_DATE_FROM = DateDMY2YMD(mskDate(0).Text)
   sDOC_TYPE_DATE_TO = DateDMY2YMD(mskDate(1).Text)
   sRENTER_TYPE = GetCboRenterTypeCode(cboRenter)
   sRENTER_ID = txtRenterCode.tag
   sORG_CENTER = gUser.ORG_CENTER
   sORG_ID = gUser.ORG_ID
   
   mCArray.Clear
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBUDGET_YEAR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "STEP_FLAG", sSTEP_FLAG) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_TYPE", sDOC_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CENTER", sORG_CENTER) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mskRentOrgCode.tag) Then GoTo BEFORE_EXIT
   
   If sDOC_TYPE_NO <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "DOC_TYPE_NO", sDOC_TYPE_NO) Then GoTo BEFORE_EXIT
   End If
   
   If sDOC_NO <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", sDOC_NO) Then GoTo BEFORE_EXIT
   End If
   
   If sDOC_TYPE_DATE_FROM <> gConstMskDate Then
      If Not SASDAddVar(gSaSc, pSASD, "DOC_DATE_FR", sDOC_TYPE_DATE_FROM) Then GoTo BEFORE_EXIT
   End If
   
   If sDOC_TYPE_DATE_TO <> gConstMskDate Then
      If Not SASDAddVar(gSaSc, pSASD, "DOC_DATE_TO", sDOC_TYPE_DATE_TO) Then GoTo BEFORE_EXIT
   End If
   
   If sRENTER_TYPE <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "RENTER_TYPE", sRENTER_TYPE) Then GoTo BEFORE_EXIT
   End If
   
   If sRENTER_ID <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "RENTER_ID", sRENTER_ID) Then GoTo BEFORE_EXIT
   End If

   If Not modUtil.CallService(gSaSc, "A2_LstInvoiceDn", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   RowCount = val(SASDGetValue(gSaSc, rcode, row_count))
   
   Set cls = New clsPipeData
   If Not cls.Init(gSaSc, ColumnPipe, RowCount, COL.C_COUNT, rcode) Then
      GoTo BEFORE_EXIT
   End If
   
   Call cls.SetValue(COL.C_INV_ID, "INV_ID")
   Call cls.SetValue(COL.C_DCC_ID, "DCC_ID")
   Call cls.SetValue(COL.C_INV_DOC_DATE, "INV_DOC_DATE")
   Call cls.SetValue(COL.C_INV_DOC_NO, "INV_DOC_NO")
   Call cls.SetValue(COL.C_DOC_NO, "DOC_NO")
   Call cls.SetValue(COL.C_DOC_DATE, "DOC_DATE")
   Call cls.SetValue(COL.C_RENTER_NAME, "RENTER_NAME")
   Call cls.SetValue(COL.C_INV_AMT, "INV_AMT")
   Call cls.SetValue(COL.C_PAY_AMT, "PAY_AMT")
   Call cls.SetValue(COL.C_REMAIN_AMT, "REMAIN_AMT")
   
   For i = 0 To RowCount - 1
      pData(COL.C_INV_ID) = cls.GetValue(COL.C_INV_ID)
      pData(COL.C_DCC_ID) = cls.GetValue(COL.C_DCC_ID)
      pData(COL.C_INV_DOC_DATE) = ThaiDate(cls.GetValue(COL.C_INV_DOC_DATE))
      pData(COL.C_INV_DOC_NO) = cls.GetValue(COL.C_INV_DOC_NO)
      pData(COL.C_DOC_NO) = cls.GetValue(COL.C_DOC_NO)
      pData(COL.C_DOC_DATE) = ThaiDate(cls.GetValue(COL.C_DOC_DATE))
      pData(COL.C_RENTER_NAME) = cls.GetValue(COL.C_RENTER_NAME)
      pData(COL.C_INV_AMT) = Format_Money(cls.GetValue(COL.C_INV_AMT))
      pData(COL.C_PAY_AMT) = Format_Money(cls.GetValue(COL.C_PAY_AMT))
      pData(COL.C_REMAIN_AMT) = Format_Money(cls.GetValue(COL.C_REMAIN_AMT))
      mCArray.Add pData
   Next i
   
   LoadData = True

BEFORE_EXIT:
   mCGridEx.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub cboDocStatus_Click()
On Error GoTo ErrHandle

   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboDocStatus_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboDocType_Click()
On Error GoTo ErrHandle

   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboDocType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboRenter_Click()
On Error GoTo ErrHandle

   Call ClearGrid
   
   txtRenterCode.tag = ""
   txtRenterCode.Text = ""
   txtRenterName.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboRenter_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClear_Click()
On Error GoTo ErrHandle

   Call ClearCondition
   Call ClearGrid
   
   If txtYear.Visible And txtYear.Enabled Then
      txtYear.SetFocus
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdRenter_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim cls As clsRenter
   Set cls = New clsRenter

   If Not OnCmdRenterClick(txtRenterCode, txtRenterName, cboRenter, cls) Then
      GoTo BEFORE_EXIT
   End If
   
   txtRenterCode.tag = cls.gRenterID

BEFORE_EXIT:
   Set cls = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdRenter_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdRentOrg_Click()
On Error GoTo ErrHandle
   
   Call OnCmdOrgClick(mskRentOrgCode, txtRentOrgName)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdRentOrg_Click")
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

   If Not ValidateData Then
      GoTo BEFORE_EXIT
   End If
   
   If Not LoadData Then
      mLock.UnlockUI
      cmdSelect.Enabled = False
      If txtYear.Visible And txtYear.Enabled Then
         txtYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   Else
      cmdSelect.Enabled = True
      mLock.UnlockUI
      If grdData.Visible And grdData.Enabled Then
         grdData.SetFocus
      End If
   End If
   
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

Private Sub cmdSelect_Click()
On Error GoTo ErrHandle

   Call SelectData
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSelect_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'==================================== Event ====================================

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New ClsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call initGrid
   Call SetProperty
   Call SetTabIndex
   Call InitData
   
   Call CenterForm(Me)
         
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   cmdSelect.Enabled = False
   If txtYear.Visible And txtYear.Enabled Then
      txtYear.SetFocus
   End If
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'==================================== Button ====================================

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
   
   Call SelectData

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

Private Sub mskDate_GotFocus(Index As Integer)
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskDate(Index))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskRentOrgCode_Change()
On Error GoTo ErrHandle
   
   txtRentOrgName.Text = ""
   mskRentOrgCode.tag = ""
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskRentOrgCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskRentOrgCode_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightMaskEdBox(mskRentOrgCode)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskRentOrgCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskRentOrgCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Set mClsRentOrg = New clsOrg
   If KeyAscii <> vbKeyReturn Then GoTo BEFORE_EXIT
   Call GetOrg_Acc(mClsRentOrg, mskRentOrgCode)
   txtRentOrgName.Text = mClsRentOrg.org_name
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskRentOrgCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtBookNO_Change()
On Error GoTo ErrHandle

   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBookNO_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtBookNO_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtBookNO)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBookNO_GotFocus")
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
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNO_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocNo_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtDocNO)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNO_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRenterCode_Change()
On Error GoTo ErrHandle
   
   Call ClearGrid
   txtRenterCode.tag = ""
   txtRenterName.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRenterCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRenterCode_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtRenterCode)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRenterCode_GotFocus")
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

   Dim cls As clsRenter
   Set cls = New clsRenter
   
   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   If txtRenterCode.Text = "" Then
      GoTo BEFORE_EXIT
   End If
   
   If Not AccGetRenter(cboRenter, txtRenterCode, txtRenterName, cls) Then
      GoTo BEFORE_EXIT
   End If
   
   txtRenterCode.tag = cls.gRenterID
   
   
BEFORE_EXIT:
   Set cls = Nothing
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

Private Sub txtYear_Change()
On Error GoTo ErrHandle

   Call ClearGrid
   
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
