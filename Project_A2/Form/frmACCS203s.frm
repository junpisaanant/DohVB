VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS203s 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาข้อมูลลูกหนี้อุบัติเหตุ [ACCS203s]"
   ClientHeight    =   5940
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   10410
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5940
   ScaleWidth      =   10410
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   5925
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   10380
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   2085
         Left            =   90
         TabIndex        =   4
         Top             =   90
         Width           =   10215
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   3
            Left            =   8235
            Style           =   1  'Graphical
            TabIndex        =   31
            TabStop         =   0   'False
            Top             =   1290
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   2
            Left            =   6435
            Style           =   1  'Graphical
            TabIndex        =   29
            TabStop         =   0   'False
            Top             =   1290
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   1
            Left            =   8235
            Style           =   1  'Graphical
            TabIndex        =   24
            TabStop         =   0   'False
            Top             =   960
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   0
            Left            =   6435
            Style           =   1  'Graphical
            TabIndex        =   21
            TabStop         =   0   'False
            Top             =   960
            Width           =   375
         End
         Begin VB.CommandButton cmdOrg 
            Caption         =   "..."
            Height          =   320
            Left            =   2535
            TabIndex        =   9
            Top             =   240
            Width           =   375
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   375
            Left            =   8790
            TabIndex        =   8
            Top             =   240
            Width           =   1335
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   375
            Left            =   8790
            TabIndex        =   7
            Top             =   720
            Width           =   1335
         End
         Begin VB.ComboBox cboStatus 
            Height          =   315
            Left            =   1800
            Style           =   2  'Dropdown List
            TabIndex        =   6
            Top             =   1680
            Width           =   1845
         End
         Begin MSMask.MaskEdBox mskOrg 
            Height          =   315
            Left            =   1800
            TabIndex        =   5
            Top             =   240
            Width           =   705
            _ExtentX        =   1244
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtLastName 
            Height          =   315
            Left            =   5310
            TabIndex        =   10
            Top             =   600
            Width           =   2175
            _ExtentX        =   3836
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
         Begin EMS.SmartTextBox txtName 
            Height          =   315
            Left            =   1800
            TabIndex        =   11
            Top             =   600
            Width           =   2175
            _ExtentX        =   3836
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
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Left            =   2940
            TabIndex        =   12
            TabStop         =   0   'False
            Top             =   240
            Width           =   4545
            _ExtentX        =   8017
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
         Begin EMS.SmartTextBox txtOweDocNo 
            Height          =   315
            Left            =   1800
            TabIndex        =   13
            Top             =   960
            Width           =   2175
            _ExtentX        =   3836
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
         Begin EMS.SmartTextBox txtInstalmentDocNo 
            Height          =   315
            Left            =   1800
            TabIndex        =   14
            Top             =   1320
            Width           =   2175
            _ExtentX        =   3836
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
            Height          =   300
            Index           =   0
            Left            =   5310
            TabIndex        =   22
            Top             =   960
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
            Left            =   7110
            TabIndex        =   25
            Top             =   960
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
            Index           =   2
            Left            =   5310
            TabIndex        =   30
            Top             =   1290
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
            Index           =   3
            Left            =   7110
            TabIndex        =   32
            Top             =   1290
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
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6885
            TabIndex        =   28
            Top             =   1290
            Width           =   180
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6885
            TabIndex        =   27
            Top             =   990
            Width           =   180
         End
         Begin VB.Label lblPaymentDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่เริ่มผ่อนชำระ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4020
            TabIndex        =   26
            Top             =   1290
            Width           =   1245
         End
         Begin VB.Label lblDueDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่ตั้งหนี้"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4545
            TabIndex        =   23
            Top             =   960
            Width           =   720
         End
         Begin VB.Label lblName 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "นามสกุลลูกหนี้"
            Height          =   195
            Left            =   4260
            TabIndex        =   20
            Top             =   600
            Width           =   1005
         End
         Begin VB.Label lblOrg 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ลูกหนี้ของหน่วยงาน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   375
            TabIndex        =   19
            Top             =   300
            Width           =   1365
         End
         Begin VB.Label lblCode 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ชื่อลูกหนี้"
            Height          =   195
            Left            =   1125
            TabIndex        =   18
            Top             =   600
            Width           =   615
         End
         Begin VB.Label lblStatus 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "สถานะลูกหนี้"
            Height          =   195
            Left            =   870
            TabIndex        =   17
            Top             =   1740
            Width           =   885
         End
         Begin VB.Label lblOweDocNo 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่หนังสือรับสภาพหนี้"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   90
            TabIndex        =   16
            Top             =   960
            Width           =   1650
         End
         Begin VB.Label lblInstalmentDocNo 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่สัญญาผ่อนชำระ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   300
            TabIndex        =   15
            Top             =   1320
            Width           =   1455
         End
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "ปิด"
         Height          =   375
         Left            =   8970
         TabIndex        =   2
         Top             =   5430
         Width           =   1335
      End
      Begin VB.CommandButton cmdSelect 
         Caption         =   "เลือก"
         Height          =   375
         Left            =   90
         TabIndex        =   1
         Top             =   5430
         Width           =   1335
      End
      Begin GridEX20.GridEX grdData 
         Height          =   3135
         Left            =   90
         TabIndex        =   3
         Top             =   2250
         Width           =   10215
         _ExtentX        =   18018
         _ExtentY        =   5530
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
         FormatStyle(1)  =   "frmACCS203s.frx":0000
         FormatStyle(2)  =   "frmACCS203s.frx":015C
         FormatStyle(3)  =   "frmACCS203s.frx":020C
         FormatStyle(4)  =   "frmACCS203s.frx":02C0
         FormatStyle(5)  =   "frmACCS203s.frx":0398
         FormatStyle(6)  =   "frmACCS203s.frx":0450
         FormatStyle(7)  =   "frmACCS203s.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS203s.frx":0550
      End
   End
End
Attribute VB_Name = "frmACCS203s"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmACCS203s"
Private Const SCREEN_ID = "ACCS203s"
Private Const TITLE_NAME = "ค้นหาข้อมูลลูกหนี้อุบัติเหตุ"

Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Private mLock As ClsLockUI
Private m_CANCEL As Boolean
Private m_DEBTOR_ID As String

Private Enum COL
   C_DEBTOR_NAME
   C_INDEBTED_DATE
   C_OWE_DOC_NO
   C_INSTALMENT_DOC_NO
   C_OWE_AMT
   C_PERIOD_QTY
   C_PAY_MONTH_AMT
   C_DEBTOR_STATUS
   C_CREATE_USER
   C_CREATE_DATETIME
   C_UPDATE_USER
   C_UPDATE_DATETIME
   C_DEBTOR_ID
   C_COUNT
End Enum

Public Property Get P_DEBTOR_ID() As String
   P_DEBTOR_ID = m_DEBTOR_ID
End Property

Public Property Get P_SELECT_CANCEL() As Boolean
   P_SELECT_CANCEL = m_CANCEL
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

   Dim obj As control
   
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      End If
      If TypeOf obj Is ComboBox Then
         obj.listindex = 0
      End If
   Next obj
      
   mskOrg.Text = Format_Org(gUser.org_fullcode)
   mskOrg.tag = gUser.ORG_ID
   txtOrgName.Text = gUser.org_name

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clearCondition")
   err.Raise gErrhandler.LastErrNo, "clearCondition", gErrhandler.LastErrMsg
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
   Call gErrhandler.LogError(MODULE_NAME, "clearGrid")
   err.Raise gErrhandler.LastErrNo, "clearGrid", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabindex()
On Error GoTo ErrHandle

   Dim Index As Integer
   
   Index = 0
   mskOrg.TabIndex = Index
   Index = Index + 1
   cmdOrg.TabIndex = Index
   Index = Index + 1
   txtOrgName.TabIndex = Index
   Index = Index + 1
   txtName.TabIndex = Index
   Index = Index + 1
   txtLastName.TabIndex = Index
   Index = Index + 1
   txtOweDocNo.TabIndex = Index
   Index = Index + 1
   mskDate(0).TabIndex = Index
   Index = Index + 1
   cmdDate(0).TabIndex = Index
   Index = Index + 1
   mskDate(1).TabIndex = Index
   Index = Index + 1
   cmdDate(1).TabIndex = Index
   Index = Index + 1
   txtInstalmentDocNo.TabIndex = Index
   Index = Index + 1
   mskDate(2).TabIndex = Index
   Index = Index + 1
   cmdDate(2).TabIndex = Index
   Index = Index + 1
   mskDate(3).TabIndex = Index
   Index = Index + 1
   cmdDate(3).TabIndex = Index
   Index = Index + 1
   cboStatus.TabIndex = Index
   Index = Index + 1
   cmdSearch.TabIndex = Index
   Index = Index + 1
   cmdClear.TabIndex = Index
   Index = Index + 1
   grdData.TabIndex = Index
   Index = Index + 1
   cmdSelect.TabIndex = Index
   Index = Index + 1
   cmdExit.TabIndex = Index
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub SetProperty()
On Error GoTo ErrHandle

   Dim i As Long

   mskOrg.Enabled = True
   mskOrg.TabStop = True
   cmdOrg.TabStop = True
   
   txtOrgName.Enabled = False
   txtOrgName.TabStop = False
   
   txtName.alignment = vbLeftJustify
   txtName.InputStyle = eNormal
   txtName.MaxLength = 40
   txtName.MaxValue = 0
   
   txtLastName.alignment = vbLeftJustify
   txtLastName.InputStyle = eNormal
   txtLastName.MaxLength = 40
   txtLastName.MaxValue = 0
   
   txtOweDocNo.Enabled = True
   txtOweDocNo.TabStop = True
   txtOweDocNo.InputStyle = eNormal
   txtOweDocNo.alignment = vbLeftJustify
   txtOweDocNo.MaxLength = 50
   txtOweDocNo.MaxValue = 0
   
   For i = 0 To mskDate.count - 1
      mskDate(i).TabStop = True
      cmdDate(i).TabStop = True
      cmdDate(i).Picture = LoadResPicture("CALENDAR", 0)
   Next i
   
   txtInstalmentDocNo.Enabled = True
   txtInstalmentDocNo.TabStop = True
   txtInstalmentDocNo.InputStyle = eNormal
   txtInstalmentDocNo.alignment = vbLeftJustify
   txtInstalmentDocNo.MaxLength = 50
   txtInstalmentDocNo.MaxValue = 0
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetProperty")
   err.Raise gErrhandler.LastErrNo, "SetProperty", gErrhandler.LastErrMsg
End Sub

Private Sub InitData()
On Error GoTo ErrHandle

   Call InitForm_Style(Me, True, True, True)
   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"

   m_CANCEL = True
   
   cboStatus.Clear
   cboStatus.AddItem "ทั้งหมด"
   cboStatus.AddItem "พ้นสภาพหนี้"
   cboStatus.AddItem "ค้างชำระ"
   
   cboStatus.listindex = 0
   
   mskOrg.Text = Format_Org(gUser.org_fullcode)
   mskOrg.tag = gUser.ORG_ID
   txtOrgName.Text = gUser.org_name
   
   If gUser.IsOrgCenter Then
      mskOrg.Enabled = True
      cmdOrg.Enabled = True
   Else
      mskOrg.Enabled = False
      cmdOrg.Enabled = False
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "initData")
   err.Raise gErrhandler.LastErrNo, "initData", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อลูกหนี้", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ตั้งหนี้", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่หนังสือรับสภาพหนี้", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่สัญญาผ่อนชำระ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ตั้งหนี้", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนงวด", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ผ่อนชำระต่องวด", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะลูกหนี้", 3, jgexAlignLeft)
      
   m_TotalWidth = 18
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   
   Call mCArray.Init(COL.C_COUNT)
      
   Call mCGridEx.InitObject(grdData, mCArray, , False)


   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False
   
   Dim eERR As Enum_ErrorType
   
   If Not AccValidate_Org_Ex(mskOrg, txtOrgName, lblOrg.Caption, False) Then
      mLock.UnlockUI
      If mskOrg.Visible And mskOrg.Enabled Then
         mskOrg.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date_FromTo_Ex(mskDate(0), mskDate(1), lblDueDate.Caption, lblDueDate.Caption & " (ถึง)", False, False, False, eERR) Then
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
   
   If Not AccValidate_Date_FromTo_Ex(mskDate(2), mskDate(3), lblPaymentDate.Caption, lblPaymentDate.Caption & " (ถึง)", , , , eERR) Then
      mLock.UnlockUI
      If eERR = ERR_TYPE_FROM Then
         If mskDate(2).Visible And mskDate(2).Enabled Then
            mskDate(2).SetFocus
         End If
      Else
         If mskDate(3).Visible And mskDate(3).Enabled Then
            mskDate(3).SetFocus
         End If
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

Private Function LoadData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim pData(COL.C_COUNT) As String
   Dim i As Long
   Dim cls As clsPipeData
   
   Dim sORG_ID As String
   Dim sFIRST_NAME As String
   Dim sLAST_NAME As String
   Dim sDEBTOR_STATUS As String
   Dim sOWE_DOC_NO As String
   Dim sINSTALMENT_DOC_NO As String
   Dim sINDEBTED_DATE_FR As String
   Dim sINDEBTED_DATE_TO As String
   Dim sSTART_PDATE_FR As String
   Dim sSTART_PDATE_TO As String

   LoadData = False

   mCArray.Clear
   
   sORG_ID = mskOrg.tag
   sFIRST_NAME = txtName.Text
   sLAST_NAME = txtLastName.Text
   
   Select Case cboStatus.listindex
      Case 0
         sDEBTOR_STATUS = ""
      Case 1
         sDEBTOR_STATUS = "N"
      Case 2
         sDEBTOR_STATUS = "Y"
   End Select
   
   sOWE_DOC_NO = txtOweDocNo.Text
   sINSTALMENT_DOC_NO = txtInstalmentDocNo.Text
   sINDEBTED_DATE_FR = DateDMY2YMD(mskDate(0).Text)
   sINDEBTED_DATE_TO = DateDMY2YMD(mskDate(1).Text)
   sSTART_PDATE_FR = DateDMY2YMD(mskDate(2).Text)
   sSTART_PDATE_TO = DateDMY2YMD(mskDate(3).Text)

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", sORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FIRST_NAME", sFIRST_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "LAST_NAME", sLAST_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DEBTOR_STATUS", sDEBTOR_STATUS) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "OWE_DOC_NO", sOWE_DOC_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "INSTALMENT_DOC_NO", sINSTALMENT_DOC_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "INDEBTED_DATE_FR", sINDEBTED_DATE_FR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "INDEBTED_DATE_TO", sINDEBTED_DATE_TO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "START_PDATE_FR", sSTART_PDATE_FR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "START_PDATE_TO", sSTART_PDATE_TO) Then GoTo BEFORE_EXIT
               
   If Not modUtil.CallService(gSaSc, "A2_LstFatalityDebtor", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT


   RowCount = val(SASDGetValue(gSaSc, rcode, row_count))
   Set cls = New clsPipeData

   Call cls.Init(gSaSc, ColumnPipe, RowCount, COL.C_COUNT, rcode)
   Call cls.SetValue(COL.C_DEBTOR_NAME, "DEBTOR_NAME")
   Call cls.SetValue(COL.C_INDEBTED_DATE, "INDEBTED_DATE")
   Call cls.SetValue(COL.C_OWE_DOC_NO, "OWE_DOC_NO")
   Call cls.SetValue(COL.C_INSTALMENT_DOC_NO, "INSTALMENT_DOC_NO")
   Call cls.SetValue(COL.C_OWE_AMT, "OWE_AMT")
   Call cls.SetValue(COL.C_PERIOD_QTY, "PERIOD_QTY")
   Call cls.SetValue(COL.C_PAY_MONTH_AMT, "PAY_MONTH_AMT")
   Call cls.SetValue(COL.C_DEBTOR_STATUS, "STATUS")
   Call cls.SetValue(COL.C_CREATE_USER, "CREATE_USER")
   Call cls.SetValue(COL.C_CREATE_DATETIME, "CREATE_DATETIME")
   Call cls.SetValue(COL.C_UPDATE_USER, "UPDATE_USER")
   Call cls.SetValue(COL.C_UPDATE_DATETIME, "UPDATE_DATETIME")
   Call cls.SetValue(COL.C_DEBTOR_ID, "DEBTOR_ID")
   
   For i = 0 To RowCount - 1
      pData(COL.C_DEBTOR_NAME) = cls.GetValue(COL.C_DEBTOR_NAME)
      pData(COL.C_INDEBTED_DATE) = ThaiDate(cls.GetValue(COL.C_INDEBTED_DATE))
      pData(COL.C_OWE_DOC_NO) = cls.GetValue(COL.C_OWE_DOC_NO)
      pData(COL.C_INSTALMENT_DOC_NO) = cls.GetValue(COL.C_INSTALMENT_DOC_NO)
      pData(COL.C_OWE_AMT) = Format_Money(cls.GetValue(COL.C_OWE_AMT))
      pData(COL.C_PERIOD_QTY) = cls.GetValue(COL.C_PERIOD_QTY)
      pData(COL.C_PAY_MONTH_AMT) = Format_Money(cls.GetValue(COL.C_PAY_MONTH_AMT))
      pData(COL.C_DEBTOR_STATUS) = cls.GetValue(COL.C_DEBTOR_STATUS)
      pData(COL.C_CREATE_USER) = cls.GetValue(COL.C_CREATE_USER)
      pData(COL.C_CREATE_DATETIME) = ThaiDate(cls.GetValue(COL.C_CREATE_DATETIME))
      pData(COL.C_UPDATE_USER) = cls.GetValue(COL.C_UPDATE_USER)
      pData(COL.C_UPDATE_DATETIME) = ThaiDate(cls.GetValue(COL.C_UPDATE_DATETIME))
      pData(COL.C_DEBTOR_ID) = cls.GetValue(COL.C_DEBTOR_ID)
      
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

Private Sub SelectData()
On Error GoTo ErrHandle

   If Not mCArray.ItemCount > 0 Then
      GoTo BEFORE_EXIT
   End If
   If Not grdData.row > 0 Then
      GoTo BEFORE_EXIT
   End If
   
   m_DEBTOR_ID = mCArray(grdData.row, COL.C_DEBTOR_ID)
   m_CANCEL = False
   Call DoExit

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectData")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboStatus_Click()
On Error GoTo ErrHandle

   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboStatus_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClear_Click()
On Error GoTo ErrHandle

   Call ClearCondition

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle

   Call ClickCalendar(mskDate(Index))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Click")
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
      cmdSelect.Enabled = False
   Else
      cmdSelect.Enabled = True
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
   Call SetTabindex
   Call InitData

   Call CenterForm(Me)
   mLock.UnlockUI
   If mskOrg.Visible And mskOrg.Enabled Then
      mskOrg.SetFocus
   End If
   cmdSelect.Enabled = False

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

'==================================== Button ====================================

Private Sub cmdOrg_Click()
On Error GoTo ErrHandle
   
   Dim cls As clsOrg
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set cls = New clsOrg
   
   If Not OnCmdOrgClick(mskOrg, txtOrgName, cls) Then
      GoTo BEFORE_EXIT
   End If
   
   mskOrg.Text = cls.org_fullcode
   mskOrg.tag = cls.ORG_ID
   txtOrgName.Text = cls.org_name
   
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

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

   m_CANCEL = True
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

Private Sub mskOrg_Change()
On Error GoTo ErrHandle

   Call ClearGrid
   mskOrg.tag = ""
   txtOrgName.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_Change")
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

   Dim cls As clsOrg
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> 13 Then
      GoTo BEFORE_EXIT
   End If
   
   If Not GetOrg_Acc(cls, mskOrg) Then
      GoTo BEFORE_EXIT
   End If
   
   mskOrg.Text = cls.org_fullcode
   mskOrg.tag = cls.ORG_ID
   txtOrgName.Text = cls.org_name
   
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

Private Sub txtInstalmentDocNo_Change()
On Error GoTo ErrHandle

   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtInstalmentDocNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtInstalmentDocNo_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtInstalmentDocNo)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtInstalmentDocNo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtLastName_Change()
On Error GoTo ErrHandle

   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtLastName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtLastName_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtLastName)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtLastName_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtName_Change()
On Error GoTo ErrHandle

   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtName_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtName)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtName_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtOweDocNo_Change()
On Error GoTo ErrHandle

   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtOweDocNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtOweDocNo_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtOweDocNo)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtOweDocNo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
