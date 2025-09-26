VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS204s 
   BackColor       =   &H80000014&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาข้อมูลวงเงินงบประมาณค่าเช่า [ACCS204s]"
   ClientHeight    =   5940
   ClientLeft      =   105
   ClientTop       =   675
   ClientWidth     =   10200
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5940
   ScaleWidth      =   10200
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   5925
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   10200
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   1215
         Left            =   105
         TabIndex        =   3
         Top             =   60
         Width           =   9975
         Begin VB.ComboBox cboRenter 
            Height          =   315
            Left            =   1725
            Style           =   2  'Dropdown List
            TabIndex        =   16
            Top             =   270
            Width           =   1635
         End
         Begin EMS.SmartTextBox txtRenter 
            Height          =   315
            Left            =   3375
            TabIndex        =   15
            Top             =   270
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin EMS.SmartTextBox txtYear 
            Height          =   315
            Left            =   1725
            TabIndex        =   14
            Top             =   630
            Width           =   645
            _ExtentX        =   1138
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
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
         Begin VB.CommandButton cmdRenter 
            Caption         =   "..."
            Height          =   320
            Left            =   4050
            TabIndex        =   6
            Top             =   270
            Width           =   375
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   375
            Left            =   8460
            TabIndex        =   5
            Top             =   240
            Width           =   1335
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   375
            Left            =   8460
            TabIndex        =   4
            Top             =   660
            Width           =   1335
         End
         Begin EMS.SmartTextBox txtAmt 
            Height          =   315
            Left            =   4755
            TabIndex        =   7
            Top             =   630
            Width           =   2175
            _ExtentX        =   3836
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   2
            MaxValue        =   9999999999999.99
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
         Begin EMS.SmartTextBox txtRenterName 
            Height          =   315
            Left            =   4440
            TabIndex        =   8
            TabStop         =   0   'False
            Top             =   270
            Width           =   3795
            _ExtentX        =   6694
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
         Begin VB.Label Label1 
            BackColor       =   &H00FFFFFF&
            Caption         =   "บาท"
            Height          =   195
            Left            =   6990
            TabIndex        =   13
            Top             =   630
            Width           =   435
         End
         Begin VB.Label lblPeriod 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "จำนวนวงเงินงบประมาณรวม"
            Height          =   195
            Left            =   2700
            TabIndex        =   11
            Top             =   630
            Width           =   2010
         End
         Begin VB.Label lblDivision 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ผู้เช่า"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1305
            TabIndex        =   10
            Top             =   330
            Width           =   360
         End
         Begin VB.Label lblYear 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ปีงบประมาณ"
            Height          =   195
            Left            =   795
            TabIndex        =   9
            Top             =   630
            Width           =   870
         End
      End
      Begin VB.CommandButton cmdSelect 
         Caption         =   "เลือก"
         Height          =   375
         Left            =   105
         TabIndex        =   2
         Top             =   5490
         Width           =   1335
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "ปิด"
         Height          =   375
         Left            =   8760
         TabIndex        =   1
         Top             =   5490
         Width           =   1335
      End
      Begin GridEX20.GridEX grdData 
         Height          =   4080
         Left            =   105
         TabIndex        =   12
         Top             =   1350
         Width           =   9990
         _ExtentX        =   17621
         _ExtentY        =   7197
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
         FormatStyle(1)  =   "frmACCS204s.frx":0000
         FormatStyle(2)  =   "frmACCS204s.frx":015C
         FormatStyle(3)  =   "frmACCS204s.frx":020C
         FormatStyle(4)  =   "frmACCS204s.frx":02C0
         FormatStyle(5)  =   "frmACCS204s.frx":0398
         FormatStyle(6)  =   "frmACCS204s.frx":0450
         FormatStyle(7)  =   "frmACCS204s.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS204s.frx":0550
      End
   End
End
Attribute VB_Name = "frmACCS204s"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmACCS204s"
Private Const SCREEN_ID = "ACCS204s"
Private Const TITLE_NAME = "ค้นหาข้อมูลการบันทึกวงเงินงบประมาณค่าเช่า"

Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Private mLock As ClsLockUI

Private m_CANCEL As Boolean
Private m_OPTION_STATUS As Boolean
Private m_DR_FNC_AMT_ID As String

Private Enum COL
   C_BUDGET_YEAR
   C_RENTER_CODE
   C_RENTER_FIRST_NAME
   C_DR_FNC_AMT
   C_RENTER_TITLE_NAME
   C_RENTER_LAST_NAME
   C_DR_FNC_AMT_ID
   C_COUNT
End Enum

Public Property Get P_DR_FNC_AMT_ID() As String
   P_DR_FNC_AMT_ID = m_DR_FNC_AMT_ID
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

   txtRenter.Text = ""
   txtRenter.tag = ""
   txtRenterName.Text = ""
   txtYear.Text = ""
   txtAmt.Text = ""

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
      mCGridEX.Rebind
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

   cboRenter.Enabled = False
   cboRenter.TabStop = False
   
   txtRenter.Enabled = True
   txtRenter.TabStop = True
   
   cmdRenter.Enabled = True
   cmdRenter.TabStop = True
   
   txtRenterName.Enabled = False
   txtRenterName.TabStop = False
   
   txtYear.Enabled = True
   txtYear.TabStop = True
   txtYear.alignment = vbCenter
   txtYear.InputStyle = eNumberOnly
   txtYear.MaxLength = 4
   txtYear.MaxValue = 0
   
   txtAmt.Enabled = True
   txtAmt.TabStop = True
   txtAmt.alignment = vbRightJustify
   txtAmt.InputStyle = eCurrency
   txtAmt.MaxLength = 0
   txtAmt.MaxValue = 100000000000000#
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetProperty")
   err.Raise gErrhandler.LastErrNo, "SetProperty", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabindex()
On Error GoTo ErrHandle

   Dim index As Integer
   
   index = 0
   txtRenter.TabIndex = index
   index = index + 1
   cmdRenter.TabIndex = index
   index = index + 1
   txtYear.TabIndex = index
   index = index + 1
   txtAmt.TabIndex = index
   index = index + 1
   cmdSearch.TabIndex = index
   index = index + 1
   cmdClear.TabIndex = index
   index = index + 1
   grdData.TabIndex = index
   index = index + 1
   cmdSelect.TabIndex = index
   index = index + 1
   cmdExit.TabIndex = index

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub InitData()
On Error GoTo ErrHandle

   Call InitForm_Style(Me, True, True, True)
   
   cboRenter.Clear
   cboRenter.AddItem "กรมทางหลวง"
   cboRenter.AddItem "หน่วยงานราชการอื่น"
   cboRenter.AddItem "เอกชนนิติบุคคล"
   cboRenter.AddItem "บุคคลธรรมดา"
   
   cboRenter.listindex = 0

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "initData")
   err.Raise gErrhandler.LastErrNo, "initData", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False
   
   If Not AccValidate_Renter_Ex(cboRenter, txtRenter, txtRenterName, "ผู้เช่า", , , False) Then
      mLock.UnlockUI
      If txtRenter.Visible And txtRenter.Enabled Then
         txtRenter.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_BudgetYear(txtYear.Text, , False) Then
      mLock.UnlockUI
      If txtYear.Visible And txtYear.Enabled Then
         txtYear.SetFocus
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
   
   Dim sRENTER_ID As String
   Dim sBUDGET_YEAR As String
   Dim sDR_FNC_AMT As String
   
   LoadData = False

   mCArray.Clear
   
   sRENTER_ID = txtRenter.tag
   sBUDGET_YEAR = txtYear.Text
   
   If txtAmt.Text <> "" Then
      sDR_FNC_AMT = Unformat_Money(txtAmt.Text)
   End If
 
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If sRENTER_ID <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "RENTER_ID", sRENTER_ID) Then GoTo BEFORE_EXIT
   End If
   
   If sBUDGET_YEAR <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBUDGET_YEAR) Then GoTo BEFORE_EXIT
   End If
   
   If sDR_FNC_AMT <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "DR_FNC_AMT", sDR_FNC_AMT) Then GoTo BEFORE_EXIT
   End If
                  
   If Not modUtil.CallService(gSaSc, "A2_LstDRFinancialAmt", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT


   RowCount = val(SASDGetValue(gSaSc, rcode, ROW_COUNT))
   Set cls = New clsPipeData
   
   Call cls.Init(gSaSc, columnpipe, RowCount, COL.C_COUNT, rcode)
   
   Call cls.SetValue(COL.C_BUDGET_YEAR, "BUDGET_YEAR")
   Call cls.SetValue(COL.C_RENTER_CODE, "RENTER_CODE")
   Call cls.SetValue(COL.C_RENTER_FIRST_NAME, "RENTER_FIRST_NAME")
   Call cls.SetValue(COL.C_DR_FNC_AMT, "DR_FNC_AMT")
   Call cls.SetValue(COL.C_RENTER_TITLE_NAME, "RENTER_TITLE_NAME")
   Call cls.SetValue(COL.C_RENTER_LAST_NAME, "RENTER_LAST_NAME")
   Call cls.SetValue(COL.C_DR_FNC_AMT_ID, "DR_FNC_AMT_ID")
   
   For i = 0 To RowCount - 1
      pData(COL.C_BUDGET_YEAR) = cls.GetValue(COL.C_BUDGET_YEAR)
      pData(COL.C_RENTER_CODE) = cls.GetValue(COL.C_RENTER_CODE)
      pData(COL.C_RENTER_FIRST_NAME) = cls.GetValue(COL.C_RENTER_FIRST_NAME)
      pData(COL.C_DR_FNC_AMT) = Format_Money(cls.GetValue(COL.C_DR_FNC_AMT))
      pData(COL.C_RENTER_TITLE_NAME) = cls.GetValue(COL.C_RENTER_TITLE_NAME)
      pData(COL.C_RENTER_LAST_NAME) = cls.GetValue(COL.C_RENTER_LAST_NAME)
      pData(COL.C_DR_FNC_AMT_ID) = cls.GetValue(COL.C_DR_FNC_AMT_ID)
   
      mCArray.Add pData
   Next i

   LoadData = True

BEFORE_EXIT:
   mCGridEX.Rebind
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
   
   m_DR_FNC_AMT_ID = mCArray(grdData.row, COL.C_DR_FNC_AMT_ID)
   m_CANCEL = False
   Call DoExit

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectData")
   err.Raise gErrhandler.LastErrNo, "SelectData", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบประมาณ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสผู้เช่า", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อผู้เช่า", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนวงเงินงบประมาณรวม", 3, jgexAlignRight)
       
   m_TotalWidth = 13
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   Call mCArray.Init(COL.C_COUNT)
      
   Call mCGridEX.InitObject(grdData, mCArray, , False)

   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub cmdClear_Click()
On Error GoTo ErrHandle

   Call ClearCondition
   Call ClearGrid
   
   If txtRenter.Visible And txtRenter.Enabled Then
      txtRenter.SetFocus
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
   
   Dim frm As frmACCL003
   Set frm = New frmACCL003
   
   frm.LOCK_CBO = False
   frm.RENTER_TYPE = RENTER_TYPE_CODE_A
   
   Load frm
   frm.Show vbModal
   
   If Not frm.Cancel Then
      txtRenter.Text = frm.renter_code
      txtRenter.tag = frm.renter_id
      txtRenterName.Text = frm.RENTER_NAME
   End If
   
   Unload frm

BEFORE_EXIT:
   Set frm = Nothing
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

   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   
   Call initGrid
   Call SetProperty
   Call SetTabindex
   Call InitData

   m_CANCEL = True
   Call CenterForm(Me)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   cmdSelect.Enabled = False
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

Private Sub txtAmt_Change()
On Error GoTo ErrHandle

   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAmt_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAmt_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtAmt)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAmt_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRenter_Change()
On Error GoTo ErrHandle
   
   txtRenter.tag = ""
   txtRenterName.Text = ""
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRenter_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRenter_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtRenter)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRenter_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRenter_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   Dim cls As clsRenter
   
   If Not AccGetRenter(cboRenter, txtRenter, txtRenterName, cls) Then
      GoTo BEFORE_EXIT
   End If
   
   txtRenter.tag = cls.gRenterID

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtRenter_KeyPress")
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
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_Click")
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
