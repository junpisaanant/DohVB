VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS507c 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหารายการการลงบัญชี [ACCS510s]"
   ClientHeight    =   6345
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   9870
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6345
   ScaleWidth      =   9870
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   5775
      Left            =   0
      TabIndex        =   12
      Top             =   0
      Width           =   9825
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   1815
         Left            =   90
         TabIndex        =   13
         Top             =   60
         Width           =   9720
         Begin VB.ComboBox cboCategory 
            Height          =   315
            Left            =   1590
            Style           =   2  'Dropdown List
            TabIndex        =   6
            Top             =   1380
            Width           =   2175
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   345
            Left            =   8355
            TabIndex        =   8
            Top             =   660
            Width           =   1215
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   345
            Left            =   8355
            TabIndex        =   7
            Top             =   300
            Width           =   1215
         End
         Begin VB.CommandButton cmdReport 
            Caption         =   "..."
            Height          =   330
            Left            =   2460
            TabIndex        =   2
            Top             =   645
            Width           =   375
         End
         Begin EMS.SmartTextBox txtReportName 
            Height          =   315
            Left            =   2865
            TabIndex        =   3
            TabStop         =   0   'False
            Top             =   660
            Width           =   5355
            _ExtentX        =   9446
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
         Begin EMS.SmartTextBox txtReportCode 
            Height          =   315
            Left            =   1620
            TabIndex        =   1
            Top             =   660
            Width           =   795
            _ExtentX        =   1402
            _ExtentY        =   556
            Alignment       =   2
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
         Begin EMS.SmartTextBox txtYear 
            Height          =   315
            Left            =   1620
            TabIndex        =   0
            Top             =   300
            Width           =   720
            _ExtentX        =   1270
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
         Begin EMS.SmartTextBox txtFncBudgetName 
            Height          =   315
            Left            =   3750
            TabIndex        =   5
            Top             =   1020
            Width           =   4485
            _ExtentX        =   7911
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
         Begin EMS.SmartTextBox txtFncBudgetCode 
            Height          =   315
            Left            =   1620
            TabIndex        =   4
            Top             =   1020
            Width           =   705
            _ExtentX        =   1244
            _ExtentY        =   556
            Alignment       =   2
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
         Begin VB.Label lblCategory 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "หมวดบัญชี"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   780
            TabIndex        =   18
            Top             =   1380
            Width           =   750
         End
         Begin VB.Label lblFncBudgetName 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อประเภทรายการ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   2100
            TabIndex        =   17
            Top             =   1050
            Width           =   1590
         End
         Begin VB.Label lblFncBudgetCode 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสประเภทรายการ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   150
            TabIndex        =   16
            Top             =   1050
            Width           =   1380
         End
         Begin VB.Label lblRepoerCode 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ประเภทรายงาน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   435
            TabIndex        =   15
            Top             =   705
            Width           =   1095
         End
         Begin VB.Label lblYear 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ปีงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   660
            TabIndex        =   14
            Top             =   360
            Width           =   870
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   3855
         Left            =   75
         TabIndex        =   9
         Top             =   1890
         Width           =   9720
         _ExtentX        =   17145
         _ExtentY        =   6800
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
         FormatStyle(1)  =   "frmACCS507c.frx":0000
         FormatStyle(2)  =   "frmACCS507c.frx":015C
         FormatStyle(3)  =   "frmACCS507c.frx":020C
         FormatStyle(4)  =   "frmACCS507c.frx":02C0
         FormatStyle(5)  =   "frmACCS507c.frx":0398
         FormatStyle(6)  =   "frmACCS507c.frx":0450
         FormatStyle(7)  =   "frmACCS507c.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS507c.frx":0550
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   8610
      TabIndex        =   11
      Top             =   5850
      Width           =   1215
   End
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Enabled         =   0   'False
      Height          =   375
      Left            =   60
      TabIndex        =   10
      Top             =   5850
      Width           =   1215
   End
End
Attribute VB_Name = "frmACCS507c"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmACCS507c"
Private Const SCREEN_ID = "ACCS507c"
Private Const TITLE_NAME = "ข้อมูลรายการที่ใช้ในการแสดงงบ"
Private mLock As clsLockUI

Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Private mCArrayCbo As CgrdArray
Private cpyData() As String
Private mServiceOption As String

Private m_Cancel As Boolean
Public Property Get BUDGET_YEAR() As String
   BUDGET_YEAR = Trim$(txtYear.Text)
End Property
Public Property Get CPY_DATA() As String()
   CPY_DATA = cpyData
End Property
Public Property Get Cancel() As Boolean
   Cancel = m_Cancel
End Property

Public Property Let SERVICE_OPTION(valu As String)
   mServiceOption = valu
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

Private Sub ClearField()
On Error GoTo ErrHandle

   Dim obj As control
   
   For Each obj In Me
      Call ClearControlData(obj)
   Next obj
   
   Call ClearGrid
   cmdSelect.Enabled = False
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle

   If grdData.Rowcount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False
   Dim cls As clsOrg
   Set cls = New clsOrg

   
   If Len(Trim$(txtYear.Text)) <> 4 Then
      If Trim$(txtYear.Text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblYear.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      Else
         Call GetResMsg(0, GetMsg(Invalid_Data, lblYear.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      End If
      mLock.UnlockUI
      If txtYear.Visible And txtYear.Enabled Then txtYear.SetFocus
      GoTo BEFORE_EXIT
   End If
  
     
   If txtReportCode.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblRepoerCode.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtReportCode.Enabled Then txtReportCode.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Len(txtReportCode.Text) <> 7 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblRepoerCode.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtReportName.Enabled Then txtReportName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   ValidateData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function


Private Function LoadData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim i As Long
   Dim cls As clsPipeData
   Dim pData(COL_CPY.count) As String
      
   LoadData = False
   
   mCArray.Clear
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
      
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", mServiceOption) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REPORT_CODE", Trim$(txtReportCode.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FNC_BUDGET_CODE", Trim$(txtFncBudgetCode.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FNC_BUDGET_NAME", Trim$(txtFncBudgetName.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ACC_CATEGORY_ID", GetCategoryId(cboCategory)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", Trim$(txtYear.Text)) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "A5_LstFBForCopy", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   Rowcount = val(SASDGetValue(gSaSc, rcode, row_count))
   
   Set cls = New clsPipeData
   Call cls.Init(gSaSc, columnpipe, Rowcount, COL_CPY.count, rcode)
      
   Call cls.SetValue(COL_CPY.FNC_BUDGET_CODE, "FNC_BUDGET_CODE")
   Call cls.SetValue(COL_CPY.FNC_BUDGET_NAME, "FNC_BUDGET_NAME")
   Call cls.SetValue(COL_CPY.FNC_BUDGET_ID, "FNC_BUDGET_ID")
   Call cls.SetValue(COL_CPY.ACC_CATEGORY_ID, "ACC_CATEGORY_ID")
   Call cls.SetValue(COL_CPY.Status, "STATUS")
   Call cls.SetValue(COL_CPY.FNC_TYPE, "FNC_TYPE")
   Call cls.SetValue(COL_CPY.FNC_TAB, "FNC_TAB")
   Call cls.SetValue(COL_CPY.Remark, "REMARK")
   Call cls.SetValue(COL_CPY.UNDERLINE_FLAG, "UNDERLINE_FLAG")
   Call cls.SetValue(COL_CPY.BOLD_FLAG, "BOLD_FLAG")

   For i = 0 To Rowcount - 1
      pData(COL_CPY.FNC_BUDGET_CODE) = cls.GetValue(COL_CPY.FNC_BUDGET_CODE)
      pData(COL_CPY.FNC_BUDGET_NAME) = cls.GetValue(COL_CPY.FNC_BUDGET_NAME)
      pData(COL_CPY.FNC_BUDGET_ID) = cls.GetValue(COL_CPY.FNC_BUDGET_ID)
      pData(COL_CPY.ACC_CATEGORY_ID) = cls.GetValue(COL_CPY.ACC_CATEGORY_ID)
      pData(COL_CPY.Status) = cls.GetValue(COL_CPY.Status)
      pData(COL_CPY.FNC_TYPE) = cls.GetValue(COL_CPY.FNC_TYPE)
      pData(COL_CPY.FNC_TAB) = cls.GetValue(COL_CPY.FNC_TAB)
      pData(COL_CPY.Remark) = cls.GetValue(COL_CPY.Remark)
      pData(COL_CPY.UNDERLINE_FLAG) = cls.GetValue(COL_CPY.UNDERLINE_FLAG)
      pData(COL_CPY.BOLD_FLAG) = cls.GetValue(COL_CPY.BOLD_FLAG)
      mCArray.Add pData
   Next i
   
   LoadData = True
   cmdSelect.Enabled = True
BEFORE_EXIT:
   mCGridEX.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function


Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, True, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสรายการ ", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อรายการ", 5, jgexAlignLeft)

   m_TotalWidth = 8
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)

   Call mCArray.Init(COL_CPY.count)

   Call mCGridEX.InitObject(grdData, mCArray, , False)


   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub cboCategory_Change()
On Error GoTo ErrHandle

   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboCategory_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboCategory_Click()

   Call ClearGrid
End Sub

Private Sub cmdClear_Click()
On Error GoTo ErrHandle

   Call ClearField
   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdReport_Click()
On Error GoTo ErrHandle


   Dim frm As frmACCS507r
   Set frm = New frmACCS507r
   
   Load frm
   frm.Show vbModal
   
   If frm.Cancel Then GoTo BEFORE_EXIT
   
   txtReportCode.Text = frm.REP_CODE
   txtReportName.Text = frm.REP_NAME
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdReport_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If Not ValidateData Then GoTo BEFORE_EXIT
   Call LoadData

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

   Call SeleteData

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSelect_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   If Not mLock.lockUI Then
      Exit Sub
   End If
   Me.Caption = TITLE_NAME & " [" & SCREEN_ID & "]"
   Set mCArrayCbo = New CgrdArray
   Call InitForm_Style(Me, True, True, True)
   Call LoadComboCategory(cboCategory)
   Call initGrid

   Call CenterForm(Me)
   Call ClearField
   m_Cancel = True
   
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

   m_Cancel = True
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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   
   Set mLock = Nothing
   Set mCGridEX = Nothing
   Set mCArray = Nothing
   Set mCArrayCbo = Nothing
   Set frmACCS510s = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Function SeleteData()
On Error GoTo ErrHandle

Dim row As Long
ReDim cpyData(COL_CPY.count) As String
   If mCArray.ItemCount <= 0 Then GoTo BEFORE_EXIT
   row = grdData.row
   cpyData(COL_CPY.FNC_BUDGET_CODE) = mCArray(row, COL_CPY.FNC_BUDGET_CODE)
   cpyData(COL_CPY.ACC_CATEGORY_ID) = mCArray(row, COL_CPY.ACC_CATEGORY_ID)
   cpyData(COL_CPY.FNC_BUDGET_NAME) = mCArray(row, COL_CPY.FNC_BUDGET_NAME)
   cpyData(COL_CPY.FNC_BUDGET_ID) = mCArray(row, COL_CPY.FNC_BUDGET_ID)
   cpyData(COL_CPY.Status) = mCArray(row, COL_CPY.Status)
   cpyData(COL_CPY.FNC_TYPE) = mCArray(row, COL_CPY.FNC_TYPE)
   cpyData(COL_CPY.FNC_TAB) = mCArray(row, COL_CPY.FNC_TAB)
   cpyData(COL_CPY.Remark) = mCArray(row, COL_CPY.Remark)
   cpyData(COL_CPY.UNDERLINE_FLAG) = mCArray(row, COL_CPY.UNDERLINE_FLAG)
   cpyData(COL_CPY.BOLD_FLAG) = mCArray(row, COL_CPY.BOLD_FLAG)
   
   m_Cancel = False
   Me.Hide
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SeleteData")
   Err.Raise gErrhandler.LastErrNo, "SeleteData", gErrhandler.LastErrMsg
End Function
Private Sub grdData_DblClick()
On Error GoTo ErrHandle
   
   Call SeleteData


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtFncBudgetCode_Change()
On Error GoTo ErrHandle

   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtFncBudgetCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtFncBudgetName_Change()
On Error GoTo ErrHandle

   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtFncBudgetName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtReportCode_Change()
On Error GoTo ErrHandle

   txtReportName.Text = ""
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtReportCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtReportCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
      
   If Len(txtReportCode.Text) <> 7 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblRepoerCode.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtReportName.Enabled Then txtReportName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   Call LoadDataReport(txtReportCode, txtReportName)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtReportCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
