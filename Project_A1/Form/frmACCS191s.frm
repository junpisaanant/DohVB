VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS191s 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ข้อมูลการกันเงินงบประมาณ [frmACCS191s]"
   ClientHeight    =   7365
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   9330
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6959.056
   ScaleMode       =   0  'User
   ScaleWidth      =   9330
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   60
      TabIndex        =   11
      Top             =   6930
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   7950
      TabIndex        =   12
      Top             =   6930
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   6825
      Left            =   60
      TabIndex        =   0
      Top             =   60
      Width           =   9225
      Begin VB.Frame Frame1 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   2175
         Left            =   0
         TabIndex        =   13
         Top             =   60
         Width           =   9225
         Begin VB.OptionButton OptRefDoc 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ปรับยอดเพิ่มขึ้น"
            Height          =   315
            Index           =   0
            Left            =   1455
            TabIndex        =   19
            Top             =   840
            Width           =   1635
         End
         Begin VB.OptionButton OptRefDoc 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ปรับยอดลดลง"
            Height          =   315
            Index           =   1
            Left            =   3270
            TabIndex        =   18
            Top             =   840
            Width           =   1455
         End
         Begin VB.ComboBox cboInsType 
            Height          =   315
            ItemData        =   "frmACCS191s.frx":0000
            Left            =   1455
            List            =   "frmACCS191s.frx":0002
            Style           =   2  'Dropdown List
            TabIndex        =   17
            Top             =   1200
            Width           =   2355
         End
         Begin VB.CommandButton cmdOrgFind 
            Caption         =   "..."
            Height          =   315
            Left            =   2250
            TabIndex        =   2
            Top             =   390
            Width           =   375
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   395
            Left            =   7620
            TabIndex        =   8
            Top             =   390
            Width           =   1335
         End
         Begin VB.CommandButton cmdCalen_To 
            Height          =   315
            Left            =   5085
            Style           =   1  'Graphical
            TabIndex        =   7
            Top             =   1620
            Width           =   375
         End
         Begin VB.CommandButton cmdCalen 
            Height          =   315
            Left            =   2670
            Style           =   1  'Graphical
            TabIndex        =   5
            Top             =   1620
            Width           =   375
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   395
            Left            =   7620
            TabIndex        =   9
            Top             =   885
            Width           =   1335
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Left            =   1470
            TabIndex        =   4
            Top             =   1620
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate_To 
            Height          =   315
            Left            =   3870
            TabIndex        =   6
            Top             =   1620
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Left            =   2670
            TabIndex        =   3
            TabStop         =   0   'False
            Top             =   390
            Width           =   4260
            _ExtentX        =   7514
            _ExtentY        =   556
            BackColor       =   14737632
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
         Begin MSMask.MaskEdBox mskOrg 
            Height          =   315
            Left            =   1470
            TabIndex        =   1
            Top             =   390
            Width           =   720
            _ExtentX        =   1270
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin VB.Label lblInsType 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "เพิ่ม/ลดที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   270
            TabIndex        =   21
            Top             =   1260
            Width           =   1095
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ประเภท"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   630
            TabIndex        =   20
            Top             =   900
            Width           =   735
            WordWrap        =   -1  'True
         End
         Begin VB.Label lblOrg 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หน่วยงาน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   675
            TabIndex        =   16
            Top             =   450
            Width           =   690
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3630
            TabIndex        =   15
            Top             =   1680
            Width           =   180
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ลงรายการ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   345
            TabIndex        =   14
            Top             =   1680
            Width           =   1020
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   4455
         Left            =   0
         TabIndex        =   10
         Top             =   2340
         Width           =   9210
         _ExtentX        =   16245
         _ExtentY        =   7858
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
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
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmACCS191s.frx":0004
         FormatStyle(2)  =   "frmACCS191s.frx":0160
         FormatStyle(3)  =   "frmACCS191s.frx":0210
         FormatStyle(4)  =   "frmACCS191s.frx":02C4
         FormatStyle(5)  =   "frmACCS191s.frx":039C
         FormatStyle(6)  =   "frmACCS191s.frx":0454
         FormatStyle(7)  =   "frmACCS191s.frx":0534
         ImageCount      =   0
         PrinterProperties=   "frmACCS191s.frx":0554
      End
   End
End
Attribute VB_Name = "frmACCS191s"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS191s"
Private Const SCREEN_ID = "ACCS191s"
Private Const TITLE_NAME = "ข้อมูลการปรับปรุงยอดเงินฝากคลัง"
Private mClsExp As clsExpense

Private Const CONST_COMBO_ADD_STORE = "เพิ่มในบัญชีคลัง"
Private Const CONST_COMBO_ADD_EXPENSE_CARD = "เพิ่มในการ์ดงบประมาณ"

Private Const CONST_COMBO_DEL_STORE = "ลดในบัญชีคลัง"
Private Const CONST_COMBO_DEL_EXPENSE_CARD = "ลดในการ์ดงบประมาณ"

Private Enum FIELD
   F_ADJUST_ID = 0
   F_ORG_ID
   F_ORG_CODE
   F_ORG_NAME
   F_ADJUST_DATE
   F_ADJUST_TYPE
   F_ADJUST_TYPE_DESC
   F_WHERE_TYPE
   F_WHERE_TYPE_DESC
   F_ADJUST_AMT
   F_COUNT
End Enum

Private Enum COL
   C_ADJUST_ID = 0
   C_ORG_NAME
   C_ADJUST_DATE
   C_ADJUST_TYPE_DESC
   C_WHERE_TYPE_DESC
   C_ADJUST_AMT
   C_COUNT
End Enum

Private mClsOrg As clsOrg
Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Private mOrgID As String
Private mAdjustID As String
Dim blnEOF As Boolean
Dim mCancel As Boolean

Public Property Let P_ORG_ID(value As String)
   mOrgID = value
End Property

Public Property Get P_ORG_ID() As String
   P_ORG_ID = mOrgID
End Property

Public Property Get P_ORG_CENTER() As String
   If Not mClsOrg Is Nothing Then
      If mClsOrg.ORG_CENTER <> "" Then
         P_ORG_CENTER = mClsOrg.ORG_CENTER
      Else
         P_ORG_CENTER = gUser.ORG_CENTER
      End If
   Else
      P_ORG_CENTER = gUser.ORG_CENTER
   End If
End Property

Public Property Get P_ADJUST_ID() As String
   P_ADJUST_ID = mAdjustID
End Property

Public Property Get SelectCancel() As Boolean
   SelectCancel = mCancel
End Property

Private Sub cboInsType_Change()
On Error GoTo ErrHandle

   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboInsType_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClear_Click()
On Error GoTo ErrHandle

   Call ClearField
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

   mCancel = True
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

Private Sub cmdOrgFind_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call OnCmdOrgClick(mskOrg, txtOrgName, mClsOrg)
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrgFind_Click")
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
   If Not LoadData Then GoTo BEFORE_EXIT
   
   If grdData.RowCount > 0 Then
      cmdSelect.Enabled = True
   Else
      cmdSelect.Enabled = False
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
   
   mAdjustID = mCArray(grdData.row, COL.C_ADJUST_ID)
   mCancel = False
   Call DoExit
   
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
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   Set mClsOrg = New clsOrg
   
   Me.tag = SCREEN_ID
   Me.Caption = SetFormCaption(TITLE_NAME, SCREEN_ID)
   
   cmdCalen.Picture = LoadResPicture("CALENDAR", 0)
   cmdCalen.Visible = True
   cmdCalen_To.Picture = LoadResPicture("CALENDAR", 0)
   cmdCalen_To.Visible = True
   
   mClsOrg.ORG_ID = gUser.ORG_ID
   mClsOrg.ORG_CENTER = gUser.ORG_CENTER
   
   Call InitForm_Style(Me, True, True)
   Call initGrid
   
   mskOrg.text = Format_Org(gUser.ORG_FULLCODE)
   txtOrgName.text = gUser.Org_Name
   
   If gUser.ORG_CENTER = "N" Then
      mskOrg.Enabled = False
      cmdOrgFind.Enabled = False
   Else
      mskOrg.Enabled = True
      cmdOrgFind.Enabled = True
   End If
   If grdData.RowCount > 0 Then
      cmdSelect.Enabled = True
   Else
      cmdSelect.Enabled = False
   End If
   
   OptRefDoc(0).value = True
   OptRefDoc(1).value = False
   Call CheckRefDocOpt
   
   mCancel = True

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

Private Sub cmdCalen_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClickCalendar(mskDate)
   If Not mLock Is Nothing Then mLock.UnlockUI
   If mskDate.Enabled Then mskDate.SetFocus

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

Private Sub CmdCalen_To_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClickCalendar(mskDate_To)
   If Not mLock Is Nothing Then mLock.UnlockUI
   If mskDate_To.Enabled Then mskDate_To.SetFocus
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "CmdCalen_To_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray

   m_TotalWidth = 21
   Call Grid_Init_Default(grdData, True, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ADJUST_ID", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยงาน", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ลงรายการ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภท", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เพิ่ม/ลดที่", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ปรับยอด", 3, jgexAlignRight)
   
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 200)
   Call mCArray.init(COL.C_COUNT)
   Call mCGridEX.InitObject(grdData, mCArray, , False)
   
   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True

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
Dim RowCount As Long
Dim pData() As String
Dim i As Long
Dim sServiceName As String
Dim sAdjustType As String
Dim sWhereType As String
Dim sDateFr As String
Dim sDateTo As String
Dim cls As clsPipeData
   LoadData = False
   
   mCArray.Clear
   mCGridEX.Rebind
   
   sServiceName = "A1_LstAdjustBankBalance"
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If OptRefDoc(0).value Then
      sAdjustType = "I"
   Else
      sAdjustType = "D"
   End If
   
   sWhereType = ""
   If cboInsType.text = CONST_COMBO_ADD_EXPENSE_CARD Or cboInsType.text = CONST_COMBO_DEL_EXPENSE_CARD Then
      sWhereType = "E"
   ElseIf cboInsType.text = CONST_COMBO_ADD_STORE Or cboInsType.text = CONST_COMBO_DEL_STORE Then
      sWhereType = "B"
   End If
   
   sDateFr = DateDMY2YMD(mskDate.text)
   sDateTo = DateDMY2YMD(mskDate_To.text)
   
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mClsOrg.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ADJUST_TYPE", sAdjustType) Then GoTo BEFORE_EXIT
   If sWhereType <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "WHERE_TYPE", sWhereType) Then GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, pSASD, "ADJUST_DATE_FR", sDateFr) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ADJUST_DATE_TO", sDateTo) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   RowCount = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT"))
   
   Set cls = New clsPipeData
   Call cls.init(gSaSc, columnpipe, RowCount, FIELD.F_COUNT, rcode)

   Call cls.SetValue(FIELD.F_ADJUST_ID, "ADJUST_ID")
   Call cls.SetValue(FIELD.F_ORG_ID, "ORG_ID")
   Call cls.SetValue(FIELD.F_ORG_CODE, "ORG_CODE")
   Call cls.SetValue(FIELD.F_ORG_NAME, "ORG_NAME")
   Call cls.SetValue(FIELD.F_ADJUST_DATE, "ADJUST_DATE")
   Call cls.SetValue(FIELD.F_ADJUST_TYPE, "ADJUST_TYPE ")
   Call cls.SetValue(FIELD.F_ADJUST_TYPE_DESC, "ADJUST_TYPE_DESC")
   Call cls.SetValue(FIELD.F_WHERE_TYPE, "WHERE_TYPE")
   Call cls.SetValue(FIELD.F_WHERE_TYPE_DESC, "WHERE_TYPE_DESC")
   Call cls.SetValue(FIELD.F_ADJUST_AMT, "ADJUST_AMT")
   
   ReDim pData(COL.C_COUNT) As String
   
   For i = 0 To RowCount - 1
      pData(COL.C_ADJUST_ID) = cls.GetValue(FIELD.F_ADJUST_ID)
      pData(COL.C_ORG_NAME) = cls.GetValue(FIELD.F_ORG_CODE) & " : " & cls.GetValue(FIELD.F_ORG_NAME)
      pData(COL.C_ADJUST_DATE) = ThaiDate(cls.GetValue(FIELD.F_ADJUST_DATE))
      pData(COL.C_ADJUST_TYPE_DESC) = cls.GetValue(FIELD.F_ADJUST_TYPE_DESC)
      pData(COL.C_WHERE_TYPE_DESC) = cls.GetValue(FIELD.F_WHERE_TYPE_DESC)
      pData(COL.C_ADJUST_AMT) = Format_Number(cls.GetValue(FIELD.F_ADJUST_AMT))
      
      mCArray.Add pData
   Next i
   
   mCGridEX.Rebind
   
   LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub CheckRefDocOpt()
On Error GoTo ErrHandle

   If OptRefDoc(0).value Then
        cboInsType.Clear
        cboInsType.AddItem (CONST_COMBO_ADD_EXPENSE_CARD)
        cboInsType.AddItem (CONST_COMBO_ADD_STORE)
   ElseIf OptRefDoc(1).value Then
        cboInsType.Clear
        cboInsType.AddItem (CONST_COMBO_DEL_EXPENSE_CARD)
        cboInsType.AddItem (CONST_COMBO_DEL_STORE)
   End If
         
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckRefDocOpt")
   Err.Raise gErrhandler.LastErrNo, "CheckRefDocOpt", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCGridEX = Nothing
   Set mCArray = Nothing
   Set frmACCS191s = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_DblClick()
On Error GoTo ErrHandle

   If grdData.RowCount <= 0 Then GoTo BEFORE_EXIT
   
   mAdjustID = mCArray(grdData.row, COL.C_ADJUST_ID)
   
   mCancel = False
   Call DoExit
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
Dim WhichErr As Enum_ErrorType

   ValidateData = False

   If Trim$(mskOrg.text) = gConstOrgFormat Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblOrg.Caption, "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If mskOrg.Visible And mskOrg.Enabled Then mskOrg.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Trim$(mskOrg.text) = gConstOrgFormat Then
      If GetOrg_Acc(mClsOrg, mskOrg, ALL_ORG) Then
         txtOrgName.text = mClsOrg.Org_Name
         mskOrg.text = mClsOrg.ORG_FULLCODE
         mOrgID = mClsOrg.ORG_ID
      Else
         mskOrg.text = gConstOrgAddressFormat
         txtOrgName.text = ""
         mOrgID = ""
         mLock.UnlockUI
         If mskOrg.Visible And mskOrg.Enabled Then
            mskOrg.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
      
   If Not AccValidate_Date_FromTo_Ex(mskDate, mskDate_To, lblDate.Caption & " (จาก) ", lblDate.Caption & " (ถึง) ", False, False, , WhichErr) Then
      Select Case WhichErr
         Case ERR_TYPE_FROM
            mLock.UnlockUI
            If mskDate.Visible And mskDate.Enabled Then
               mskDate.SetFocus
            End If
            GoTo BEFORE_EXIT
         Case ERR_TYPE_TO
            mLock.UnlockUI
            If mskDate_To.Visible And mskDate_To.Enabled Then
               mskDate_To.SetFocus
            End If
            GoTo BEFORE_EXIT
      End Select
   End If
   
   ValidateData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control
   
   For Each obj In Me
      
      If TypeOf obj Is SmartTextBox Then
         If obj.name <> "txtOrgName" Or gUser.ORG_CENTER = "Y" Then obj.text = ""
      ElseIf TypeOf obj Is MaskEdBox Then
         If obj.name <> "mskOrg" Or gUser.ORG_CENTER = "Y" Then obj.text = ClearMskEd(obj)
      End If
   Next
   
   OptRefDoc(0).value = True
   OptRefDoc(1).value = False
   CheckRefDocOpt
   
   Call ClearGrid
   
   mLock.UnlockUI: If mskOrg.Enabled Then mskOrg.SetFocus
   
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle

   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
   If grdData.RowCount > 0 Then
      cmdSelect.Enabled = True
   Else
      cmdSelect.Enabled = False
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_Change()
On Error GoTo ErrHandle

   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Change")
   Err.Raise gErrhandler.LastErrNo, "mskDate_Change", gErrhandler.LastErrMsg
End Sub

Private Sub mskDate_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskDate)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_To_Change()
On Error GoTo ErrHandle

   Call ClearGrid
   
   cmdSelect.Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_To_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_To_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskDate_To)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_To_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   txtOrgName.text = ""
   mOrgID = ""
   
   Call ClearGrid
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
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
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   If Not Trim$(mskOrg) = gConstOrgFormat Then
      If GetOrg_Acc(mClsOrg, mskOrg, ALL_ORG) Then
         txtOrgName.text = mClsOrg.Org_Name
         mskOrg.text = mClsOrg.ORG_FULLCODE
         mOrgID = mClsOrg.ORG_ID
      Else
         mClsOrg.ORG_ID = ""
         mskOrg.text = gConstOrgFormat
      End If
   End If
   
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

Private Sub OptRefDoc_Click(Index As Integer)
On Error GoTo ErrHandle
   
   Call CheckRefDocOpt
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OptRefDoc_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
