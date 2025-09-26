VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS212s 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาบัญชีอัตราค่าเช่าสำหรับชุดเครื่องจักรประจำหมวดการทางแบบเหมาจ่ายรายปี [EMSS212s]"
   ClientHeight    =   6285
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   8790
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6285
   ScaleWidth      =   8790
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   6255
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   8865
      Begin VB.CommandButton cmdSelect 
         Caption         =   "เลือก"
         Height          =   375
         Left            =   240
         TabIndex        =   5
         Top             =   5760
         Width           =   1215
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "ออก"
         Height          =   375
         Left            =   7335
         TabIndex        =   4
         Top             =   5760
         Width           =   1215
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   1125
         Left            =   240
         TabIndex        =   1
         Top             =   120
         Width           =   8310
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   0
            Left            =   2610
            Style           =   1  'Graphical
            TabIndex        =   12
            Top             =   660
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   1
            Left            =   5460
            Style           =   1  'Graphical
            TabIndex        =   11
            Top             =   660
            Width           =   375
         End
         Begin EMS.SmartTextBox txtBookNo 
            Height          =   315
            Left            =   4350
            TabIndex        =   8
            Top             =   270
            Width           =   1980
            _ExtentX        =   3493
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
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
         Begin EMS.SmartTextBox txtYear 
            Height          =   315
            Left            =   1500
            TabIndex        =   7
            Top             =   270
            Width           =   630
            _ExtentX        =   1111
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
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   375
            Left            =   6930
            TabIndex        =   2
            Top             =   630
            Width           =   1215
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   375
            Left            =   6930
            TabIndex        =   9
            Top             =   180
            Width           =   1215
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   0
            Left            =   1500
            TabIndex        =   13
            Top             =   660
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
            Left            =   4350
            TabIndex        =   14
            Top             =   660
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
            Caption         =   "วันที่จัดทำ"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   0
            Left            =   765
            TabIndex        =   16
            Top             =   660
            Width           =   690
         End
         Begin VB.Label lblDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   1
            Left            =   4110
            TabIndex        =   15
            Top             =   660
            Width           =   180
         End
         Begin VB.Label lblBookNo 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่หนังสืออนุมัติ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3030
            TabIndex        =   10
            Top             =   330
            Width           =   1260
         End
         Begin VB.Label lblYear 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ปีงบประมาณ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   585
            TabIndex        =   3
            Top             =   330
            Width           =   870
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   4410
         Left            =   240
         TabIndex        =   6
         Top             =   1320
         Width           =   8310
         _ExtentX        =   14658
         _ExtentY        =   7779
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
         FormatStyle(1)  =   "frmEMSS212s.frx":0000
         FormatStyle(2)  =   "frmEMSS212s.frx":015C
         FormatStyle(3)  =   "frmEMSS212s.frx":020C
         FormatStyle(4)  =   "frmEMSS212s.frx":02C0
         FormatStyle(5)  =   "frmEMSS212s.frx":0398
         FormatStyle(6)  =   "frmEMSS212s.frx":0450
         FormatStyle(7)  =   "frmEMSS212s.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmEMSS212s.frx":0550
      End
   End
End
Attribute VB_Name = "frmEMSS212s"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmEMSS212s"
Private Const SCREEN_ID = "EMSS212s"
Private Const TITLE_NAME = "ค้นหาบัญชีอัตราค่าเช่าสำหรับชุดเครื่องจักรประจำหมวดการทางแบบเหมาจ่ายรายปี"

Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Private mLock As clsLockUI

Private mCancel As Boolean
Private mBudgetYear As String

Private Enum COL
   C_BUDGET_YEAR
   C_DOC_NO
   C_DOC_DATE
   C_EFF_DATE
   C_EXP_DATE
   C_REMARK
   C_COUNT
End Enum

Public Property Get pCancel() As Boolean
   pCancel = mCancel
End Property

Public Property Get pBudgetYear() As String
   pBudgetYear = mBudgetYear
End Property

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
      If txtYear.Visible And txtYear.Enabled Then
         txtYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   cmdSelect.Enabled = True
   
   mLock.UnlockUI
   If grdData.Visible And grdData.Enabled Then
      grdData.SetFocus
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

Private Sub SelectData()
On Error GoTo ErrHandle

   If Not mCArray.ItemCount > 0 Then
      GoTo BEFORE_EXIT
   End If
   
   mBudgetYear = mCArray(grdData.row, COL.C_BUDGET_YEAR)
   mCancel = False
   
   Call DoExit
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectData")
   Err.Raise gErrhandler.LastErrNo, "SelectData", gErrhandler.LastErrMsg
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

Private Sub Form_Load()
On Error GoTo ErrHandle

   Set mLock = New clsLockUI
   Call mLock.init(Me)

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call initGrid
   Call SetProperty
   Call SetTabIndex
   Call InitData
   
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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   
   Set mLock = Nothing
   Set mCArray = Nothing
   Set mCGridEX = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   
   Set mCGridEX = New CGridEX

   Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบประมาณ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่หนังสืออนุมัติ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จัดทำ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่เริ่มใช้", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่สิ้นสุด", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเหตุ", 4, jgexAlignLeft)
   
   m_TotalWidth = 15
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)

   Call mCArray.init(COL.C_COUNT)

   Call mCGridEX.InitObject(grdData, mCArray, , False)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub SetProperty()
On Error GoTo ErrHandle

   txtYear.alignment = vbCenter
   txtYear.Enabled = True
   txtYear.InputStyle = eNumberOnly
   txtYear.MaxLength = 4
   txtYear.MaxValue = 0
   
   txtBookNo.alignment = vbLeftJustify
   txtBookNo.Enabled = True
   txtBookNo.InputStyle = eNormal
   txtBookNo.MaxLength = 40
   txtBookNo.MaxValue = 0
   
   mskDate(0).Mask = gConstMskDateFormat
   mskDate(0).Text = gConstMskDate
   cmdDate(0).Picture = LoadResPicture("CALENDAR", 0)
   
   mskDate(1).Mask = gConstMskDateFormat
   mskDate(1).Text = gConstMskDate
   cmdDate(1).Picture = LoadResPicture("CALENDAR", 0)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetProperty")
   Err.Raise gErrhandler.LastErrNo, "SetProperty", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle

   Dim Index As Integer
   
   Index = 0
   txtYear.TabIndex = Index
   Index = Index + 1
   txtBookNo.TabIndex = Index
   Index = Index + 1
   mskDate(0).TabIndex = Index
   Index = Index + 1
   cmdDate(0).TabIndex = Index
   Index = Index + 1
   mskDate(1).TabIndex = Index
   Index = Index + 1
   cmdDate(1).TabIndex = Index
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
   Err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub InitData()
On Error GoTo ErrHandle
   
   Me.tag = SCREEN_ID
      
   Call InitForm_Style(Me, True, True)

   txtYear.Text = gUser.Default_Budget_Year
   mCancel = True
   cmdSelect.Enabled = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitData")
   Err.Raise gErrhandler.LastErrNo, "InitData", gErrhandler.LastErrMsg
End Sub

Private Function LoadData() As Boolean
On Error GoTo ErrHandle

   Dim pSasd As Long
   Dim rcode As Long
   Dim rowcount As Long
   Dim cls As clsPipeData
   Dim i As Long
   Dim pData() As String

   LoadData = False
   
   mCArray.Clear
   pSasd = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, pSasd) Then GoTo BEFORE_EXIT
   
   If Trim$(txtYear.Text) <> "" Then
      If Not SASDAddVar(gSASc, pSasd, "BUDGET_YEAR", Trim$(txtYear.Text)) Then GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtBookNo.Text) <> "" Then
      If Not SASDAddVar(gSASc, pSasd, "DOC_NO", Trim$(txtBookNo.Text)) Then GoTo BEFORE_EXIT
   End If
   
   If mskDate(0).Text <> gConstMskDate Then
      If Not SASDAddVar(gSASc, pSasd, "DOC_DATE_FR", DateDMY2YMD(mskDate(0).Text)) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSasd, "DOC_DATE_TO", DateDMY2YMD(mskDate(1).Text)) Then GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, "E2_LstRateGatherYear", pSasd, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Get(gSASc, rcode) Then GoTo BEFORE_EXIT
      
   rowcount = Val(gSASc.SASDGetValue(rcode, "ROW_COUNT"))
   Set cls = New clsPipeData
   If Not cls.init(gSASc, ColumnPipe, rowcount, COL.C_COUNT, rcode) Then
      GoTo BEFORE_EXIT
   End If
   
   Call cls.SetValue(COL.C_BUDGET_YEAR, "BUDGET_YEAR")
   Call cls.SetValue(COL.C_DOC_NO, "DOC_NO")
   Call cls.SetValue(COL.C_DOC_DATE, "DOC_DATE")
   Call cls.SetValue(COL.C_EFF_DATE, "EFF_DATE")
   Call cls.SetValue(COL.C_EXP_DATE, "EXP_DATE")
   Call cls.SetValue(COL.C_REMARK, "REMARK")

   ReDim pData(COL.C_COUNT) As String
   For i = 1 To rowcount
      pData(COL.C_BUDGET_YEAR) = cls.GetValue(COL.C_BUDGET_YEAR)
      pData(COL.C_DOC_NO) = cls.GetValue(COL.C_DOC_NO)
      pData(COL.C_DOC_DATE) = ThaiDate(cls.GetValue(COL.C_DOC_DATE))
      pData(COL.C_EFF_DATE) = ThaiDate(cls.GetValue(COL.C_EFF_DATE))
      pData(COL.C_EXP_DATE) = ThaiDate(cls.GetValue(COL.C_EXP_DATE))
      pData(COL.C_REMARK) = cls.GetValue(COL.C_REMARK)

      mCArray.Add pData
   Next i

   LoadData = True
   
BEFORE_EXIT:
   mCGridEX.Rebind
   Call CallSASDFree(gSASc, pSasd, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSasd, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub ClearCondition()
On Error GoTo ErrHandle

   txtYear.Text = ""
   txtBookNo.Text = ""
   mskDate(0).Text = gConstMskDate
   mskDate(1).Text = gConstMskDate
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearCondition")
   Err.Raise gErrhandler.LastErrNo, "ClearCondition", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle

   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
   cmdSelect.Enabled = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False
   
   If Not Validate_Lengh(txtYear.Text, lblYear.Caption, 4, 4) Then
      mLock.UnlockUI
      If txtYear.Visible And txtYear.Enabled Then
         txtYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Lengh(txtBookNo.Text, lblBookNo.Caption, 1, 40) Then
      mLock.UnlockUI
      If txtBookNo.Visible And txtBookNo.Enabled Then
         txtBookNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(0).Text, False, , lblDate(0).Caption, , False) Then
      mLock.UnlockUI
      If mskDate(0).Visible And mskDate(0).Enabled Then
         mskDate(0).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If mskDate(0).Text <> gConstMskDate And mskDate(1).Text = gConstMskDate Then
      mskDate(1).Text = mskDate(0).Text
   End If
   
   If Not Validate_Date(mskDate(1).Text, False, , lblDate(0).Caption & "(" & lblDate(1).Caption & ")", , False) Then
      mLock.UnlockUI
      If mskDate(1).Visible And mskDate(1).Enabled Then
         mskDate(1).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateDateFromTo(mskDate(0).Text, mskDate(1).Text, lblDate(0).Caption, lblDate(0).Caption & "(" & lblDate(1).Caption & ")", False) Then
      mLock.UnlockUI
      If mskDate(0).Visible And mskDate(0).Enabled Then
         mskDate(0).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   ValidateData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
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

Private Sub txtBookNo_Change()
On Error GoTo ErrHandle
   
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBookNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtBookNo_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtBookNo)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBookNo_GotFocus")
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
