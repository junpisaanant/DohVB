VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS522 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ข้อมูลรหัสบัญชีเงินทุนฯ  [ACCS522]"
   ClientHeight    =   5940
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   7275
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5940
   ScaleWidth      =   7275
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   5865
      Left            =   0
      TabIndex        =   9
      Top             =   0
      Width           =   9375
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   2055
         Left            =   120
         TabIndex        =   10
         Top             =   120
         Width           =   7000
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   375
            Left            =   5430
            TabIndex        =   4
            Top             =   360
            Width           =   1335
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   375
            Left            =   5430
            TabIndex        =   5
            Top             =   750
            Width           =   1335
         End
         Begin VB.ComboBox cboType 
            Height          =   315
            Left            =   1200
            Style           =   2  'Dropdown List
            TabIndex        =   2
            Top             =   1080
            Width           =   4000
         End
         Begin EMS.SmartTextBox txtAccName 
            Height          =   315
            Left            =   1200
            TabIndex        =   1
            Top             =   720
            Width           =   4005
            _ExtentX        =   7064
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   250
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
         Begin EMS.SmartTextBox txtAccCode 
            Height          =   315
            Left            =   1200
            TabIndex        =   0
            Top             =   360
            Width           =   1400
            _ExtentX        =   2461
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   20
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            Id              =   ""
            FixLength       =   -1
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
         Begin VB.ComboBox cboGroup 
            Height          =   315
            Left            =   1200
            Style           =   2  'Dropdown List
            TabIndex        =   3
            Top             =   1440
            Width           =   1500
         End
         Begin VB.Label lblCode 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "รหัสบัญชี"
            Height          =   195
            Left            =   470
            TabIndex        =   14
            Top             =   420
            Width           =   630
         End
         Begin VB.Label lblName 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ชื่อรหัสบัญชี"
            Height          =   195
            Left            =   270
            TabIndex        =   13
            Top             =   780
            Width           =   825
         End
         Begin VB.Label lblType 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ประเภทบัญชี"
            Height          =   195
            Left            =   200
            TabIndex        =   12
            Top             =   1140
            Width           =   900
         End
         Begin VB.Label lblGroup 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "หมวดบัญชี"
            Height          =   195
            Left            =   350
            TabIndex        =   11
            Top             =   1500
            Width           =   750
         End
      End
      Begin VB.CommandButton cmdSelect 
         Caption         =   "เลือก"
         Height          =   375
         Left            =   120
         TabIndex        =   7
         Top             =   5460
         Width           =   1335
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "ปิด"
         Height          =   375
         Left            =   5790
         TabIndex        =   8
         Top             =   5460
         Width           =   1335
      End
      Begin GridEX20.GridEX grdData 
         Height          =   3135
         Left            =   120
         TabIndex        =   6
         Top             =   2280
         Width           =   7000
         _ExtentX        =   12356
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
         FormatStyle(1)  =   "frmACCS522.frx":0000
         FormatStyle(2)  =   "frmACCS522.frx":00E0
         FormatStyle(3)  =   "frmACCS522.frx":023C
         FormatStyle(4)  =   "frmACCS522.frx":02EC
         FormatStyle(5)  =   "frmACCS522.frx":03A0
         FormatStyle(6)  =   "frmACCS522.frx":0478
         FormatStyle(7)  =   "frmACCS522.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS522.frx":0550
      End
   End
End
Attribute VB_Name = "frmACCS522"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmACCS522"
Private Const SCREEN_ID = "ACCS522"
Private Const TITLE_NAME = "ข้อมูลรหัสบัญชีเงินทุน"

Private Enum COL
   acc_code = 0
   acc_name
   ACC_ID
   count
End Enum

Private mBudgetYear As String
Private mOrgID As String
Private mOrgCenter As String
Private mGroup As Integer

Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Private mCArrayCbo As CgrdArray
Private mAcc_code As String
Private mAcc_name As String
Private mSrhFlag As String
Private mAcc_id As String
Private mLock As ClsLockUI
Private m_Cancel As Boolean
Private m_OPTION_STATUS As Boolean


Public Property Get Cancel() As Boolean
   Cancel = m_Cancel
End Property

Public Property Let gSRH_FLAG(pData As String)
   mSrhFlag = pData
End Property

Public Property Let gOPTION_STATUS(pData As Boolean)
   m_OPTION_STATUS = pData
End Property

Public Property Get gAcc_code() As String
   gAcc_code = mAcc_code
End Property

Public Property Get gAcc_name() As String
   gAcc_name = mAcc_name
End Property

Public Property Get gAcc_id() As String
   gAcc_id = mAcc_id
End Property

Public Property Let BUDGET_YEAR(val As String)
   mBudgetYear = val
End Property

Public Property Let ORG_ID(val As String)
   mOrgID = val
End Property

Public Property Let ORG_CENTER(val As String)
   mOrgCenter = val
End Property

Public Property Let ACC_GROUP(val As Integer)
   mGroup = val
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

Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control

   For Each obj In Me
      Call ClearControlData(obj)
   Next obj

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสบัญชี", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อรหัสบัญชี", 15, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ID", 15, jgexAlignLeft, , , False)
   
   m_TotalWidth = 18
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   
   Call mCArray.Init(COL.count)
   Call mCGridEX.InitObject(grdData, mCArray, , False)


'   mCGridEX.ColumnFormat(CONST_EN_TYPE_NAME + 1) = cfNone
'   mCGridEX.ColumnFormat(CONST_REMARK + 1) = cfNone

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

   Call ClearField
   
   If grdData.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
   cmdSelect.Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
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
Private Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim cls As clsPipeData
Dim Rowcount As Long
Dim i As Long
Dim pData() As String
Dim AccGenusID As String
Dim accCategoryId As String
Dim useOrgId As String
Dim useOrgCenter As String

   LoadData = False

   pSASD = gSaSc.SASDAlloc
   If cboType.Text <> "" Then
      AccGenusID = mCArrayCbo.data(GetListIndexByText(cboType) + 1, COL_ACC_GENUS.ACC_GENUS_ID)
   End If
   If cboGroup.Text <> "" Then
      accCategoryId = cboGroup.listindex
   End If
   
   If mOrgID <> "" Then
      useOrgId = mOrgID
   Else
      useOrgId = gUser.ORG_ID
   End If

   If mOrgID <> "" Then
      useOrgCenter = mOrgCenter
   Else
      useOrgCenter = gUser.ORG_CENTER
   End If
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "SRH_FLAG", mSrhFlag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CENTER", useOrgCenter) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", useOrgId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ACC_CODE", Trim$(txtAccCode.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ACC_NAME", Trim$(txtAccName.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ACC_GENUS_ID", AccGenusID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ACC_CATEGORY_ID", accCategoryId) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, "A5_LstAccountLookup", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   mCArray.Clear
   Rowcount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))
   
   Set cls = New clsPipeData
   If Not cls.Init(gSaSc, columnpipe, Rowcount, COL.count, rcode) Then GoTo BEFORE_EXIT
   Call cls.SetValue(COL.ACC_ID, "ACC_ID")
   Call cls.SetValue(COL.acc_code, "ACC_CODE")
   Call cls.SetValue(COL.acc_name, "ACC_NAME")
   
   ReDim pData(COL.count) As String
   
   For i = 0 To Rowcount - 1
      pData(COL.ACC_ID) = cls.GetValue(COL.ACC_ID)
      pData(COL.acc_code) = cls.GetValue(COL.acc_code)
      pData(COL.acc_name) = cls.GetValue(COL.acc_name)
      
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
   err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function LoadComboData() As Boolean
On Error GoTo ErrHandle

   LoadComboData = False
   
'************* ประเภทบัญชี *************
   Call LoadCboAccGenus(cboType, mBudgetYear, mCArrayCbo)

'************* หมวดบัญชี *************
   cboGroup.AddItem ""
   cboGroup.AddItem "สินทรัพย์"
   cboGroup.AddItem "หนี้สิน"
   cboGroup.AddItem "ทุน"
   cboGroup.AddItem "รายได้"
   cboGroup.AddItem "ค่าใช้จ่าย"
   
   If mGroup <> 0 Then
      cboGroup.listindex = 5
      cboGroup.Enabled = False
   End If
   
   LoadComboData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadComboData")
   err.Raise gErrhandler.LastErrNo, "LoadComboData", gErrhandler.LastErrMsg
End Function


Private Sub SelectData()
On Error GoTo ErrHandle
   mAcc_code = Trim$(mCArray.data(grdData.row, COL.acc_code))
   mAcc_name = Trim$(mCArray.data(grdData.row, COL.acc_name))
   mAcc_id = Trim$(mCArray.data(grdData.row, COL.ACC_ID))
   m_Cancel = False
   Call DoExit
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectData")
   err.Raise gErrhandler.LastErrNo, "SelectData", gErrhandler.LastErrMsg
End Sub

Private Sub cmdSelect_Click()
   On Error GoTo ErrHandle

   Call SelectData

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New ClsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call InitForm_Style(Me, True, True, True)
   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
   Call initGrid

   Call LoadComboData
   Call CenterForm(Me)
   m_Cancel = True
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


Public Property Get SelectCancel() As Boolean
      SelectCancel = m_Cancel
End Property



Private Sub grdData_DblClick()
   On Error GoTo ErrHandle

   If Not grdData.row > 0 Then
      GoTo BEFORE_EXIT
   End If
   Call SelectData

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAccCode_Change()
On Error GoTo ErrHandle

   If grdData.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   HaveData
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAccCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub




Private Sub txtAccName_Change()
On Error GoTo ErrHandle
   
   If grdData.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   HaveData
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAccName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboType_Click()
On Error GoTo ErrHandle

   If grdData.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   HaveData
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboGroup_Click()
On Error GoTo ErrHandle
   
   If grdData.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   HaveData
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboGroup_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub HaveData()
   If grdData.ItemCount > 0 Then
      cmdSelect.Enabled = True
   Else
      cmdSelect.Enabled = False
   End If
End Sub
