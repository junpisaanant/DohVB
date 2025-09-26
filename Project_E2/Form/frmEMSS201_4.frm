VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS201_4 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Form1"
   ClientHeight    =   7290
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   10680
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7290
   ScaleWidth      =   10680
   StartUpPosition =   1  'CenterOwner
   Begin VB.CheckBox chkAll 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เลือกทั้งหมด"
      Height          =   255
      Left            =   90
      TabIndex        =   9
      Top             =   2670
      Width           =   1335
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   120
      TabIndex        =   11
      Top             =   6840
      Width           =   1230
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   9315
      TabIndex        =   12
      Top             =   6840
      Width           =   1230
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   1035
      Left            =   60
      TabIndex        =   13
      Top             =   1590
      Width           =   10545
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   315
         Left            =   8880
         TabIndex        =   7
         Top             =   180
         Width           =   1380
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   315
         Left            =   8880
         TabIndex        =   8
         Top             =   540
         Width           =   1380
      End
      Begin VB.CommandButton cmdRentGroupCode 
         Caption         =   "..."
         Height          =   300
         Left            =   2445
         TabIndex        =   5
         Top             =   540
         Width           =   330
      End
      Begin VB.CommandButton cmdEqTypeCode 
         Caption         =   "..."
         Height          =   300
         Left            =   2445
         TabIndex        =   2
         Top             =   180
         Width           =   330
      End
      Begin EMS.SmartTextBox txtEqTypeName 
         Height          =   315
         Left            =   2820
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   180
         Width           =   4515
         _ExtentX        =   7964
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
      Begin EMS.SmartTextBox txtEqTypeCode 
         Height          =   315
         Left            =   1710
         TabIndex        =   1
         Top             =   180
         Width           =   705
         _ExtentX        =   1244
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
         MaxValue        =   99
         MaxLength       =   2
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
      Begin EMS.SmartTextBox txtRentGroupCode 
         Height          =   315
         Left            =   1710
         TabIndex        =   4
         Top             =   540
         Width           =   705
         _ExtentX        =   1244
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   99
         MaxLength       =   2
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
      Begin EMS.SmartTextBox txtRentGroupName 
         Height          =   315
         Left            =   2820
         TabIndex        =   6
         TabStop         =   0   'False
         Top             =   540
         Width           =   4515
         _ExtentX        =   7964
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
      Begin VB.Label lblFrRentGroup 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "กลุ่มเครื่องจักรกล"
         Height          =   195
         Left            =   420
         TabIndex        =   15
         Top             =   540
         Width           =   1215
      End
      Begin VB.Label lblEqTypeFrom 
         BackColor       =   &H00FFFFFF&
         Caption         =   "รหัสเครื่องจักรกล"
         Height          =   255
         Left            =   420
         TabIndex        =   14
         Top             =   180
         Width           =   1215
      End
   End
   Begin GridEX20.GridEX grdGather 
      Height          =   1485
      Left            =   60
      TabIndex        =   0
      Top             =   60
      Width           =   10545
      _ExtentX        =   18600
      _ExtentY        =   2619
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      PreviewRowLines =   3
      HeaderStyle     =   2
      MethodHoldFields=   -1  'True
      GroupByBoxVisible=   0   'False
      RowHeaders      =   -1  'True
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      ColumnsCount    =   2
      Column(1)       =   "frmEMSS201_4.frx":0000
      Column(2)       =   "frmEMSS201_4.frx":00C8
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmEMSS201_4.frx":016C
      FormatStyle(2)  =   "frmEMSS201_4.frx":024C
      FormatStyle(3)  =   "frmEMSS201_4.frx":03A8
      FormatStyle(4)  =   "frmEMSS201_4.frx":0458
      FormatStyle(5)  =   "frmEMSS201_4.frx":050C
      FormatStyle(6)  =   "frmEMSS201_4.frx":05E4
      FormatStyle(7)  =   "frmEMSS201_4.frx":069C
      ImageCount      =   0
      PrinterProperties=   "frmEMSS201_4.frx":06BC
   End
   Begin GridEX20.GridEX grdEquip 
      Height          =   3795
      Left            =   60
      TabIndex        =   10
      Top             =   2970
      Width           =   10545
      _ExtentX        =   18600
      _ExtentY        =   6694
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      PreviewRowLines =   3
      HeaderStyle     =   2
      MethodHoldFields=   -1  'True
      GroupByBoxVisible=   0   'False
      RowHeaders      =   -1  'True
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      ColumnsCount    =   2
      Column(1)       =   "frmEMSS201_4.frx":0894
      Column(2)       =   "frmEMSS201_4.frx":095C
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmEMSS201_4.frx":0A00
      FormatStyle(2)  =   "frmEMSS201_4.frx":0AE0
      FormatStyle(3)  =   "frmEMSS201_4.frx":0C3C
      FormatStyle(4)  =   "frmEMSS201_4.frx":0CEC
      FormatStyle(5)  =   "frmEMSS201_4.frx":0DA0
      FormatStyle(6)  =   "frmEMSS201_4.frx":0E78
      FormatStyle(7)  =   "frmEMSS201_4.frx":0F30
      ImageCount      =   0
      PrinterProperties=   "frmEMSS201_4.frx":0F50
   End
End
Attribute VB_Name = "frmEMSS201_4"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS201_4"
Private Const SCREEN_ID = "EMSS201_4"
Private Const TITLE_NAME = "รายละเอียดชุดเครื่องจักรกล"
Private mCancel As Boolean
Private mArrayEquip As CgrdArray
Private mGridEquip As CGridEX
Private mArrayGather As CgrdArray
Private mGridGather As CGridEX
Private mBudgetYear As String
Private tmpArray As CgrdArray
Private mDohIdNotIn As String
Private m_nLockFilling As Long
Private Enum COL_GATHER
   SEQ
   EQ_DESC
   MAX_QUANTITY
   MIN_QUANTITY
   INSTEAD_GROUP
   CHK_PASS
         
   COUNT_EQUIP
      
   TOT_RATE_AMT
   EQ_TYPE_CODE
   RENT_GROUP_CODE
   RENT_GROUP_NAME
   RATE_D_ID
   RENT_RATE
   count
End Enum
Private Enum COL_EQUIP
   CHK = 0
   EQ_DESC
   DOH_NO
   EQ_DOH_NO
   EQ_TYPE_NAME
   EQ_CAP_NAME
   EQ_MAKE_NAME
   License_Num
   OWNER_FULLNAME
   RENT_FULLNAME
   DOH_ID
   EQ_TYPE_CODE
   RENT_GROUP_CODE
   RENT_GROUP_NAME
   count
End Enum

Public Property Let pDOhIdNotIn(sVal As String)
   mDohIdNotIn = sVal
End Property
Public Property Let pMArrayGather(pVal As CgrdArray)
   Set tmpArray = pVal
End Property
Public Property Let pBudgetYear(sVal As String)
   mBudgetYear = sVal
End Property
Public Property Get pMArrayEquip() As CgrdArray
   Set pMArrayEquip = mArrayEquip
End Property
Public Property Get pCancel() As Boolean
   pCancel = mCancel
End Property


Private Sub chkAll_Click()
On Error GoTo ErrHandle
   Dim i As Long
   Dim row As Long
   
   If IsFilling Then GoTo BEFORE_EXIT
   
   row = grdEquip.row
   
   For i = 1 To mArrayEquip.ItemCount
      mArrayEquip(i, COL_EQUIP.CHK) = chkAll.value
   Next i
   mGridEquip.Rebind
      
   grdEquip.row = row
   cmdChoose.Enabled = Val(chkAll.value) <> 0 And mArrayEquip.ItemCount > 0
   Call ChkGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkAll_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdChoose_Click()
On Error GoTo ErrHandle
   
   mCancel = False
   Me.Hide
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdChoose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClear_Click()
On Error GoTo ErrHandle
   
   txtEqTypeCode.Text = ""
   txtEqTypeName.Text = ""
   
   txtRentGroupCode.Text = ""
   txtRentGroupName.Text = ""
   
   Call ClearGridEquip
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClose_Click()
On Error GoTo ErrHandle
   
   Me.Hide
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Function E2_LstEqForRent() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim i As Long
Dim j As Long
Dim pData() As String
Dim cls As clsPipeData
   
   Set cls = New clsPipeData
   cmdChoose.Enabled = False
   pSASD = gSASc.SASDAlloc
   mArrayEquip.Clear
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE", txtEqTypeCode.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RENT_GROUP_CODE", txtRentGroupCode.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DOH_ID_NOT_IN", mDohIdNotIn) Then GoTo BEFORE_EXIT
   If Not CallService(gSASc, "E2_LstEqForRent", pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Get(gSASc, rcode) Then
      chkAll.Enabled = False
      GoTo BEFORE_EXIT
   End If
   RowCount = gSASc.SASDGetValue(rcode, "ROW_COUNT")
   
   If Not cls.init(gSASc, ColumnPipe, RowCount, COL_EQUIP.count, rcode) Then GoTo BEFORE_EXIT
   
   Call cls.SetValue(COL_EQUIP.DOH_ID, "DOH_ID")
   Call cls.SetValue(COL_EQUIP.DOH_NO, "DOH_NO")
   Call cls.SetValue(COL_EQUIP.EQ_DOH_NO, "EQ_DOH_NO")
   Call cls.SetValue(COL_EQUIP.EQ_TYPE_NAME, "EQ_TYPE_NAME")
   Call cls.SetValue(COL_EQUIP.EQ_CAP_NAME, "EQ_CAP_NAME")
   Call cls.SetValue(COL_EQUIP.EQ_MAKE_NAME, "EQ_MAKE_NAME")
   Call cls.SetValue(COL_EQUIP.License_Num, "LICENSE_NUM")
   Call cls.SetValue(COL_EQUIP.OWNER_FULLNAME, "OWNER_FULLNAME")
   Call cls.SetValue(COL_EQUIP.RENT_FULLNAME, "RENT_FULLNAME")


   Call cls.SetValue(COL_EQUIP.EQ_TYPE_CODE, "EQ_TYPE_CODE")
   Call cls.SetValue(COL_EQUIP.RENT_GROUP_CODE, "RENT_GROUP_CODE")
   Call cls.SetValue(COL_EQUIP.RENT_GROUP_NAME, "RENT_GROUP_NAME")

   For i = 1 To RowCount
      ReDim pData(0 To COL_EQUIP.count) As String
      
      pData(COL_EQUIP.DOH_ID) = cls.GetValue(COL_EQUIP.DOH_ID)
      pData(COL_EQUIP.DOH_NO) = Format_Machine(cls.GetValue(COL_EQUIP.DOH_NO))
      pData(COL_EQUIP.EQ_DOH_NO) = Format_DohId(cls.GetValue(COL_EQUIP.EQ_DOH_NO))
      pData(COL_EQUIP.EQ_TYPE_NAME) = cls.GetValue(COL_EQUIP.EQ_TYPE_NAME)
      pData(COL_EQUIP.EQ_CAP_NAME) = cls.GetValue(COL_EQUIP.EQ_CAP_NAME)
      pData(COL_EQUIP.EQ_MAKE_NAME) = cls.GetValue(COL_EQUIP.EQ_MAKE_NAME)
      pData(COL_EQUIP.License_Num) = cls.GetValue(COL_EQUIP.License_Num)
      pData(COL_EQUIP.OWNER_FULLNAME) = cls.GetValue(COL_EQUIP.OWNER_FULLNAME)
      pData(COL_EQUIP.RENT_FULLNAME) = cls.GetValue(COL_EQUIP.RENT_FULLNAME)
      pData(COL_EQUIP.EQ_TYPE_CODE) = cls.GetValue(COL_EQUIP.EQ_TYPE_CODE)
      pData(COL_EQUIP.RENT_GROUP_CODE) = cls.GetValue(COL_EQUIP.RENT_GROUP_CODE)
      pData(COL_EQUIP.RENT_GROUP_NAME) = cls.GetValue(COL_EQUIP.RENT_GROUP_NAME)
      pData(COL_EQUIP.EQ_DESC) = pData(COL_EQUIP.EQ_TYPE_CODE) & "-" & pData(COL_EQUIP.RENT_GROUP_CODE) & " " & pData(COL_EQUIP.RENT_GROUP_NAME)
         
      mArrayEquip.Add pData
   Next i
   
   chkAll.Enabled = True
   E2_LstEqForRent = True
BEFORE_EXIT:
   mGridEquip.Rebind
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "E2_LstEqForRent")
   Err.Raise gErrhandler.LastErrNo, "E2_LstEqForRent", gErrhandler.LastErrMsg
End Function
Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
   Dim tmp As String
   If Not Validate_Lengh(txtEqTypeCode.Text, "รหัสเครื่องจักรกล", 2, 2, False) Then
      mLock.UnlockUI
      txtEqTypeCode.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not Validate_Lengh(txtRentGroupCode.Text, "รหัสเครื่องจักรกล", 2, 2, False) Then
      mLock.UnlockUI
      txtRentGroupCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If txtEqTypeCode.Text <> "" And txtEqTypeName.Text = "" Then
      If Not GetEng(tmp, txtEqTypeCode.Text) Then
         mLock.UnlockUI
         txtEqTypeCode.SetFocus
         GoTo BEFORE_EXIT
       End If
      txtEqTypeName.Text = tmp
   End If
            
   If txtRentGroupCode.Text <> "" And txtRentGroupName.Text = "" Then
      If Not GetRentGroup(txtEqTypeCode.Text, txtRentGroupCode.Text, tmp) Then
         mLock.UnlockUI
         txtRentGroupCode.SetFocus
         GoTo BEFORE_EXIT
       End If
      txtRentGroupName.Text = tmp
   End If
            
   ValidateData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub cmdEqTypeCode_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim frm As frmEMSS129
   Set frm = New frmEMSS129
   Load frm
   If frm.LoadFormCancel Then GoTo BEFORE_EXIT
   frm.Show vbModal
   
   If frm.SelectCancel Then GoTo BEFORE_EXIT
   
   txtEqTypeCode.Text = frm.gId
   txtEqTypeName.Text = frm.gDesc
   
   mLock.UnlockUI: If txtEqTypeCode.Enabled Then txtEqTypeCode.SetFocus
   
   Unload frm

BEFORE_EXIT:
   Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEqTypeCode_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdRentGroupCode_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim frm As frmEMSS228
   
   Set frm = New frmEMSS228
   frm.EQ_TYPE_CODE = Trim$(txtEqTypeCode.Text)
   Load frm
   If frm.LoadFormCancel Then GoTo BEFORE_EXIT
   frm.Show vbModal
   If frm.SelectCancel Then GoTo BEFORE_EXIT
   txtRentGroupCode.Text = frm.RENT_GROUP_CODE
   txtRentGroupName.Text = frm.RENT_GROUP_NAME

   mLock.UnlockUI: If txtRentGroupCode.Enabled Then txtRentGroupCode.SetFocus
   
   Unload frm

BEFORE_EXIT:
   Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdRentGroupCode_Click")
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
   
   If Not E2_LstEqForRent Then GoTo BEFORE_EXIT
   
   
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

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call SetUI
   Call E2_LstEqForRent

   Call ChkGrid
   
   SendKeys "{Tab}"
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
Private Sub SetUI()
On Error GoTo ErrHandle
   
   Call InitForm_Style(Me, True, True, True)
   mCancel = True
   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
   Call InitGrdEquip
   Call InitGridGather
   
   Call CloneMarray(tmpArray, mArrayGather)
   mGridGather.Rebind
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetUI")
   Err.Raise gErrhandler.LastErrNo, "SetUI", gErrhandler.LastErrMsg
End Sub

Private Sub InitGridGather()
On Error GoTo ErrHandle
Dim aColumn() As GXColumn
Dim nColumn As Long
Dim nTotalWidth As Long

Dim fmtCon As JSFmtCondition
   Call Grid_Init_Default(grdGather, True, True, True)
   
   Call AddGridColumn(aColumn, nColumn, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter)
   Call AddGridColumn(aColumn, nColumn, jgexText, jgexEditNone, "รหัส - กลุ่มเครื่องจักรกล", 6, jgexAlignLeft)
   Call AddGridColumn(aColumn, nColumn, jgexText, jgexEditNone, "เช่าสูงสุด(คัน)", 2, jgexAlignRight)
   Call AddGridColumn(aColumn, nColumn, jgexText, jgexEditNone, "เช่าต่ำสุด(คัน)", 2, jgexAlignRight)
   Call AddGridColumn(aColumn, nColumn, jgexText, jgexEditNone, "รหัส - กลุ่มเครื่องจักรกลทดแทน", 4, jgexAlignLeft)
   Call AddGridColumn(aColumn, nColumn, jgexText, jgexEditNone, "CHK_PASS", 0, jgexAlignLeft, , , False)
   nTotalWidth = 15
   
   
   Call CrateGrid(grdGather, aColumn, nTotalWidth)
   
   Set mArrayGather = New CgrdArray
   Call mArrayGather.init(COL_GATHER.count)
   
   Set mGridGather = New CGridEX
   Call mGridGather.InitObject(grdGather, mArrayGather, , False)

   mGridGather.AutoSortColumn = False
   mGridGather.NotColumnResize = True
   grdGather.AllowEdit = False
   
   Set fmtCon = grdGather.FmtConditions.Add(COL_GATHER.CHK_PASS + 1, jgexEqual, "N")
   fmtCon.FormatStyle.BackColor = &HC0FFFF
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGridGather")
   Err.Raise gErrhandler.LastErrNo, "InitGridGather", gErrhandler.LastErrMsg
End Sub



Private Sub InitGrdEquip()
On Error GoTo ErrHandle
Dim aColumn() As GXColumn
Dim nColumn As Long
Dim nTotalWidth As Long

   Call Grid_Init_Default(grdEquip, False, True, True)
   
   Call AddGridColumn(aColumn, nColumn, jgexCheckBox, jgexEditCheckBox, "", 1, jgexAlignCenter)
   Call AddGridColumn(aColumn, nColumn, jgexText, jgexEditNone, "รหัส-กลุ่มเครื่องจักรกล", 6, jgexAlignLeft)
   Call AddGridColumn(aColumn, nColumn, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 4, jgexAlignCenter)
   Call AddGridColumn(aColumn, nColumn, jgexText, jgexEditNone, "หมายเลขรหัสกรม", 4, jgexAlignCenter)
   Call AddGridColumn(aColumn, nColumn, jgexText, jgexEditNone, "ชื่อเครื่องจักรกล", 5, jgexAlignLeft)
   Call AddGridColumn(aColumn, nColumn, jgexText, jgexEditNone, "สมรรถนะ", 5, jgexAlignLeft)
   Call AddGridColumn(aColumn, nColumn, jgexText, jgexEditNone, "ยี่ห้อ", 4, jgexAlignLeft)
   Call AddGridColumn(aColumn, nColumn, jgexText, jgexEditNone, "หมายเลขทะเบียน", 4, jgexAlignLeft)
   
   Call AddGridColumn(aColumn, nColumn, jgexText, jgexEditNone, "ศูนย์ฯต้นสังกัด", 6, jgexAlignLeft)
   Call AddGridColumn(aColumn, nColumn, jgexText, jgexEditNone, "ศูนย์ฯผู้ให้เช่าปัจจุบัน", 6, jgexAlignLeft)

   nTotalWidth = 32
   
   Call CrateGrid(grdEquip, aColumn, nTotalWidth)
   
   Set mArrayEquip = New CgrdArray
   Call mArrayEquip.init(COL_EQUIP.count)
   
   Set mGridEquip = New CGridEX
   Call mGridEquip.InitObject(grdEquip, mArrayEquip, , False)

   mGridEquip.AutoSortColumn = False
   mGridEquip.NotColumnResize = True
   Call mGridEquip.Prompt_Add(COL_EQUIP.CHK + 1)
   
   grdEquip.AllowEdit = True
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrdEquip")
   Err.Raise gErrhandler.LastErrNo, "InitGrdEquip", gErrhandler.LastErrMsg
End Sub
Private Sub ClearGridEquip()
On Error GoTo ErrHandle
   
   If mArrayEquip.ItemCount > 0 Then
      mArrayEquip.Clear
      mGridEquip.Rebind
   End If
   cmdChoose.Enabled = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGridEquip")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub ChkGrid()
On Error GoTo ErrHandle
   Dim chkStr1 As String
   Dim chkStr2 As String
   Dim i As Long
   Dim j As Long
   
   cmdChoose.Enabled = False
   For i = 1 To mArrayEquip.ItemCount
      If Val(mArrayEquip(i, COL_EQUIP.CHK)) = 0 Then
         chkAll.value = vbUnchecked
         GoTo EXIT_FOR
      End If
   Next i
   
   If mArrayEquip.ItemCount > 0 Then chkAll.value = vbChecked

EXIT_FOR:
   
   For i = 1 To mArrayEquip.ItemCount
      If Val(mArrayEquip(i, COL_EQUIP.CHK)) <> 0 Then
         cmdChoose.Enabled = True
         Exit For
      End If
   Next i
   

'   For i = 1 To mArrayEquip.ItemCount
'
'      If val(mArrayEquip(i, COL_EQUIP.CHK)) = 0 Then
'         If i = grdEquip.row Then
'            For j = 1 To mArrayGather.ItemCount
'               chkStr1 = mArrayEquip(i, COL_EQUIP.EQ_TYPE_CODE) & "-" & mArrayEquip(i, COL_EQUIP.RENT_GROUP_CODE)
'               chkStr2 = mArrayGather(j, COL_GATHER.EQ_TYPE_CODE) & "-" & mArrayGather(j, COL_GATHER.RENT_GROUP_CODE)
'               chkStr2 = chkStr2 & "," & mArrayGather(j, COL_GATHER.INSTEAD_GROUP)
'               If InStr(1, chkStr2, chkStr1) <> 0 Then
'                  mArrayGather(j, COL_GATHER.COUNT_EQUIP) = val(mArrayGather(j, COL_GATHER.COUNT_EQUIP)) - 1
'                  If val(mArrayGather(j, COL_GATHER.COUNT_EQUIP)) < 0 Then mArrayGather(j, COL_GATHER.COUNT_EQUIP) = "0"
'                  Exit For
'               End If
'            Next j
'         End If
'         GoTo NEXT_LOOP
'      End If
'
'      For j = 1 To mArrayGather.ItemCount
'         chkStr1 = mArrayEquip(i, COL_EQUIP.EQ_TYPE_CODE) & "-" & mArrayEquip(i, COL_EQUIP.RENT_GROUP_CODE)
'         chkStr2 = mArrayGather(j, COL_GATHER.EQ_TYPE_CODE) & "-" & mArrayGather(j, COL_GATHER.RENT_GROUP_CODE)
'         chkStr2 = chkStr2 & "," & mArrayGather(j, COL_GATHER.INSTEAD_GROUP)
'         If InStr(1, chkStr2, chkStr1) <> 0 Then
'            mArrayGather(j, COL_GATHER.COUNT_EQUIP) = val(mArrayGather(j, COL_GATHER.COUNT_EQUIP)) + 1
'            Exit For
'         End If
'      Next j
'NEXT_LOOP:
'   Next i
'
'   For i = 1 To mArrayGather.ItemCount
'      If val(mArrayGather(i, COL_GATHER.MIN_QUANTITY)) <= val(mArrayGather(i, COL_GATHER.COUNT_EQUIP)) And val(mArrayGather(i, COL_GATHER.COUNT_EQUIP)) <= val(mArrayGather(i, COL_GATHER.MAX_QUANTITY)) Then
'         mArrayGather(i, COL_GATHER.CHK_PASS) = "Y"
'      Else
'         mArrayGather(i, COL_GATHER.CHK_PASS) = "N"
'      End If
'   Next i
'
'   i = grdGather.row
'   mGridGather.Rebind
'   grdGather.row = i
'
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChkGrid")
   Err.Raise gErrhandler.LastErrNo, "ChkGrid", gErrhandler.LastErrMsg
End Sub
Private Sub grdEquip_Click()
On Error GoTo ErrHandle
   Call LockFilling
   If grdEquip.COL <> COL_EQUIP.CHK + 1 Then GoTo BEFORE_EXIT

   Call mGridEquip.RefreshRowIndex(grdEquip.row)
   If Val(grdEquip.value(COL_EQUIP.CHK + 1)) = 0 Then
      chkAll.value = vbUnchecked
   End If
   Call ChkGrid
   
BEFORE_EXIT:
   Call UnLockFilling
   Exit Sub
ErrHandle:
   Call UnLockFilling
   Call gErrhandler.LogError(MODULE_NAME, "grdEquip_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEqTypeCode_Change()
On Error GoTo ErrHandle
   txtEqTypeName.Text = ""
   txtRentGroupCode.Text = ""
   txtRentGroupName.Text = ""
   Call ClearGridEquip
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEqTypeCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtEqTypeCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim eqName As String
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   
   If Not Validate_Lengh(txtEqTypeCode.Text, "รหัสเครื่องจักรกล", 2, 2, True) Then
      mLock.UnlockUI
      txtEqTypeCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   Call GetEng(eqName, txtEqTypeCode.Text)
   txtEqTypeName.Text = eqName
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEqTypeCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRentGroupCode_Change()
On Error GoTo ErrHandle
   txtRentGroupName.Text = ""
   Call ClearGridEquip
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRentGroupCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRentGroupCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim rentName As String
   
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
      
   If Not Validate_Lengh(txtEqTypeCode.Text, "รหัสเครื่องจักรกล", 2, 2, True) Then
      mLock.UnlockUI
      txtEqTypeCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Lengh(txtRentGroupCode.Text, "รหัสเครื่องจักรกล", 2, 2, True) Then
      mLock.UnlockUI
      txtRentGroupCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   Call GetRentGroup(txtEqTypeCode.Text, txtRentGroupCode.Text, rentName)
   txtRentGroupName.Text = rentName
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtRentGroupCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Function IsFilling() As Boolean
   IsFilling = (m_nLockFilling > 0)
End Function
Private Sub LockFilling()
   m_nLockFilling = m_nLockFilling + 1
End Sub
Private Sub UnLockFilling()
   m_nLockFilling = m_nLockFilling - 1
End Sub

