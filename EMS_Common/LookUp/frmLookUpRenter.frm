VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmLookUpRenter 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Form1"
   ClientHeight    =   7155
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   10560
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7155
   ScaleWidth      =   10560
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   9270
      TabIndex        =   8
      Top             =   6690
      Width           =   1230
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   75
      TabIndex        =   7
      Top             =   6690
      Width           =   1230
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1365
      Left            =   75
      TabIndex        =   9
      Top             =   0
      Width           =   10425
      Begin EMS.SmartTextBox txtRentTypeCode 
         Height          =   315
         Left            =   1845
         TabIndex        =   1
         Top             =   585
         Width           =   735
         _ExtentX        =   1296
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
      Begin VB.ComboBox cboRentType 
         Height          =   315
         ItemData        =   "frmLookUpRenter.frx":0000
         Left            =   1845
         List            =   "frmLookUpRenter.frx":0002
         Style           =   2  'Dropdown List
         TabIndex        =   0
         Top             =   225
         Width           =   2655
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   8820
         TabIndex        =   5
         Top             =   585
         Width           =   1335
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   8820
         TabIndex        =   4
         Top             =   225
         Width           =   1335
      End
      Begin EMS.SmartTextBox txtRenterTaxId 
         Height          =   315
         Left            =   5520
         TabIndex        =   2
         Top             =   585
         Width           =   2175
         _ExtentX        =   3836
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
      Begin EMS.SmartTextBox txtRenterName 
         Height          =   315
         Left            =   1845
         TabIndex        =   3
         Top             =   945
         Width           =   2655
         _ExtentX        =   4683
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   100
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
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลขประจำตัวผู้เสียภาษี"
         Height          =   255
         Index           =   3
         Left            =   3600
         TabIndex        =   13
         Top             =   585
         Width           =   1815
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ชื่อผู้เช่า"
         Height          =   195
         Index           =   2
         Left            =   1215
         TabIndex        =   12
         Top             =   945
         Width           =   555
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ประเภทผู้เช่า"
         Height          =   195
         Index           =   1
         Left            =   855
         TabIndex        =   11
         Top             =   225
         Width           =   915
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "รหัสผู้เช่า"
         Height          =   195
         Index           =   0
         Left            =   1125
         TabIndex        =   10
         Top             =   585
         Width           =   645
      End
   End
   Begin GridEX20.GridEX grdData 
      Height          =   5190
      Left            =   75
      TabIndex        =   6
      Top             =   1380
      Width           =   10425
      _ExtentX        =   18389
      _ExtentY        =   9155
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      TabKeyBehavior  =   1
      HideSelection   =   2
      HeaderStyle     =   3
      MethodHoldFields=   -1  'True
      AllowEdit       =   0   'False
      BorderStyle     =   2
      GroupByBoxVisible=   0   'False
      RowHeaders      =   -1  'True
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmLookUpRenter.frx":0004
      FormatStyle(2)  =   "frmLookUpRenter.frx":00E4
      FormatStyle(3)  =   "frmLookUpRenter.frx":0240
      FormatStyle(4)  =   "frmLookUpRenter.frx":02F0
      FormatStyle(5)  =   "frmLookUpRenter.frx":03A4
      FormatStyle(6)  =   "frmLookUpRenter.frx":047C
      FormatStyle(7)  =   "frmLookUpRenter.frx":0534
      ImageCount      =   0
      PrinterProperties=   "frmLookUpRenter.frx":0554
   End
End
Attribute VB_Name = "frmLookUpRenter"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As ClsLockUI
Private Const MODULE_NAME = "frmLookUpRenter"
Private Const SCREEN_ID = "frmLookUpRenter"
Private Const TITLE_NAME = "ค้นหาผู้เช่า"

Private msData() As String
Private mlRowCount As Long
Private m_lMousePointer As Long
Private mArray As CgrdArray
Private mGridEX As CGridEX
Private isNotShowAllOrg As Boolean
   

Private Enum COL
   C_SEQ
   C_RENTER_TYPE_NAME
   C_RENTER_CODE
   C_RENTER_NAME
   C_RENTER_TAX_ID
   C_RENTER_ID
   C_RENTER_ADDR
   C_RENTER_TEL
   C_RENTER_FAX
   C_RENTER_TYPE
   C_COUNT
End Enum
Private mClsRenter As clsRenter
Private mCountRentType As Long
Private mRenterType As String
Private mRenterCode As String
Private mRenterName As String
Private mRenterID As String
Private mRenterTitleName As String
Private mRenterFirstName As String
Private mRenterLastName As String
Private mCancel As Boolean
Private mLockCbo As Boolean

Public Property Let LOCK_CBO(value As Boolean)
   mLockCbo = value
End Property
Public Property Let RENTER_TYPE(value As String)
   mRenterCode = value
End Property
Public Property Get Cancel() As Boolean
   Cancel = mCancel
End Property

Public Property Get RENTER_TYPE() As String
   RENTER_TYPE = mRenterType
End Property
Public Property Get RENTER_CODE() As String
   RENTER_CODE = mRenterCode
End Property
Public Property Get RENTER_NAME() As String
   RENTER_NAME = mRenterName
End Property
Public Property Get RENTER_ID() As String
   RENTER_ID = mRenterID
End Property
Public Property Get RENTER_TITLE_NAME() As String
   RENTER_TITLE_NAME = mRenterTitleName
End Property
Public Property Get RENTER_FIRST_NAME() As String
   RENTER_FIRST_NAME = mRenterFirstName
End Property
Public Property Get RENTER_LAST_NAME() As String
   RENTER_LAST_NAME = mRenterLastName
End Property
Public Property Let notShowAllOrg(value As Boolean)
   isNotShowAllOrg = value
End Property

Public Property Get pRenterData() As clsRenter
   Set pRenterData = mClsRenter
End Property

Private Sub initCombo()
On Error GoTo ErrHandle
   Dim i As Long
   i = 0

   
   If isNotShowAllOrg Then
      ReDim mRentType(3) As String
      cboRentType.AddItem ""
      mRentType(i) = ""
      i = i + 1
      Call cboRentType.AddItem(RENTER_TYPE_DESC_B)
      mRentType(i) = RENTER_TYPE_CODE_B
      i = i + 1
      Call cboRentType.AddItem(RENTER_TYPE_DESC_C)
      mRentType(i) = RENTER_TYPE_CODE_C
      i = i + 1
      Call cboRentType.AddItem(RENTER_TYPE_DESC_D)
      mRentType(i) = RENTER_TYPE_CODE_D
   Else
      ReDim mRentType(4) As String
      cboRentType.AddItem ""
      mRentType(i) = ""
      i = i + 1
      Call cboRentType.AddItem(RENTER_TYPE_DESC_A)
      mRentType(i) = RENTER_TYPE_CODE_A
      i = i + 1
      Call cboRentType.AddItem(RENTER_TYPE_DESC_B)
      mRentType(i) = RENTER_TYPE_CODE_B
      i = i + 1
      Call cboRentType.AddItem(RENTER_TYPE_DESC_C)
      mRentType(i) = RENTER_TYPE_CODE_C
      i = i + 1
      Call cboRentType.AddItem(RENTER_TYPE_DESC_D)
      mRentType(i) = RENTER_TYPE_CODE_D
   End If
   
   mCountRentType = i
   'cboRentType.listindex = 0

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "initCombo")
   err.Raise gErrhandler.LastErrNo, "initCombo", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
Dim i As Long
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mGridEX = New CGridEX
Set mArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)
   
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 6, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทผู้เช่า", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสผู้เช่า", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อผู้เช่า", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขประจำตัวผู้เสียภาษี", 4, jgexAlignCenter)

   m_TotalWidth = 43

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)

   Call mArray.Init(COL.C_COUNT)
   Call mGridEX.InitObject(grdData, mArray, , False)
   Call mGridEX.Rebind
   grdData.Columns(1).Width = 915
   grdData.Columns(2).Width = 2055
   grdData.Columns(3).Width = 1050
   grdData.Columns(4).Width = 3810
   grdData.Columns(5).Width = 2055

   mGridEX.AutoSortColumn = False
   mGridEX.NotColumnResize = True

BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
    err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub cboRentType_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearGrid

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboRentType_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdChoose_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call Choose
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdChoose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClear_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call CLearField
   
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

Private Sub CLearField()
On Error GoTo ErrHandle
   Dim obj As control
            
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      End If
   Next

   cboRentType.listindex = 0
   
   mArray.Clear
   mGridEX.Rebind

   mLock.UnlockUI: If cboRentType.Enabled Then cboRentType.SetFocus
   
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub cmdClose_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Me.Hide

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdClose_Click")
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
   If Not LoadData Then
      mArray.Clear
      mGridEX.DataClear
      mLock.UnlockUI
      If cboRentType.Visible And cboRentType.Enabled Then
         cboRentType.SetFocus
      ElseIf txtRentTypeCode.Visible And txtRentTypeCode.Enabled Then
         txtRentTypeCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   cmdChoose.Enabled = True
   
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
   Dim i As Long

   Set mLock = New ClsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Set mArray = New CgrdArray
   Set mGridEX = New CGridEX
   Call InitForm_Style(Me, True, True, True)
   Call initGrid
   Call initCombo
   mCancel = True
   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"

   cboRentType.Enabled = mLockCbo
   If mRenterCode <> "" Then
      cboRentType.Text = GetRenterTypeDesc(mRenterCode)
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

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pData() As String
Dim orgCode As String
Dim RowCount As Long
Dim pDataReturn() As String
Dim lngRowCount As Long, lngColCount As Long
Dim cls As clsPipeData
Dim taxIdLike As String
Dim taxId As String
Dim renterNameLike As String
Dim renterCode As String
Dim renterName As String
Dim RentType As String
Dim i As Long
Dim count As Long

   pSASD = gSaSc.SASDAlloc
   mArray.Clear
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   renterCode = Trim$(txtRentTypeCode.Text)
   renterName = ReplaceStarWithPercent(Trim$(txtRenterName.Text), renterNameLike)
   taxId = ReplaceStarWithPercent(Trim$(txtRenterTaxId.Text), taxIdLike)
   RentType = GetRenterTypeCode(cboRentType.Text)

   If Not SASDAddVar(gSaSc, pSASD, "RENTER_CODE", renterCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENTER_TYPE", RentType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENTER_NAME", Trim$(txtRenterName.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENTER_TAX_ID", Trim$(taxId)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "LST_OPTION", "1") Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A2_LstRenter", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION + 100, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   sData = SASDGetValue(gSaSc, rcode, "ROW_COUNT")
   RowCount = val(sData)
   If RowCount < 1 Then GoTo BEFORE_EXIT

   ReDim pData(COL.C_COUNT - 1) As String
   Set cls = New clsPipeData
   Call cls.Init(gSaSc, columnpipe, RowCount, COL.C_COUNT, rcode)
   Call cls.SetValue(COL.C_RENTER_ID, "RENTER_ID")
   Call cls.SetValue(COL.C_RENTER_CODE, "RENTER_CODE")
   Call cls.SetValue(COL.C_RENTER_NAME, "RENTER_NAME")
   Call cls.SetValue(COL.C_RENTER_TAX_ID, "RENTER_TAX_ID")
   Call cls.SetValue(COL.C_RENTER_ADDR, "RENTER_ADDR")
   Call cls.SetValue(COL.C_RENTER_TEL, "RENTER_TEL")
   Call cls.SetValue(COL.C_RENTER_FAX, "RENTER_FAX")
   Call cls.SetValue(COL.C_RENTER_TYPE, "RENTER_TYPE")
   
   count = 0
   For i = 0 To RowCount - 1
      pData(COL.C_SEQ) = i + 1
      pData(COL.C_RENTER_ID) = cls.GetValue(COL.C_RENTER_ID)
      pData(COL.C_RENTER_CODE) = cls.GetValue(COL.C_RENTER_CODE)
      pData(COL.C_RENTER_NAME) = cls.GetValue(COL.C_RENTER_NAME)
      pData(COL.C_RENTER_TAX_ID) = cls.GetValue(COL.C_RENTER_TAX_ID)
      pData(COL.C_RENTER_ADDR) = cls.GetValue(COL.C_RENTER_ADDR)
      pData(COL.C_RENTER_TEL) = cls.GetValue(COL.C_RENTER_TEL)
      pData(COL.C_RENTER_FAX) = cls.GetValue(COL.C_RENTER_FAX)
      pData(COL.C_RENTER_TYPE) = cls.GetValue(COL.C_RENTER_TYPE)
      pData(COL.C_RENTER_TYPE_NAME) = GetRenterTypeDesc(pData(COL.C_RENTER_TYPE))
      mArray.Add pData
   Next i

   mGridEX.Rebind
   LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function
Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
ValidateData = False
   


   If Trim$(txtRentTypeCode.Text) <> "" And Len(Trim$(txtRentTypeCode.Text)) < 5 Then
      Call GetResMsg(0, GetMsg(No_Data_Match, Label1(0).Caption, "ข้อมูลที่ระบุต้องมี 5 หลัก"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtRentTypeCode.SetFocus
      GoTo BEFORE_EXIT
   End If

ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function ClearGrid()
On Error GoTo ErrHandle
   
   If mArray.ItemCount > 0 Then
      mArray.Clear
      mGridEX.Rebind
   End If
   cmdChoose.Enabled = False
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Function Choose() As Boolean
On Error GoTo ErrHandle

   Dim row As Long
   
   row = grdData.row
   
   If row <= 0 Then GoTo BEFORE_EXIT
   Set mClsRenter = New clsRenter
   
   mRenterType = mArray(row, COL.C_RENTER_TYPE)
   mRenterCode = mArray(row, COL.C_RENTER_CODE)
   mRenterName = mArray(row, COL.C_RENTER_NAME)
   mRenterID = mArray(row, COL.C_RENTER_ID)
   mRenterTitleName = mArray(row, COL.C_RENTER_NAME)
   
   
   
   mClsRenter.sRenterID = mRenterID
   mClsRenter.sRenterCode = mRenterCode
   mClsRenter.sRenterName = mRenterName
   mClsRenter.sRenterType = mRenterType
   mClsRenter.sRenterAddr = mArray(row, COL.C_RENTER_ADDR)
   mClsRenter.sRenterTel = mArray(row, COL.C_RENTER_TEL)
   mClsRenter.sRenterFax = mArray(row, COL.C_RENTER_FAX)
   mClsRenter.sRenterTaxId = mArray(row, COL.C_RENTER_TAX_ID)
   
   mCancel = False
   Me.Hide
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Choose")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Sub grdData_DblClick()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Choose
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRenterName_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearGrid

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtRenterName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtRenterTaxId_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearGrid

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtRenterTaxId_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRentTypeCode_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If


   Call ClearGrid

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtRentTypeCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
