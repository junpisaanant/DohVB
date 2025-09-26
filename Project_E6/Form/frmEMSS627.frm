VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS627 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาผู้จำหน่าย"
   ClientHeight    =   5925
   ClientLeft      =   2985
   ClientTop       =   2220
   ClientWidth     =   8400
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5925
   ScaleWidth      =   8400
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1155
      Left            =   90
      TabIndex        =   7
      Top             =   60
      Width           =   8235
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   6780
         TabIndex        =   3
         Top             =   600
         Width           =   1335
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   6780
         TabIndex        =   2
         Top             =   240
         Width           =   1335
      End
      Begin EMS.SmartTextBox txtSupNo 
         Height          =   315
         Left            =   2235
         TabIndex        =   0
         Top             =   300
         Width           =   795
         _ExtentX        =   1402
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin EMS.SmartTextBox txtSupName 
         Height          =   315
         Left            =   2235
         TabIndex        =   1
         Top             =   675
         Width           =   3915
         _ExtentX        =   6906
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   50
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
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสผู้จำหน่าย / ผู้รับจ้าง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   465
         TabIndex        =   9
         Top             =   300
         Width           =   1710
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ชื่อผู้จำหน่าย / ผู้รับจ้าง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   555
         TabIndex        =   8
         Top             =   735
         Width           =   1620
      End
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   60
      TabIndex        =   5
      Top             =   5445
      Width           =   1230
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   7065
      TabIndex        =   6
      Top             =   5445
      Width           =   1230
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4020
      Left            =   60
      TabIndex        =   4
      Top             =   1305
      Width           =   8250
      _ExtentX        =   14552
      _ExtentY        =   7091
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      HideSelection   =   2
      HeaderStyle     =   3
      MethodHoldFields=   -1  'True
      AllowColumnDrag =   0   'False
      AllowEdit       =   0   'False
      BorderStyle     =   2
      GroupByBoxVisible=   0   'False
      RowHeaders      =   -1  'True
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS627.frx":0000
      FormatStyle(2)  =   "frmEMSS627.frx":015C
      FormatStyle(3)  =   "frmEMSS627.frx":020C
      FormatStyle(4)  =   "frmEMSS627.frx":02C0
      FormatStyle(5)  =   "frmEMSS627.frx":0398
      FormatStyle(6)  =   "frmEMSS627.frx":0450
      ImageCount      =   0
      PrinterProperties=   "frmEMSS627.frx":0530
   End
End
Attribute VB_Name = "frmEMSS627"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS627"
Private Const TITLE_NAME = "ผู้จำหน่ายทั้งหมด"
Private Const SCREEN_ID = "EMSS627"

Private Const CONST_COL_COUNT = 20

Private Const CONST_ORG_ID = 0
Private Const CONST_SUP_CODE = 1
Private Const CONST_SUP_NAME = 2
Private Const CONST_ADDRESS = 3
Private Const CONST_PRV_ID = 4
Private Const CONST_POST_CODE = 5
Private Const CONST_PHONE = 6
Private Const CONST_FAX = 7
Private Const CONST_REMARK = 8
Private Const CONST_STATUS = 9
Private Const CONST_CREATE_USER = 10
Private Const CONST_CREATE_DATE = 11
Private Const CONST_UPDATE_USER = 12
Private Const CONST_UPDATE_DATE = 13
Private Const CONST_SUP_ID = 14
Private Const CONST_OK = 15
Private Const CONST_PRV_NAME = 16

Private Const CONST_BOOK_NO = 17
Private Const CONST_BOOK_NAME = 18
Private Const CONST_BANK_NAME = 19

Private mCArray As CgrdArray
Private mCGridEx As CGridEX

Private mSUPPLIER_ID As String
Private mSUPPLIER_CODE As String
Private mSUPPLIER_NAME As String
Private mSUPPLIER_ADDRESS As String
Private mSUPPLIER_PROVINCE As String

Private mSUPP_BOOK_NAME As String
Private mSUPP_BOOK_NO As String
Private mSUPP_BANK_NAME As String

Private m_lMousePointer As Long
Private m_colClsSup As Collection

Private iModeOld As Enum_ScrMode

Private sSTATUS_ALL As String
Private m_blnChoose As Boolean

Private lost_focus_doc_no As String


'##################################################################################################
'### Property #### Property #### Property #### Property #### Property #### Property #### Property #
'##################################################################################################
Public Property Get Choose() As String
   Choose = m_blnChoose
End Property

Public Property Get ColClsSup() As Collection
   Set ColClsSup = m_colClsSup
End Property

Public Property Let ModeOld(pData As Enum_ScrMode)
   iModeOld = pData
End Property

Public Property Get ModeOld() As Enum_ScrMode
   ModeOld = iModeOld
End Property
Public Property Get gSUPPLIER_ID() As String
   gSUPPLIER_ID = mSUPPLIER_ID
End Property
Public Property Get gSUPPLIER_CODE() As String
   gSUPPLIER_CODE = mSUPPLIER_CODE
End Property

Public Property Get gSUPPLIER_NAME() As String
   gSUPPLIER_NAME = mSUPPLIER_NAME
End Property
Public Property Get gSUPPLIER_ADDRESS() As String
   gSUPPLIER_ADDRESS = mSUPPLIER_ADDRESS
End Property

Public Property Get gSUPPLIER_PROVINCE() As String
   gSUPPLIER_PROVINCE = mSUPPLIER_PROVINCE
End Property

Public Property Let lSTATUS_ALL(pData As String)
   sSTATUS_ALL = pData
End Property

Public Property Get gBookNo() As String
   gBookNo = mSUPP_BOOK_NO
End Property

Public Property Get gBookName() As String
   gBookName = mSUPP_BOOK_NAME
End Property

Public Property Get gBankName() As String
   gBankName = mSUPP_BANK_NAME
End Property

'#################################################################################################
'##########  InterFace  ##########  InterFace  ##########  InterFace  ###########  InterFace  ####
'#################################################################################################
'-------------------------------------------------------------------------------------------------
'                                           Command_Button_Event
'-------------------------------------------------------------------------------------------------
Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
 
   Call ClearField
   mLock.UnlockUI
   txtSupNo.SetFocus
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdChoose_Click()
On Error GoTo ErrHandle
      
   If MyChooseClick Then
      Me.Hide
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdChoose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function MyChooseClick() As Boolean
On Error GoTo ErrHandle
Dim oSupplier As clsSupplier
   MyChooseClick = False
   If Not grdData.Rowcount > 0 Then GoTo BEFORE_EXIT
   Set oSupplier = New clsSupplier
   Set m_colClsSup = New Collection
   With grdData
      oSupplier.SupID = val(mCArray(.row, CONST_SUP_ID))
      mSUPPLIER_ID = mCArray(.row, CONST_SUP_ID)
      oSupplier.SupCode = mCArray(.row, CONST_SUP_CODE)
      mSUPPLIER_CODE = mCArray(.row, CONST_SUP_CODE)
      oSupplier.SupName = mCArray(.row, CONST_SUP_NAME)
      mSUPPLIER_NAME = mCArray(.row, CONST_SUP_NAME)
      oSupplier.Address = mCArray(.row, CONST_ADDRESS)
      mSUPPLIER_ADDRESS = mCArray(.row, CONST_ADDRESS)
      oSupplier.ProvinceID = mCArray(.row, CONST_PRV_ID)
      oSupplier.ProvinceName = mCArray(.row, CONST_PRV_NAME)
      mSUPPLIER_PROVINCE = oSupplier.ProvinceName
      oSupplier.PostCode = mCArray(.row, CONST_POST_CODE)
      oSupplier.Phone = mCArray(.row, CONST_PHONE)
      oSupplier.Fax = mCArray(.row, CONST_FAX)
      oSupplier.REMARK = mCArray(.row, CONST_REMARK)
      oSupplier.Status = mCArray(.row, CONST_STATUS)
      oSupplier.CrUser = mCArray(.row, CONST_CREATE_USER)
      oSupplier.CrDate = mCArray(.row, CONST_CREATE_DATE)
      oSupplier.UUser = mCArray(.row, CONST_UPDATE_USER)
      oSupplier.UDate = mCArray(.row, CONST_UPDATE_DATE)
      
      mSUPP_BOOK_NAME = mCArray(.row, CONST_BOOK_NAME)
      mSUPP_BOOK_NO = mCArray(.row, CONST_BOOK_NO)
      mSUPP_BANK_NAME = mCArray(.row, CONST_BANK_NAME)
      
      oSupplier.bookName = mCArray(.row, CONST_BOOK_NAME)
      oSupplier.bookNo = mCArray(.row, CONST_BOOK_NO)
      oSupplier.bankName = mCArray(.row, CONST_BANK_NAME)
      
      m_colClsSup.Add oSupplier
   End With
   m_blnChoose = True
   MyChooseClick = True
BEFORE_EXIT:
   Set oSupplier = Nothing
   Exit Function
ErrHandle:
   Set oSupplier = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "MyChooseClick")
   Err.Raise gErrhandler.LastErrNo, "MyChooseClick", gErrhandler.LastErrMsg
End Function

Private Sub cmdClose_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   m_blnChoose = False
   Unload Me
      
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
   If MySearchClick Then
      If grdData.Enabled Then
         If grdData.ItemCount > 0 Then
            mLock.UnlockUI
            grdData.SetFocus
            grdData.row = 1
         End If
      End If
   Else
      Call GridRebind(0)
   End If
   
   If Trim$(txtSupNo.Text) <> "" Then
      lost_focus_doc_no = Trim$(txtSupNo.Text)
   Else
      lost_focus_doc_no = Trim$(txtSupName.Text)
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

Private Function MySearchClick() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim lngOutCode As Long
Dim Rowcount As Long
Dim sData As String
Dim sCode As String
Dim sName As String
Dim sHaveLike As String
Dim sSTATUS As String
Dim pData() As String
Dim i As Long
Dim blnCondition As Boolean

   MySearchClick = False
   
   sCode = Trim$(txtSupNo.Text)
   sName = Trim$(txtSupName.Text)
   sSTATUS = "Y"
   sHaveLike = "N"
   
   mCArray.Clear
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
   blnCondition = False
   If Not sCode = "" Then
      blnCondition = True
      If Not SASDAddVar(gSASc, pSASD, "SUPPLIER_CODE", sCode) Then GoTo BEFORE_EXIT
   End If
   If Not sName = "" Then
      blnCondition = True
      Call ReplaceStarWithPercent(sName, sHaveLike)
      If Not SASDAddVar(gSASc, pSASD, "SUPPLIER_NAME", sName) Then GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "SUPPLIER_NAME_LIKE", sHaveLike) Then GoTo BEFORE_EXIT
   
   If Not blnCondition Then
       Call MsgBox(GetMsg(Require_Condition), vbExclamation, MSG_TITLE_EXCLAMATION)
       GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", "1") Then GoTo BEFORE_EXIT
   
   If sSTATUS_ALL <> "Y" Then
      If Not SASDAddVar(gSASc, pSASD, "STATUS", sSTATUS) Then GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
'    If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSASc, "E6_LstSupplier", pSASD, lngOutCode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_List(gSASc, lngOutCode, , , True) Then
      mLock.UnlockUI
      txtSupNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   sData = gSASc.SASDGetValue(lngOutCode, "ROWS")
   Rowcount = val(sData)

   ReDim pData(CONST_COL_COUNT - 1) As String

   For i = 0 To Rowcount - 1
      pData(CONST_ORG_ID) = gSASc.SASDGetValue(lngOutCode, "ORG_ID" & "[" & i & "]")
      pData(CONST_SUP_CODE) = gSASc.SASDGetValue(lngOutCode, "SUPPLIER_CODE" & "[" & i & "]")
      pData(CONST_SUP_NAME) = gSASc.SASDGetValue(lngOutCode, "SUPPLIER_NAME" & "[" & i & "]")
      pData(CONST_ADDRESS) = gSASc.SASDGetValue(lngOutCode, "ADDRESS" & "[" & i & "]")
      pData(CONST_PRV_ID) = gSASc.SASDGetValue(lngOutCode, "PRV_ID" & "[" & i & "]")
      pData(CONST_POST_CODE) = gSASc.SASDGetValue(lngOutCode, "POST_CODE" & "[" & i & "]")
      pData(CONST_PHONE) = gSASc.SASDGetValue(lngOutCode, "PHONE" & "[" & i & "]")
      pData(CONST_FAX) = gSASc.SASDGetValue(lngOutCode, "FAX" & "[" & i & "]")
      pData(CONST_REMARK) = gSASc.SASDGetValue(lngOutCode, "REMARK" & "[" & i & "]")
      pData(CONST_STATUS) = gSASc.SASDGetValue(lngOutCode, "STATUS" & "[" & i & "]")
      pData(CONST_CREATE_USER) = gSASc.SASDGetValue(lngOutCode, "CREATE_USER" & "[" & i & "]")
      pData(CONST_CREATE_DATE) = BCDate(gSASc.SASDGetValue(lngOutCode, "CREATE_DATETIME" & "[" & i & "]"))
      pData(CONST_UPDATE_USER) = gSASc.SASDGetValue(lngOutCode, "UPDATE_USER" & "[" & i & "]")
      pData(CONST_UPDATE_DATE) = BCDate(gSASc.SASDGetValue(lngOutCode, "UPDATE_DATETIME" & "[" & i & "]"))
      pData(CONST_SUP_ID) = gSASc.SASDGetValue(lngOutCode, "SUPPLIER_ID" & "[" & i & "]")
      
      pData(CONST_BOOK_NO) = gSASc.SASDGetValue(lngOutCode, "BOOK_NO" & "[" & i & "]")
      pData(CONST_BOOK_NAME) = gSASc.SASDGetValue(lngOutCode, "BOOK_NAME" & "[" & i & "]")
      pData(CONST_BANK_NAME) = gSASc.SASDGetValue(lngOutCode, "BANK_NAME" & "[" & i & "]")
      
      If pData(CONST_STATUS) = "Y" Then
         pData(CONST_OK) = gOK
      ElseIf pData(CONST_STATUS) = "N" Then
         pData(CONST_OK) = gCancel
      End If
      pData(CONST_PRV_NAME) = gSASc.SASDGetValue(lngOutCode, "PRV_NAME" & "[" & i & "]")
      mCArray.Add pData
   Next i

   mCGridEx.Rebind
   MySearchClick = True

   If grdData.Rowcount <> 0 Then
      cmdChoose.Enabled = True
   End If

   If Not SASDFree(gSASc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MySearchClick")
   Err.Raise gErrhandler.LastErrNo, "MySearchClick", gErrhandler.LastErrMsg
End Function

'-------------------------------------------------------------------------------------------------
'                                           Form_Event
'-------------------------------------------------------------------------------------------------
Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   Me.Caption = TITLE_NAME & " [" & SCREEN_ID & "]"
   Call InitForm_Style(Me, True, True)
   Call InitGrid
   cmdChoose.Enabled = False
   m_lMousePointer = Screen.MousePointer
   Screen.MousePointer = vbDefault
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   Set mCArray = Nothing
   Set mCGridEx = Nothing
   Set m_colClsSup = Nothing
   Set mLock = Nothing
   Screen.MousePointer = vbDefault
   Set frmEMSS627 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



'------------------------------------------------------------------------------------------------
'                                           Grid_Event
'------------------------------------------------------------------------------------------------
Private Sub grdData_DblClick()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If gGrdHitTest Then
      If grdData.ItemCount = 0 Then GoTo BEFORE_EXIT
      If MyChooseClick Then
         Me.Hide
      End If
   End If
   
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
Private Sub grdData_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle

   If KeyCode = vbKeyReturn Then
      KeyCode = 0
      Call MyChooseClick
      Me.Hide
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrHandle
   If Not grdData.HitTest(X, Y) = jgexHTColumnHeader Then
      gGrdHitTest = True
   Else
      gGrdHitTest = False
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_MouseUp")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'##################################################################################################
'#####  Process Function  #####  Process Function  #####  Process Function  #####  Process Function
'##################################################################################################
Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control
            
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      End If
      If TypeOf obj Is MaskEdBox Then
         If obj.Text <> gConstMskDate Then
            obj.Text = gConstMskDate
         End If
      End If
   Next
   Call GridRebind(0)
   lost_focus_doc_no = ""
   cmdChoose.Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub GridRebind(Item As Long)
On Error GoTo ErrHandle

   grdData.ItemCount = Item
   grdData.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GridRebind")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub InitGrid()
On Error GoTo ErrHandle
Dim i As Long
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray
   Call Grid_Init_Default(grdData, True, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสผู้จำหน่าย / ผู้รับจ้าง", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อผู้จำหน่าย / ผู้รับจ้าง", 11, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   m_TotalWidth = 22

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)


   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   Call mCGridEx.Rebind

   mCGridEx.ColumnFormat(CONST_SUP_CODE + 1) = cfNone
   mCGridEx.ColumnFormat(CONST_SUP_NAME + 1) = cfNone
   mCGridEx.ColumnFormat(CONST_STATUS + 1) = cfNone
     
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True

BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
    Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub



Private Sub txtSupName_Change()
On Error GoTo ErrHandle
   If lost_focus_doc_no <> "" Then
      lost_focus_doc_no = ""
            
      If grdData.ItemCount > 0 Then
         cmdChoose.Enabled = False
         Call GridRebind(0)
      End If
      
      mLock.UnlockUI
      txtSupName.SetFocus
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtSupName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtSupName_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtSupName)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtSupName_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtSupNo_Change()
On Error GoTo ErrHandle
   If lost_focus_doc_no <> "" Then
      lost_focus_doc_no = ""
      
      If grdData.ItemCount > 0 Then
         cmdChoose.Enabled = False
         Call GridRebind(0)
      End If
      
      mLock.UnlockUI
      txtSupNo.SetFocus
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtSupNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtSupNo_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtSupNo)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtSupNo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
