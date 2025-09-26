VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS370 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาการโอนน้ำมันหล่อลื่น"
   ClientHeight    =   5925
   ClientLeft      =   2985
   ClientTop       =   2220
   ClientWidth     =   8985
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5925
   ScaleWidth      =   8985
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1665
      Left            =   70
      TabIndex        =   5
      Top             =   60
      Width           =   8820
      Begin VB.ComboBox cboDocStatus 
         Height          =   315
         Left            =   1320
         Style           =   2  'Dropdown List
         TabIndex        =   16
         Top             =   1080
         Width           =   2010
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   1
         Left            =   4360
         Style           =   1  'Graphical
         TabIndex        =   15
         Top             =   720
         Width           =   315
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   0
         Left            =   2440
         Style           =   1  'Graphical
         TabIndex        =   14
         TabStop         =   0   'False
         Top             =   720
         Width           =   315
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   7140
         TabIndex        =   1
         Top             =   600
         Width           =   1335
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   7140
         TabIndex        =   0
         Top             =   240
         Width           =   1335
      End
      Begin EMS.SmartTextBox txtDocNo 
         Height          =   315
         Left            =   1320
         TabIndex        =   9
         Top             =   360
         Width           =   1965
         _ExtentX        =   3466
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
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
         Left            =   1320
         TabIndex        =   11
         Top             =   720
         Width           =   1125
         _ExtentX        =   1984
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   1
         Left            =   3240
         TabIndex        =   12
         Top             =   720
         Width           =   1125
         _ExtentX        =   1984
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "สถานะ"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   2
         Left            =   795
         TabIndex        =   13
         Top             =   1140
         Width           =   465
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "การโอนเลขที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   1
         Left            =   330
         TabIndex        =   10
         Top             =   360
         Width           =   915
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่จัดทำ"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   0
         Left            =   570
         TabIndex        =   8
         Top             =   720
         Width           =   690
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   3
         Left            =   3000
         TabIndex        =   7
         Top             =   780
         Width           =   180
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "ขนาด/ลักษณะ"
         ForeColor       =   &H000000FF&
         Height          =   195
         Index           =   4
         Left            =   960
         TabIndex        =   6
         Top             =   2325
         Width           =   990
      End
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   60
      TabIndex        =   3
      Top             =   5445
      Width           =   1230
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   7680
      TabIndex        =   4
      Top             =   5445
      Width           =   1230
   End
   Begin GridEX20.GridEX grdData 
      Height          =   3510
      Left            =   60
      TabIndex        =   2
      Top             =   1815
      Width           =   8835
      _ExtentX        =   15584
      _ExtentY        =   6191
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
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmEMSS370.frx":0000
      FormatStyle(2)  =   "frmEMSS370.frx":015C
      FormatStyle(3)  =   "frmEMSS370.frx":020C
      FormatStyle(4)  =   "frmEMSS370.frx":02C0
      FormatStyle(5)  =   "frmEMSS370.frx":0398
      FormatStyle(6)  =   "frmEMSS370.frx":0450
      FormatStyle(7)  =   "frmEMSS370.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmEMSS370.frx":0550
   End
End
Attribute VB_Name = "frmEMSS370"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS370"
Private Const TITLE_NAME = "ค้นหาการโอนน้ำมันหล่อลื่น"
Private Const SCREEN_ID = "EMSS370"

Private Const CONST_COL_COUNT = 9

Private Const CONST_PETROL_TRANSFER_ID = 0
Private Const CONST_DOC_NO = 1
Private Const CONST_DOC_DATE = 2
Private Const CONST_TRANS_DATE = 3
Private Const CONST_REC_DATE = 4
Private Const CONST_FROM_DESC = 5
Private Const CONST_TO_DESC = 6
Private Const CONST_Doc_Status = 7
Private Const CONST_PETROL_CONTROL_ID = 8

Private Const CONST_TRANS_DOC_STATUS_O = "O"    'จัดทำเอกสาร
Private Const CONST_TRANS_DOC_STATUS_S = "S"    'ยืนยันการโอน
Private Const CONST_TRANS_DOC_STATUS_C = "C"    'รับโอนแล้ว

Private Const CONST_TRANS_TYPE_LOST = "L"
Private Const CONST_TRANS_TYPE_TRANSFER = "T"
Private Const CONST_TRANS_TYPE_LOST_DESC = "สูญไป"
Private Const CONST_TRANS_TYPE_TRANSFER_DESC = "โอน"


Private mCArray As CgrdArray
Private mCGridEx As CGridEX

Private mSelected As Boolean
Private mPetrolControlID As String
Private mDocNO As String
Private mServiceOption As String
Private mServiceType As String
Private mDohId As String
Private mStatus As String

'###############################################
'##                                              Property                                                    ##
'###############################################

Public Property Get Selected() As Boolean
   Selected = mSelected
End Property

Public Property Get DocNo() As String
   DocNo = mDocNO
End Property

Public Property Get PetrolControlID() As String
   PetrolControlID = mPetrolControlID
End Property

Public Property Let PetrolControlID(id As String)
   mPetrolControlID = id
End Property

Public Property Let serviceOption(sOption As String)
   mServiceOption = sOption
End Property

Public Property Let DohID(pDohID As String)
   mDohId = pDohID
End Property

Public Property Let servicetype(sType As String)
   mServiceType = sType
End Property

Public Property Let Status(pStatus As String)
   mStatus = pStatus
End Property

'###############################################
'##                                          Form Event                                                  ##
'###############################################

Private Sub Form_Load()
On Error GoTo ErrHandle

   Set mLock = New clsLockUI
   Call mLock.init(Me)
   Call InitForm_Style(Me, True, True)
   
   Me.Caption = TITLE_NAME & " [" & SCREEN_ID & "]"
   
   Call InitGrid
   Call InitData
   Call SetTabIndex
   Call SetInitControlProperty
   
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
   Set mLock = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'###############################################
'##                                Command Button Event                                    ##
'###############################################

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not ValidateData Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SearchPetrolTransfer Then
      GoTo BEFORE_EXIT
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

Private Sub cmdClear_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearField
   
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

Private Sub cmdChoose_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call MyChooseClick
   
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

Private Sub cmdClose_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   mSelected = False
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

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle

   Call ClickCalendar(mskDate(Index))
   
   Me.enabled = True
   If mskDate(Index).enabled Then
      mskDate(Index).SetFocus
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'###############################################
'##                                     Common Event                                               ##
'###############################################

Private Sub SetTabIndex()
On Error GoTo ErrHandle

   Dim Index As Integer
   
   Index = 0
   txtDocNo.TabIndex = Index
   Index = Index + 1
   mskDate(0).TabIndex = Index
   Index = Index + 1
   cmdDate(0).TabIndex = Index
   Index = Index + 1
   mskDate(1).TabIndex = Index
   Index = Index + 1
   cmdDate(1).TabIndex = Index
   Index = Index + 1
   cboDocStatus.TabIndex = Index
   Index = Index + 1
   cmdSearch.TabIndex = Index
   Index = Index + 1
   cmdClear.TabIndex = Index
   Index = Index + 1
   grdData.TabIndex = Index
   Index = Index + 1
   cmdChoose.TabIndex = Index
   Index = Index + 1
   cmdClose.TabIndex = Index

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub SetInitControlProperty()
On Error GoTo ErrHandle
   
   txtDocNo.InputStyle = eNormal
   txtDocNo.MaxLength = 20
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetInitControlProperty")
   err.Raise gErrhandler.LastErrNo, "SetInitControlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub grdData_DblClick()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If grdData.ItemCount = 0 Then
      GoTo BEFORE_EXIT
   End If
   
   Call MyChooseClick
   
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

'###############################################
'##                                         Sub & Function                                            ##
'###############################################

Private Sub MyChooseClick()
On Error GoTo ErrHandle
   
   mDocNO = mCArray(grdData.row, CONST_DOC_NO)
   mPetrolControlID = mCArray(grdData.row, CONST_PETROL_CONTROL_ID)
   mSelected = True
   Unload Me
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyChooseClick")
   err.Raise gErrhandler.LastErrNo, "MyChooseClick", gErrhandler.LastErrMsg
End Sub

Private Sub InitData()
On Error GoTo ErrHandle
   
   Dim i As Integer
   
    For i = 0 To cmdDate.count - 1
        cmdDate(i).Picture = LoadResPicture("CALENDAR", 0)
    Next i
    
    cboDocStatus.Clear
    cboDocStatus.AddItem "จัดทำเอกสาร"
    cboDocStatus.AddItem "ยืนยันการโอน"
    cboDocStatus.AddItem "รับโอนแล้ว"
    cboDocStatus.AddItem "ทั้งหมด"
    cboDocStatus.listindex = 3
    
   If mStatus = CONST_TRANS_DOC_STATUS_S Then
      cboDocStatus.listindex = 1
      cboDocStatus.enabled = False
   End If
    
    Screen.MousePointer = vbDefault
    cmdChoose.enabled = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitData")
   err.Raise gErrhandler.LastErrNo, "InitData", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control
            
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      ElseIf TypeOf obj Is MaskEdBox Then
         obj.Text = gConstMskDate
      End If
   Next
   
   cboDocStatus.listindex = 3
   cmdChoose.enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub InitGrid()
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PETROL_TRANSFER_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่การโอน", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จัดทำ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที๋โอน", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่รับโอน", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จาก", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ถึง", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PETROL_CONTROL_ID", 0, jgexAlignCenter, , , False)

   m_TotalWidth = 18

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)

   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   Call mCGridEx.Rebind

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True

BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
    err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function SearchPetrolTransfer() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim i As Integer
   Dim lngRowCount As Long
   Dim lngColCount As Long
   
   Dim pData() As String
   Dim cls As clsPipeData

   SearchPetrolTransfer = False
   
   strServiceName = "E3_SrhPetrolTransfer"
   
   mCArray.Clear
   mCGridEx.Rebind

   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   
   
   'Add Var
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_OPTION", mServiceOption) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "PETROL_CONTROL_ID", Trim$(mPetrolControlID)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "DOC_NO", Trim$(txtDocNo.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Trim$(mskDate(0).Text <> gConstMskDate) Then
      If Not SASDAddVar(gSASc, lngSin, "DOC_DATE_FROM", DateDMY2YMD(Trim$(mskDate(0).Text))) Then
         GoTo BEFORE_EXIT
      End If
   End If
   If Trim$(mskDate(1).Text <> gConstMskDate) Then
      If Not SASDAddVar(gSASc, lngSin, "DOC_DATE_TO", DateDMY2YMD(Trim$(mskDate(1).Text))) Then
         GoTo BEFORE_EXIT
      End If
   End If
   If Not SASDAddVar(gSASc, lngSin, "DOC_STATUS", EncodeDocStatus(cboDocStatus.listindex)) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_TYPE", mServiceType) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "TRANS_TYPE", CONST_TRANS_TYPE_TRANSFER) Then
      GoTo BEFORE_EXIT
   End If
   
   If mServiceOption = "R" Then
      If mServiceType = "B" Then
         If Not SASDAddVar(gSASc, lngSin, "DOH_ID_CAR", mDohId) Then
            GoTo BEFORE_EXIT
         End If
      End If
   End If

   'Call Service
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_List(gSASc, lngSout, lngRetCode, strRetMsg, True) Then
      GoTo BEFORE_EXIT
   End If
   
   If lngRetCode <> RET_OK Then
      GoTo BEFORE_EXIT
   End If
   
   lngRowCount = val(gSASc.SASDGetValue(lngSout, "ROW_COUNT"))
   lngColCount = val(gSASc.SASDGetValue(lngSout, "COL_COUNT"))
   ReDim pData(CONST_COL_COUNT - 1) As String
   
   Set cls = New clsPipeData
   
   With cls
      If Not .init(gSASc, ColumnPipe, lngRowCount, CONST_COL_COUNT, lngSout) Then
         GoTo BEFORE_EXIT
      End If
      
      Call .SetValue(CONST_PETROL_TRANSFER_ID, "PETROL_TRANSFER_ID")
      Call .SetValue(CONST_DOC_NO, "DOC_NO")
      Call .SetValue(CONST_DOC_DATE, "DOC_DATE")
      Call .SetValue(CONST_TRANS_DATE, "TRANS_DATE")
      Call .SetValue(CONST_REC_DATE, "REC_DATE")
      Call .SetValue(CONST_FROM_DESC, "FROM_DESC")
      Call .SetValue(CONST_TO_DESC, "TO_DESC")
      Call .SetValue(CONST_Doc_Status, "DOC_STATUS")
      Call .SetValue(CONST_PETROL_CONTROL_ID, "PETROL_CONTROL_ID")
      
      mCArray.Clear
      
      For i = 0 To lngRowCount - 1
         pData(CONST_PETROL_TRANSFER_ID) = .GetValue(CONST_PETROL_TRANSFER_ID)
         pData(CONST_DOC_NO) = .GetValue(CONST_DOC_NO)
         pData(CONST_DOC_DATE) = UserDateToThai(.GetValue(CONST_DOC_DATE))
         pData(CONST_TRANS_DATE) = UserDateToThai(.GetValue(CONST_TRANS_DATE))
         pData(CONST_REC_DATE) = UserDateToThai(.GetValue(CONST_REC_DATE))
         pData(CONST_FROM_DESC) = .GetValue(CONST_FROM_DESC)
         pData(CONST_TO_DESC) = .GetValue(CONST_TO_DESC)
         pData(CONST_Doc_Status) = DecodeDocStatus(.GetValue(CONST_Doc_Status))
         pData(CONST_PETROL_CONTROL_ID) = .GetValue(CONST_PETROL_CONTROL_ID)
         
         If Not mCArray.Add(pData) Then
            GoTo BEFORE_EXIT
         End If
      Next i
   
   End With
   
   mCGridEx.Rebind
   
   If mCArray.ItemCount > 0 Then
      cmdChoose.enabled = True
   Else
      cmdChoose.enabled = False
   End If
   
   SearchPetrolTransfer = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "SearchPetrolTransfer")
   err.Raise gErrhandler.LastErrNo, "SearchPetrolTransfer", gErrhandler.LastErrMsg
End Function

Private Function EncodeDocStatus(Index As Integer) As String
On Error GoTo ErrHandle
   
   Select Case Index
      Case 0
         EncodeDocStatus = CONST_TRANS_DOC_STATUS_O
      Case 1
         EncodeDocStatus = CONST_TRANS_DOC_STATUS_S
      Case 2
         EncodeDocStatus = CONST_TRANS_DOC_STATUS_C
      Case Else
         EncodeDocStatus = ""
   End Select

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EncodeStatus")
   err.Raise gErrhandler.LastErrNo, "EncodeStatus", gErrhandler.LastErrMsg
End Function

Private Function DecodeDocStatus(value As String) As String
On Error GoTo ErrHandle
   
   Select Case value
      Case CONST_TRANS_DOC_STATUS_O
         DecodeDocStatus = "จัดทำเอกสาร"
      Case CONST_TRANS_DOC_STATUS_S
         DecodeDocStatus = "ยืนยันการโอน"
      Case CONST_TRANS_DOC_STATUS_C
         DecodeDocStatus = "รับโอนแล้ว"
      Case Else
         DecodeDocStatus = ""
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeDocStatus")
   err.Raise gErrhandler.LastErrNo, "DecodeDocStatus", gErrhandler.LastErrMsg
End Function

Private Function ValidateData()
On Error GoTo ErrHandle
   
   Dim obj As control
   Dim blnRequireCondition As Boolean
   
   ValidateData = False
   
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         If Len(Trim$(obj.Text)) > 0 Then
            blnRequireCondition = True
         End If
      ElseIf TypeOf obj Is MaskEdBox Then
         If obj.Text <> gConstMskDate Then
            blnRequireCondition = True
         End If
      ElseIf TypeOf obj Is OptionButton Then
         If obj.value = True Then
            blnRequireCondition = True
         End If
      End If
   Next
   
   If Not blnRequireCondition Then
      MsgBox GetMsg(Require_Condition), vbExclamation, MSG_TITLE_EXCLAMATION
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateMaskedDate(mskDate(0), "วันที่จัดทำ (จาก) ", False) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateMaskedDate(mskDate(1), "วันที่จัดทำ (ถึง) ", False) Then
       GoTo BEFORE_EXIT
   End If
   
   If Not CheckDateFromTo(mskDate(0).Text, mskDate(1).Text, "วันที่จัดทำ (จาก) ", "วันที่จัดทำ (ถึง) ") Then
      GoTo BEFORE_EXIT
   End If
   
   ValidateData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function ValidateMaskedDate(obj As MaskEdBox, name As String, Optional ByVal isRequire As Boolean = True) As Boolean
On Error GoTo ErrHandle
   
   ValidateMaskedDate = False
   
   If Not Validate_Date(obj.Text, isRequire, , name, , False) Then
      Me.enabled = True
      If obj.enabled And obj.Visible Then
         obj.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   ValidateMaskedDate = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateMaskedDate")
   err.Raise gErrhandler.LastErrNo, "ValidateMaskedDate", gErrhandler.LastErrMsg
End Function

