VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS414b 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหารหัสเครื่องจักรกล"
   ClientHeight    =   4935
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5775
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4935
   ScaleWidth      =   5775
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เพิ่ม รายการรหัสเครื่องจักรกล"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   1095
      Left            =   120
      TabIndex        =   7
      Top             =   120
      Width           =   5535
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   4320
         TabIndex        =   2
         Top             =   240
         Width           =   1100
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   4320
         TabIndex        =   3
         Top             =   600
         Width           =   1100
      End
      Begin EMS.SmartTextBox txtMachineBrandID 
         Height          =   315
         Left            =   1380
         TabIndex        =   0
         Top             =   300
         Width           =   315
         _ExtentX        =   556
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   16777215
         InputStyle      =   1
         MaxValue        =   0
         MaxLength       =   2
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
      Begin EMS.SmartTextBox txtMachineBrand 
         Height          =   315
         Left            =   1380
         TabIndex        =   1
         Top             =   660
         Width           =   2415
         _ExtentX        =   4260
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   16777215
         MaxValue        =   0
         MaxLength       =   50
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
      Begin VB.Label lblMachineBrandID 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสเครื่องจักรกล"
         Height          =   195
         Left            =   105
         TabIndex        =   9
         Top             =   300
         Width           =   1200
      End
      Begin VB.Label lblMachineBrand 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ชื่อเครื่องจักรกล"
         Height          =   195
         Left            =   195
         TabIndex        =   8
         Top             =   660
         Width           =   1110
      End
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   300
      Left            =   120
      TabIndex        =   5
      Top             =   4560
      Width           =   1100
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   300
      Left            =   4560
      TabIndex        =   6
      Top             =   4560
      Width           =   1100
   End
   Begin GridEX20.GridEX grdData 
      Height          =   3135
      Left            =   120
      TabIndex        =   4
      Top             =   1320
      Width           =   5565
      _ExtentX        =   9816
      _ExtentY        =   5530
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      MethodHoldFields=   -1  'True
      AllowColumnDrag =   0   'False
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   3
      Column(1)       =   "frmEMSS414b.frx":0000
      Column(2)       =   "frmEMSS414b.frx":0138
      Column(3)       =   "frmEMSS414b.frx":0244
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS414b.frx":0350
      FormatStyle(2)  =   "frmEMSS414b.frx":04AC
      FormatStyle(3)  =   "frmEMSS414b.frx":055C
      FormatStyle(4)  =   "frmEMSS414b.frx":0610
      FormatStyle(5)  =   "frmEMSS414b.frx":06E8
      FormatStyle(6)  =   "frmEMSS414b.frx":07A0
      ImageCount      =   0
      PrinterProperties=   "frmEMSS414b.frx":0880
   End
End
Attribute VB_Name = "frmEMSS414b"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const CONST_COL_COUNT = 3
Private Const CONST_SELECT = 0
Private Const CONST_EQ_TYPE_CODE = 1
Private Const CONST_EQ_TYPE_NAME = 2

Private mEq_type_code As String
Private mEq_type_name As String
Private mMode As Enum_ScrMode
Private mModel_code As String
Private mCheckClick As Boolean
Private mForm As Form
Private mServiceOption As String
Private mModel_weight_id As String

Private mDataArray As CgrdArray
Private mCArray As CgrdArray
Private mCGridEx As CGridEX

Private Const TITLE_NAME As String = "เพิ่มรหัสเครื่องจักรกลสำหรับรูปแบบค่าถ่วงน้ำหนัก"
Private Const MODULE_NAME As String = "frmEMSS414b"
Private Const SCREEN_ID = "EMSS414b"
Private mLock As clsLockUI

Public Property Let Model_code(ByVal pData As String)
On Error GoTo ErrHandle

   mModel_code = pData

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_MODEL_CODE")
   err.Raise gErrhandler.LastErrNo, "PropLet_MODEL_CODE", gErrhandler.LastErrMsg
End Property

Public Property Let SERVICE_OPTION(ByVal pData As String)
On Error GoTo ErrHandle

   mServiceOption = pData

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_SERVICE_OPTION")
   err.Raise gErrhandler.LastErrNo, "PropLet_SERVICE_OPTION", gErrhandler.LastErrMsg
End Property


Public Property Let MODEL_WEIGHT_ID(ByVal pData As String)
On Error GoTo ErrHandle

   mModel_weight_id = pData

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_MODEL_WEIGHT_ID")
   err.Raise gErrhandler.LastErrNo, "PropLet_MODEL_WEIGHT_ID", gErrhandler.LastErrMsg
End Property

Public Property Get DataArray() As CgrdArray
On Error GoTo ErrHandle

   Set DataArray = mDataArray

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_DataArray")
   err.Raise gErrhandler.LastErrNo, "PropGet_DataArray", gErrhandler.LastErrMsg
End Property

Public Property Let DataArray(ByVal pData As CgrdArray)
On Error GoTo ErrHandle

   Set mDataArray = pData

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_DataArray")
   err.Raise gErrhandler.LastErrNo, "PropLet_DataArray", gErrhandler.LastErrMsg
End Property

Public Property Let FormCall(pForm As Form)
On Error GoTo ErrHandle

   Set mForm = pForm
   
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_FormCall")
   err.Raise gErrhandler.LastErrNo, "PropLet_FormCall", gErrhandler.LastErrMsg
End Property

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim blnUnload As Boolean
   
   If Not InsertModelMake Then
      blnUnload = False
      GoTo BEFORE_EXIT
   End If

   Call mForm.LoadData(mModel_code)
   blnUnload = True

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   If blnUnload Then
      Unload Me
   End If
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClear_Click()
On Error GoTo ErrHandle
   
   txtMachineBrandID.Text = ""
   txtMachineBrand.Text = ""
   mCArray.Clear
   mCGridEx.DataClear
   grdData.Rebind
   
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

   Unload Me
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClose_Click")
   err.Raise gErrhandler.LastErrNo, "cmdClose_Click", gErrhandler.LastErrMsg
End Sub

Private Function InsertModelMake() As Boolean
On Error GoTo ErrHandle
   Dim i As Long
   Dim lngCount As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim pData(5) As String

   InsertModelMake = False
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   lngCount = 0
   For i = 1 To mCArray.ItemCount
      If mCArray.data(grdData.RowIndex(i), CONST_SELECT) = 1 Then
         lngCount = lngCount + 1
         If Not SASDAddVar_Array(gSASc, lngSin, "EQ_TYPE_CODE", mCArray.data(grdData.RowIndex(i), CONST_EQ_TYPE_CODE), lngCount - 1) Then
            GoTo BEFORE_EXIT
         End If
      End If
   Next i
   
   If lngCount = 0 Then
      MsgBox GetMsg(Reguire_OptionButton, "ที่ต้องการเพิ่ม"), vbExclamation, MSG_TITLE_CRITICAL
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "MODEL_WEIGHT_ID", mModel_weight_id) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "ROW_COUNTm", lngCount) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSASc, "E4_InsModelWeightMap", lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Insert(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   InsertModelMake = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InsertModelMake")
   err.Raise gErrhandler.LastErrNo, "InsertModelMake", gErrhandler.LastErrMsg
End Function

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If ValidateData Then
      If Not SearchModelMake Then
         mCArray.Clear
         mCGridEx.DataClear
         grdData.Rebind
         GoTo BEFORE_EXIT
      End If
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFind_Click")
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
   
   Call InitForm_Style(Me, True, True, True)
   Call CenterForm(Me)
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   
   Me.Caption = TITLE_NAME & space(1) & "[" & SCREEN_ID & "]"
   Call InitGrid
   cmdAdd.Enabled = False
   
   Screen.MousePointer = vbDefault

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

Private Sub InitGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

   Call Grid_Init_Default(grdData, False, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditNone, "", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสเครื่องจักรกล", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อเครื่องจักรกล", 6, jgexAlignLeft)
   
   m_TotalWidth = 10
      
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 480)
   
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = False
   grdData.ColumnAutoResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function SearchModelMake() As Boolean
On Error GoTo ErrHandle
   
   Dim i As Long
   Dim lngRecordCount As Long
   Dim lngRow As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   Dim pData() As String
   Dim strLike As String

   SearchModelMake = False
   
   strServiceName = "E4_SrhModelWeightMap"
   
   mCArray.Clear
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, lngSin, "SERVICE_OPTION", mServiceOption) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "MODEL_WEIGHT_ID", mModel_weight_id) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "EQ_TYPE_CODE", Trim$(txtMachineBrandID.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "EQ_TYPE_NAME", ReplaceStarWithPercent(txtMachineBrand.Text, strLike)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "EQ_TYPE_NAME_LIKE", strLike) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_Get(gSASc, lngSout, lngRetCode, strRetMsg, True) Then
      GoTo BEFORE_EXIT
   End If
   
   lngRecordCount = val(gSASc.SASDGetValue(lngSout, "ROW_COUNT"))
   ReDim pData(CONST_COL_COUNT - 1) As String
   
   For i = 1 To lngRecordCount

      lngRow = i - 1
      
      pData(CONST_SELECT) = 0
      pData(CONST_EQ_TYPE_CODE) = SASDGetValue_Array(gSASc, lngSout, "EQ_TYPE_CODE", lngRow)
      pData(CONST_EQ_TYPE_NAME) = SASDGetValue_Array(gSASc, lngSout, "EQ_TYPE_NAME", lngRow)
      
      If Not mCArray.Add(pData) Then
         GoTo BEFORE_EXIT
      End If
      
   Next i
   
   mCGridEx.Rebind
   grdData.ColumnAutoResize = True
   
   SearchModelMake = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "SearchModelMake")
   err.Raise gErrhandler.LastErrNo, "SearchModelMake", gErrhandler.LastErrMsg
End Function

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set frmEMSS414b = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_Click()
On Error GoTo ErrHandle

   Dim lngValue As Long
   Dim blnHaveSelect As Boolean
   Dim i As Long

   If grdData.ItemCount = 0 Then
      GoTo BEFORE_EXIT
   End If

   If mCheckClick Then
      lngValue = val(mCArray.data(grdData.RowIndex(grdData.Row), CONST_SELECT))
      lngValue = (lngValue + 1) Mod 2
      mCArray.data(grdData.RowIndex(grdData.Row), CONST_SELECT) = lngValue
      Call mCGridEx.RefreshRowIndex(grdData.RowIndex(grdData.Row))
      
'--- For Disabled cmdAdd When No Have Check(Grid) ---
      If lngValue = 0 Then
         For i = 1 To mCArray.ItemCount
            If val(mCArray.data(grdData.RowIndex(i), CONST_SELECT)) = 1 Then
               blnHaveSelect = True
               Exit For
            End If
         Next i
         If Not blnHaveSelect Then
            cmdAdd.Enabled = False
         End If
      Else
         cmdAdd.Enabled = True
      End If
'-------------------------------------------------------
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrHandle

   mCheckClick = False
   
   If grdData.ItemCount = 0 Then
      GoTo BEFORE_EXIT
   End If
   
   If grdData.HitTest(X, Y) <> jgexHTCell Then
      GoTo BEFORE_EXIT
   End If
   
   If grdData.ColFromPoint(X, Y).index <> CONST_SELECT + 1 Then
      GoTo BEFORE_EXIT
   End If
   
   mCheckClick = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_MouseDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False
   
   If Len(Trim$(txtMachineBrandID.Text)) = 0 And Len(Trim$(txtMachineBrand.Text)) = 0 Then
      MsgBox GetMsg(Require_Condition), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtMachineBrandID.Locked = False Then
         txtMachineBrandID.SetFocus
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
