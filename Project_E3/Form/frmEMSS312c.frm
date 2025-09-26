VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS312c 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ลบรายการรหัสยี่ห้อ-รุ่น สำหรับรูปแบบบริการ"
   ClientHeight    =   4935
   ClientLeft      =   3270
   ClientTop       =   3510
   ClientWidth     =   6465
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4935
   ScaleWidth      =   6465
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   300
      Left            =   5250
      TabIndex        =   7
      Top             =   4560
      Width           =   1100
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   300
      Left            =   120
      TabIndex        =   6
      Top             =   4560
      Width           =   1100
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ลบ รายการรหัสยี่ห้อ-รุ่น สำหรับรูปแบบบริการ"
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
      TabIndex        =   8
      Top             =   120
      Width           =   6225
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   5010
         TabIndex        =   4
         Top             =   660
         Width           =   1100
      End
      Begin VB.CommandButton cmdFind 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   5010
         TabIndex        =   3
         Top             =   300
         Width           =   1100
      End
      Begin EMS.SmartTextBox txtModelName 
         Height          =   315
         Left            =   780
         TabIndex        =   2
         Top             =   660
         Width           =   4095
         _ExtentX        =   7223
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   50
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         ForeColor       =   -2147483630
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
      Begin EMS.SmartTextBox txtBrandCode 
         Height          =   315
         Left            =   780
         TabIndex        =   0
         Top             =   300
         Width           =   375
         _ExtentX        =   661
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   3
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
      Begin EMS.SmartTextBox txtBrandName 
         Height          =   315
         Left            =   1800
         TabIndex        =   1
         Top             =   300
         Width           =   3075
         _ExtentX        =   5424
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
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
      Begin VB.Label lblMachineRelease 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ชื่อรุ่น"
         Height          =   375
         Left            =   120
         TabIndex        =   11
         Top             =   660
         Width           =   675
      End
      Begin VB.Label lblMachineBrand 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ชื่อยี่ห้อ"
         Height          =   195
         Left            =   1260
         TabIndex        =   10
         Top             =   300
         Width           =   555
      End
      Begin VB.Label lblMachineBrandID 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสยี่ห้อ"
         Height          =   255
         Left            =   120
         TabIndex        =   9
         Top             =   300
         Width           =   675
      End
   End
   Begin GridEX20.GridEX grdData 
      Height          =   3165
      Left            =   120
      TabIndex        =   5
      Top             =   1320
      Width           =   6225
      _ExtentX        =   10980
      _ExtentY        =   5583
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
      ColumnsCount    =   4
      Column(1)       =   "frmEMSS312c.frx":0000
      Column(2)       =   "frmEMSS312c.frx":0138
      Column(3)       =   "frmEMSS312c.frx":023C
      Column(4)       =   "frmEMSS312c.frx":0340
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS312c.frx":0440
      FormatStyle(2)  =   "frmEMSS312c.frx":059C
      FormatStyle(3)  =   "frmEMSS312c.frx":064C
      FormatStyle(4)  =   "frmEMSS312c.frx":0700
      FormatStyle(5)  =   "frmEMSS312c.frx":07D8
      FormatStyle(6)  =   "frmEMSS312c.frx":0890
      ImageCount      =   0
      PrinterProperties=   "frmEMSS312c.frx":0970
   End
End
Attribute VB_Name = "frmEMSS312c"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const CONST_COL_COUNT = 5
Private Const CONST_SELECT = 0
Private Const CONST_MAKE_CODE = 1
Private Const CONST_MAKE_NAME = 2
Private Const CONST_MODEL_CODE = 3
Private Const CONST_MODEL_NAME = 4

Private Const MAKE_AND_MODEL_LUBRICATE_DELETE = "2"
Private Const SERVICE_NAME_LUBRICATE = "E3_DelModelMap"

Private Const MAKE_AND_MODEL_MAP_DELETE = "4"
Private Const SERVICE_NAME_MAP = "E4_DelModelMap"

Private mMP As Long
Private mModelID As String
Private mMode As Enum_ScrMode
Private mCheckClick As Boolean
Private mForm As Form
Private mServiceOption As String

Private mCArray As CgrdArray
Private mCGridEx As CGridEX

Private Const TITLE_NAME As String = "ลบรายการรหัสยี่ห้อ-รุ่น สำหรับรูปแบบบริการ"
Private Const MODULE_NAME As String = "frmEMSS312c"
Private mLock As clsLockUI

Private Sub cmdClear_Click()
On Error GoTo ErrHandle

   txtBrandCode.Text = ""
   txtBrandName.Text = ""
   txtModelName.Text = ""
   
   Call ClearGrid
   
   Me.enabled = True
   txtBrandCode.SetFocus
   cmdDelete.enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle

   If mCArray Is Nothing Then
      GoTo BEFORE_EXIT
   End If
   If mCGridEx Is Nothing Then
      GoTo BEFORE_EXIT
   End If
   If mCArray.ItemCount = 0 Then
      GoTo BEFORE_EXIT
   End If

   mCArray.Clear
   mCGridEx.Rebind
   grdData.ColumnAutoResize = True
   cmdDelete.enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Sub cmdClose_Click()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim blnUnload As Boolean
   Dim lngCount As Long
   Dim i As Long
   
   For i = 1 To mCArray.ItemCount
      If mCArray.Data(grdData.RowIndex(i), CONST_SELECT) = 1 Then
         lngCount = lngCount + 1
      End If
   Next i
   
   If lngCount = 0 Then
      MsgBox GetMsg(Reguire_OptionButton, "ที่ต้องการลบ"), vbExclamation, MSG_TITLE_EXCLAMATION
      GoTo BEFORE_EXIT
   End If
   
   If MsgBox(GetMsg(Delete_Data_Confirm, "รายการรหัสยี่ห้อ-รุ่น"), vbDefaultButton2 + vbYesNo + vbQuestion, MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   Select Case mServiceOption
      Case MAKE_AND_MODEL_LUBRICATE_DELETE
         If Not DeleteModelMake(SERVICE_NAME_LUBRICATE) Then
            blnUnload = False
            GoTo BEFORE_EXIT
         End If
      Case MAKE_AND_MODEL_MAP_DELETE
         If Not DeleteModelMake(SERVICE_NAME_MAP) Then
            blnUnload = False
            GoTo BEFORE_EXIT
         End If
   End Select
      
   Call mForm.ListModelMap
      
   blnUnload = True

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   If blnUnload Then
      Unload Me
   End If
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDelete_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdFind_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not ValidateData Then
      GoTo BEFORE_EXIT
   End If

   If Not SearchModelMake Then
      GoTo BEFORE_EXIT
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

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False
   
   If Len(txtBrandCode.Text) + Len(txtBrandName.Text) + Len(txtModelName.Text) = 0 Then
      MsgBox GetMsg(Require_Condition), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.enabled = True
      txtBrandCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub Form_Load()
On Error GoTo ErrHandle

   Set mLock = New clsLockUI
   Call mLock.init(Me)
   
   mMP = Screen.MousePointer
   Screen.MousePointer = vbDefault
   
   Call InitForm_Style(Me)
   Call CenterForm(Me)
   cmdDelete.enabled = False
   Me.Caption = TITLE_NAME & " [" & SCREENNO(MODULE_NAME) & "]"
   
   Call InitGrid
   
   mModelID = mForm.ModelID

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

   Set mLock = Nothing
   Screen.MousePointer = mMP
   Set frmEMSS312c = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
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

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditNone, "", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสยี่ห้อ", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อยี่ห้อ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสรุ่น", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อรุ่น", 3, jgexAlignLeft)

   m_TotalWidth = 11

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
   
   strServiceName = "E3_SrhModelMake"
   
   mCArray.Clear
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, lngSin, "SERVICE_OPTION", mServiceOption) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "MODEL_ID", mModelID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "EQ_MAKE_CODE", Trim$(txtBrandCode.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "EQ_MAKE_NAME", ReplaceStarWithPercent(txtBrandName.Text, strLike)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "EQ_MAKE_NAME_LIKE", strLike) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "EQ_MODEL_NAME", ReplaceStarWithPercent(txtModelName.Text, strLike)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "EQ_MODEL_NAME_LIKE", strLike) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_List(gSASc, lngSout, lngRetCode, strRetMsg, True) Then
      GoTo BEFORE_EXIT
   End If
   
   lngRecordCount = val(gSASc.SASDGetValue(lngSout, "RECORD_COUNT"))
   ReDim pData(CONST_COL_COUNT - 1) As String
   
   For i = 1 To lngRecordCount
   
      lngRow = i - 1
      
      pData(CONST_SELECT) = 0
      pData(CONST_MAKE_CODE) = SASDGetValue_Array(gSASc, lngSout, "EQ_MAKE_CODE", lngRow)
      pData(CONST_MAKE_NAME) = SASDGetValue_Array(gSASc, lngSout, "EQ_MAKE_NAME", lngRow)
      pData(CONST_MODEL_CODE) = SASDGetValue_Array(gSASc, lngSout, "EQ_MODEL_CODE", lngRow)
      pData(CONST_MODEL_NAME) = SASDGetValue_Array(gSASc, lngSout, "EQ_MODEL_NAME", lngRow)
      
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

Private Function DeleteModelMake(strServiceName As String) As Boolean
On Error GoTo ErrHandle

   Dim i As Long
   Dim lngCount As Long
   Dim lngSin As Long
   Dim lngSout As Long

   DeleteModelMake = False
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   For i = 1 To mCArray.ItemCount
      If mCArray.Data(grdData.RowIndex(i), CONST_SELECT) = 1 Then
         lngCount = lngCount + 1
         If Not SASDAddVar_Array(gSASc, lngSin, "EQ_MAKE_CODE", mCArray.Data(grdData.RowIndex(i), CONST_MAKE_CODE), lngCount - 1) Then
            GoTo BEFORE_EXIT
         End If
         If Not SASDAddVar_Array(gSASc, lngSin, "EQ_MODEL_CODE", mCArray.Data(grdData.RowIndex(i), CONST_MODEL_CODE), lngCount - 1) Then
            GoTo BEFORE_EXIT
         End If
      End If
   Next i
   
   If lngCount = 0 Then
      'MsgBox GetMsg(Reguire_OptionButton, "ที่ต้องการลบ"), vbExclamation, MSG_TITLE_EXCLAMATION
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "MODEL_ID", mModelID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "ROW_COUNT", lngCount) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Delete(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   DeleteModelMake = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteModelMake")
   err.Raise gErrhandler.LastErrNo, "DeleteModelMake", gErrhandler.LastErrMsg
End Function

Private Sub grdData_Click()
On Error GoTo ErrHandle

   Dim lngValue As Long
   Dim blnHaveSelect As Boolean
   Dim i As Long
   
   If grdData.ItemCount = 0 Then
      GoTo BEFORE_EXIT
   End If

   If mCheckClick Then
      lngValue = val(mCArray.Data(grdData.RowIndex(grdData.row), CONST_SELECT))
      lngValue = (lngValue + 1) Mod 2
      mCArray.Data(grdData.RowIndex(grdData.row), CONST_SELECT) = lngValue
      Call mCGridEx.RefreshRowIndex(grdData.RowIndex(grdData.row))
      
'--- For Disabled cmdDelete When No Have Check(Grid) ---
      If lngValue = 0 Then
         For i = 1 To mCArray.ItemCount
            If val(mCArray.Data(grdData.RowIndex(i), CONST_SELECT)) = 1 Then
               blnHaveSelect = True
               Exit For
            End If
         Next i
         If Not blnHaveSelect Then
            cmdDelete.enabled = False
         End If
      Else
         cmdDelete.enabled = True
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
   
   If grdData.ColFromPoint(X, Y).Index <> CONST_SELECT + 1 Then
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

Public Property Let FormCall(pForm As Form)
   Set mForm = pForm
End Property

Public Property Let ServiceOption(pServiceOption As String)
   mServiceOption = pServiceOption
End Property

Private Sub txtBrandCode_Change()
On Error GoTo ErrHandle

   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBrandCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtBrandName_Change()
On Error GoTo ErrHandle

   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBrandName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtModelName_Change()
On Error GoTo ErrHandle

   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtModelName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
