VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS850 
   BackColor       =   &H80000014&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ข้อมูลรหัสยี่ห้อ"
   ClientHeight    =   5730
   ClientLeft      =   3480
   ClientTop       =   5115
   ClientWidth     =   7185
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5730
   ScaleWidth      =   7185
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      ForeColor       =   &H00000000&
      Height          =   1425
      Left            =   60
      TabIndex        =   8
      Top             =   0
      Width           =   7065
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   5580
         TabIndex        =   3
         Top             =   225
         Width           =   1335
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   5580
         TabIndex        =   4
         Top             =   600
         Width           =   1335
      End
      Begin EMS.SmartTextBox txtBrand_id 
         Height          =   315
         Left            =   1680
         TabIndex        =   0
         Top             =   240
         Width           =   1125
         _ExtentX        =   1984
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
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
      Begin EMS.SmartTextBox txtBrand_name 
         Height          =   315
         Left            =   1680
         TabIndex        =   1
         Top             =   600
         Width           =   3795
         _ExtentX        =   6694
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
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
      Begin EMS.SmartTextBox txtBrand_name_eng 
         Height          =   315
         Left            =   1680
         TabIndex        =   2
         Top             =   960
         Width           =   3795
         _ExtentX        =   6694
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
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
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ชื่อยี่ห้อภาษาอังกฤษ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   105
         TabIndex        =   11
         Top             =   960
         Width           =   1485
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "รหัสยี่ห้อ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1020
         TabIndex        =   10
         Top             =   240
         Width           =   585
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ชื่อยี่ห้อภาษาไทย"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   300
         TabIndex        =   9
         Top             =   600
         Width           =   1290
      End
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   60
      TabIndex        =   6
      Top             =   5310
      Width           =   1230
   End
   Begin VB.CommandButton cmdEnd 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   5910
      TabIndex        =   7
      Top             =   5310
      Width           =   1230
   End
   Begin GridEX20.GridEX GridMake 
      Height          =   3765
      Left            =   60
      TabIndex        =   5
      Top             =   1470
      Width           =   7065
      _ExtentX        =   12462
      _ExtentY        =   6641
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      TabKeyBehavior  =   1
      HideSelection   =   2
      HeaderStyle     =   3
      MethodHoldFields=   -1  'True
      AllowEdit       =   0   'False
      BorderStyle     =   2
      GroupByBoxVisible=   0   'False
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   3
      Column(1)       =   "frmEMSS850.frx":0000
      Column(2)       =   "frmEMSS850.frx":0148
      Column(3)       =   "frmEMSS850.frx":028C
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS850.frx":03D4
      FormatStyle(2)  =   "frmEMSS850.frx":0530
      FormatStyle(3)  =   "frmEMSS850.frx":05E0
      FormatStyle(4)  =   "frmEMSS850.frx":0694
      FormatStyle(5)  =   "frmEMSS850.frx":076C
      FormatStyle(6)  =   "frmEMSS850.frx":0824
      ImageCount      =   0
      PrinterProperties=   "frmEMSS850.frx":0904
   End
End
Attribute VB_Name = "frmEMSS850"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS850"
Private SCREEN_ID  As String
Private TITLE_NAME  As String ' "ข้อมูลรหัสยี่ห้อ"

Private mlRowCount As Long
Private msData() As String

Private mGridEX As CGridEX
Private mArray As CgrdArray
Private m_Cancel As Boolean
Private mBrandId As String
Private mBrandname As String

Public Property Let gTITLE_NAME(pData As String)
   TITLE_NAME = pData
End Property

Public Property Let gSCREEN_ID(pData As String)
   SCREEN_ID = pData
End Property

Public Property Get SelectCancel() As Boolean
On Error GoTo ErrHandle
        SelectCancel = m_Cancel
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_SelectCancel")
   Err.Raise gErrhandler.LastErrNo, "PropGet_SelectCancel", gErrhandler.LastErrMsg
End Property

Public Property Get gBrandId() As String
On Error GoTo ErrHandle
      gBrandId = mBrandId
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_gBrandId")
   Err.Raise gErrhandler.LastErrNo, "PropGet_gBrandId", gErrhandler.LastErrMsg
End Property

Public Property Get gBrandName() As String
On Error GoTo ErrHandle
      gBrandName = mBrandname
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_gBrandName")
   Err.Raise gErrhandler.LastErrNo, "PropGet_gBrandName", gErrhandler.LastErrMsg
End Property

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearField
   mArray.Clear
   mGridEX.Rebind
   mLock.UnlockUI
   txtBrand_id.SetFocus
   
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub cmdChoose_Click()
On Error GoTo ErrHandle

   If mArray.ItemCount <> 0 Then
      mBrandId = mArray.Data(GridMake.RowIndex(GridMake.Row), 0)
      mBrandname = mArray.Data(GridMake.RowIndex(GridMake.Row), 1)
      m_Cancel = False
      Unload Me
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdChoose_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdChoose_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cmdEnd_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   m_Cancel = True
   Unload Me
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEnd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
Dim Errcode As Long

   If Not mLock.LockUI Then
      Exit Sub
   End If
   If Not ValidateData Then
      cmdChoose.enabled = False
      mArray.Clear
      mGridEX.Rebind
      txtBrand_id.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not LoadData(Errcode) Then
      cmdChoose.enabled = False
      Call ClearField
      mArray.Clear
      mGridEX.Rebind
      txtBrand_id.SetFocus
   Else
      If GridMake.ItemCount > 0 Then
         cmdChoose.enabled = True
         mLock.UnlockUI
         If GridMake.enabled Then GridMake.SetFocus
      Else
         cmdChoose.enabled = False
      End If
      GridMake.ColumnAutoResize = True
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

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
ValidateData = False

   If Trim$(txtBrand_id.Text) = "" And Trim$(txtBrand_name.Text) = "" And Trim$(txtBrand_name_eng.Text) = "" Then
      Call MsgBox(GetMsg(Require_Condition), vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   If Trim$(txtBrand_id.Text) <> "" Then
      If Len(Trim$(txtBrand_id.Text)) <> 3 Then
         Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสยี่ห้อ", "[ตัวเลข 3 หลัก]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         If txtBrand_id.enabled Then txtBrand_id.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
ValidateData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call InitForm_Style(Me, True, True, True)
   Set mGridEX = New CGridEX
   Set mArray = New CgrdArray
   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
   Call InitGrid
   cmdChoose.enabled = False
   Call CenterForm(Me)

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

Call Grid_Init_Default(GridMake, False, True, True)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสยี่ห้อ", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อยี่ห้อเครื่องจักรกลภาษาไทย", 5, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อยี่ห้อเครื่องจักรกลภาษาอังกฤษ", 5, jgexAlignLeft)

m_TotalWidth = 12
   
Call CrateGrid(GridMake, m_GXColumns, m_TotalWidth, 480)

Call mArray.Init(4)
Call mGridEX.InitObject(GridMake, mArray, , False)

mGridEX.ColumnFormat(1) = cfNone
mGridEX.ColumnFormat(2) = cfNone
mGridEX.ColumnFormat(3) = cfNone

mGridEX.AutoSortColumn = False
mGridEX.NotColumnResize = False
GridMake.ColumnAutoResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control
            
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      End If
   Next
   cmdChoose.enabled = False
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mGridEX = Nothing
   Set mArray = Nothing
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

Private Function LoadData(ByRef Errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim sChek As String
Dim pData(3) As String
Dim i As Long
Dim sBrandId As String
Dim sBrandName As String
Dim sBrandNameEng As String
Dim sHave As String
Dim lCols As Long
Dim blnFlagOverLimitRows As Boolean
Dim bEOF As Boolean
LoadData = False
mArray.Clear

pSASD = gSASc.SASDAlloc
If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
'input Data
sBrandId = ReplaceStarWithPercent(Trim$(txtBrand_id.Text), sHave)
If Trim$(sBrandId) <> "" Then
   If Not SASDAddVar(gSASc, pSASD, "EQ_MAKE_CODE", sBrandId) Then GoTo BEFORE_EXIT
End If

If Not SASDAddVar(gSASc, pSASD, "EQ_MAKE_CODE_LIKE", sHave) Then GoTo BEFORE_EXIT
   
sBrandName = ReplaceStarWithPercent(Trim$(txtBrand_name.Text), sHave)
If Trim$(sBrandName) <> "" Then
   If Not SASDAddVar(gSASc, pSASD, "EQ_MAKE_NAME", sBrandName) Then GoTo BEFORE_EXIT
End If
If Not SASDAddVar(gSASc, pSASD, "EQ_MAKE_NAME_LIKE", sHave) Then GoTo BEFORE_EXIT

sBrandNameEng = ReplaceStarWithPercent(Trim$(txtBrand_name_eng.Text), sHave)
If Trim$(sBrandNameEng) <> "" Then
   If Not SASDAddVar(gSASc, pSASD, "EQ_MAKE_NAME_EN", sBrandNameEng) Then GoTo BEFORE_EXIT
End If
If Not SASDAddVar(gSASc, pSASD, "EQ_MAKE_NAME_EN_LIKE", sHave) Then GoTo BEFORE_EXIT

'If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT

'rcode = gSASc.CallService("E1_LstEquipMake", pSASD, CALL_SERVICE_TIMEOUT)
If Not modUtil.CallService(gSASc, "E1_LstEquipMake", pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT

'****** MODIFY BY BOMBY *****
If rcode <= 0 Then
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If

'Check data
sData = gSASc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_OVER_MAX_LIMIT_ROW Then  ' มีข้อมูลเกิน limit ที่ตั้งไว้

   blnFlagOverLimitRows = True

ElseIf Not SASDShow_Return_Get(gSASc, rcode) Then
   GoTo BEFORE_EXIT
End If

sData = gSASc.SASDGetValue(rcode, "ROW_COUNT")
Rowcount = val(sData)
For i = 0 To Rowcount - 1
   lCols = 1
   sData = SASDGetValue_Array(gSASc, rcode, "RECORD", i)
   pData(0) = GetParam(sData, lCols, bEOF)
   pData(1) = GetParam(sData, lCols, bEOF)
   pData(2) = GetParam(sData, lCols, bEOF)
   If bEOF Then Exit For
   mArray.Add pData
Next i
mGridEX.Rebind
If mArray.ItemCount = 0 Then
   Call MsgBox(GetMsg(No_Data_Found), vbExclamation, MSG_TITLE_EXCLAMATION)
   GridMake.enabled = False
   GoTo BEFORE_EXIT
End If
If blnFlagOverLimitRows Then
   'Call GetResMsg(0, GetMsg(Over_Limit_Data_Return, "[" & Rowcount & " Records]" & vbNewLine), , vbInformation, MSG_TITLE_INFORMATION)
   Call ShowMsgOverLimitRows(gSASc, Rowcount)
End If
LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function
Private Sub GridMake_DblClick()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If mArray.ItemCount <> 0 Then
      mBrandId = mArray.Data(GridMake.RowIndex(GridMake.Row), 0)
      mBrandname = mArray.Data(GridMake.RowIndex(GridMake.Row), 1)
      m_Cancel = False
      Unload Me
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "GridMake_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub GridMake_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode = 13 Then
      If mArray.ItemCount <> 0 Then
         mBrandId = mArray.Data(GridMake.RowIndex(GridMake.Row), 0)
         mBrandname = mArray.Data(GridMake.RowIndex(GridMake.Row), 1)
         m_Cancel = False
         Unload Me
      End If
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "GridMake_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtBrand_id_Change()
On Error GoTo ErrHandle

   mArray.Clear
   mGridEX.Rebind
   cmdChoose.enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBrand_id_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtBrand_id_GotFocus()
On Error GoTo ErrHandle


    Call SetHighLightTextBox(txtBrand_id)
    

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBrand_id_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtBrand_name_Change()
On Error GoTo ErrHandle

   mArray.Clear
   mGridEX.Rebind
   cmdChoose.enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBrand_name_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtBrand_name_eng_Change()
On Error GoTo ErrHandle

   mArray.Clear
   mGridEX.Rebind
   cmdChoose.enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBrand_name_eng_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtBrand_name_eng_GotFocus()
On Error GoTo ErrHandle

 Call SetHighLightTextBox(txtBrand_name_eng)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBrand_name_eng_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtBrand_name_GotFocus()
On Error GoTo ErrHandle


   Call SetHighLightTextBox(txtBrand_name)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBrand_name_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
