VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS629 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหายี่ห้อพัสดุ"
   ClientHeight    =   5925
   ClientLeft      =   2220
   ClientTop       =   4095
   ClientWidth     =   8400
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5925
   ScaleWidth      =   8400
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1110
      Left            =   60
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
      Begin EMS.SmartTextBox txtMakeNo 
         Height          =   315
         Left            =   1200
         TabIndex        =   0
         Top             =   360
         Width           =   615
         _ExtentX        =   1085
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   4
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
      Begin EMS.SmartTextBox txtMakeName 
         Height          =   315
         Left            =   2820
         TabIndex        =   1
         Top             =   360
         Width           =   3615
         _ExtentX        =   6376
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
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสยี่ห้อพัสดุ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   180
         TabIndex        =   9
         Top             =   360
         Width           =   900
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ชื่อยี่ห้อพัสดุ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1980
         TabIndex        =   8
         Top             =   360
         Width           =   810
      End
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Enabled         =   0   'False
      Height          =   375
      Left            =   60
      TabIndex        =   5
      Top             =   5490
      Width           =   1230
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   7080
      TabIndex        =   6
      Top             =   5490
      Width           =   1230
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4155
      Left            =   60
      TabIndex        =   4
      Top             =   1230
      Width           =   8250
      _ExtentX        =   14552
      _ExtentY        =   7329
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
      FormatStyle(1)  =   "frmEMSS629.frx":0000
      FormatStyle(2)  =   "frmEMSS629.frx":015C
      FormatStyle(3)  =   "frmEMSS629.frx":020C
      FormatStyle(4)  =   "frmEMSS629.frx":02C0
      FormatStyle(5)  =   "frmEMSS629.frx":0398
      FormatStyle(6)  =   "frmEMSS629.frx":0450
      ImageCount      =   0
      PrinterProperties=   "frmEMSS629.frx":0530
   End
End
Attribute VB_Name = "frmEMSS629"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public mLogin As Boolean
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS629"
Private Const FORM_TITLE = "ยี่ห้อพัสดุทั้งหมด"
Private Const SCREEN_ID = "EMSS629"
Private Const CONST_COL_COUNT = 9
Private Const CONST_MAKE_CODE = 0
Private Const CONST_MAKE_NAME = 1
Private Const CONST_REMARK = 2
Private Const CONST_CREATE_USER = 3
Private Const CONST_CREATE_DATE = 4
Private Const CONST_UPDATE_USER = 5
Private Const CONST_UPDATE_DATE = 6
Private Const CONST_MAKE_ID = 7

'19/10/2004
Private Const C_M_Column = 8
Private Const C_M_MAKE_ID = 0
Private Const C_M_MAKE_CODE = 1
Private Const C_M_MAKE_NAME = 2
Private Const C_M_REMARK = 3
Private Const C_M_CREATE_USER = 4
Private Const C_M_CREATE_DATE = 5
Private Const C_M_UPDATE_USER = 6
Private Const C_M_UPDATE_DATE = 7
'19/10/2004


Private mCArray As CgrdArray
Private mCGridEx As CGridEX

Private m_lMousePointer As Long
Private m_colClsMake As Collection

Private iModeOld As Enum_ScrMode

Private m_MakeID As String
Private m_MakeCode As String
Private m_MakeName As String
Private m_strScreenNo As String

Private m_blnChoose As Boolean

Private lost_focus_doc_no As String

'##################################################################################################
'### Property #### Property #### Property #### Property #### Property #### Property #### Property #
'##################################################################################################
Public Property Let ModeOld(pData As Enum_ScrMode)
   iModeOld = pData
End Property

Public Property Get ModeOld() As Enum_ScrMode
   ModeOld = iModeOld
End Property

Public Property Get ColClsMake() As Collection
   Set ColClsMake = m_colClsMake
End Property

Public Property Get MakeID() As String
   MakeID = m_MakeID
End Property

Public Property Get MakeCode() As String
   MakeCode = m_MakeCode
End Property
Public Property Get MakeName() As String
   MakeName = m_MakeName
End Property

Public Property Get Choose() As String
   Choose = m_blnChoose
End Property

Public Property Let SCREENNO(pData As String)
   m_strScreenNo = pData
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
   txtMakeNo.SetFocus
   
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
   If Not mLock.LockUI Then
      Exit Sub
   End If
      
   If MyChooseClick Then
      Me.Hide
   End If
   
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

Private Function MyChooseClick() As Boolean
On Error GoTo ErrHandle
Dim oMake As clsMake
   MyChooseClick = False
   If Not grdData.Rowcount > 0 Then GoTo BEFORE_EXIT
   With grdData
      Select Case m_strScreenNo
         Case "EMSS634"
            m_MakeID = mCArray(.Row, 7)
            m_MakeCode = mCArray(.Row, 0)
            m_MakeName = mCArray(.Row, 1)
         Case "EMSS611"
            Set oMake = New clsMake
            Set m_colClsMake = New Collection
               oMake.MakeID = mCArray(.Row, 7)
               oMake.MakeCode = mCArray(.Row, 0)
               oMake.MakeName = mCArray(.Row, 1)
               oMake.REMARK = mCArray(.Row, 2)
               oMake.CrUser = mCArray(.Row, 3)
               oMake.CrDate = mCArray(.Row, 4)
               oMake.UUser = mCArray(.Row, 5)
               oMake.UDate = mCArray(.Row, 6)
               m_colClsMake.Add oMake
         Case "EMSS608"
            m_MakeID = mCArray(.Row, 7)
            m_MakeCode = mCArray(.Row, 0)
            m_MakeName = mCArray(.Row, 1)
         Case "EMSS604"
            m_MakeID = mCArray(.Row, 7)
            m_MakeCode = mCArray(.Row, 0)
            m_MakeName = mCArray(.Row, 1)
         Case ""
      End Select
   End With
   m_blnChoose = True
   MyChooseClick = True
BEFORE_EXIT:
   Set oMake = Nothing
   Exit Function
ErrHandle:
   Set oMake = Nothing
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
      If grdData.enabled Then
         If grdData.ItemCount > 0 Then
            mLock.UnlockUI
            grdData.SetFocus
            grdData.Row = 1
         End If
      End If
      
      If Trim$(txtMakeNo.Text) <> "" Then
         lost_focus_doc_no = Trim$(txtMakeNo.Text)
      Else
         lost_focus_doc_no = Trim$(txtMAKENAME.Text)
      End If
      
      cmdChoose.enabled = True
   Else
      Call GridRebind(0)
      cmdChoose.enabled = False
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
Dim sCode As String, sCodeHaveLike As String, sName As String, sNameHaveLike As String
Dim pData() As String
Dim blnEOF As Boolean
Dim blnFlagOverLimitRows As Boolean
Dim i As Long
Dim pData2() As String

Dim out_MAKE_CODE As String
Dim out_MAKE_NAME As String
Dim out_REMARK As String
Dim out_CREATE_USER As String
Dim out_CREATE_DATE As String
Dim out_UPDATE_USER As String
Dim out_UPDATE_DATE As String
Dim out_MAKE_ID As String

Dim lng_MAKE_CODE As Long
Dim lng_MAKE_NAME As Long
Dim lng_REMARK As Long
Dim lng_CREATE_USER As Long
Dim lng_CREATE_DATE As Long
Dim lng_UPDATE_USER As Long
Dim lng_UPDATE_DATE As Long
Dim lng_MAKE_ID As Long


   MySearchClick = False
      
   sCodeHaveLike = "N"
   sNameHaveLike = "N"
   sCode = Trim$(txtMakeNo.Text)
   sName = Trim$(txtMAKENAME.Text)
   
   If sCode = "" And sName = "" Then
       Call MsgBox(GetMsg(Require_Condition), vbExclamation, MSG_TITLE_EXCLAMATION)
       GoTo BEFORE_EXIT
   End If
   
   mCArray.Clear
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then
      Call MsgBox("SASD Clear Fail", vbExclamation, "Error")
      GoTo BEFORE_EXIT
   End If
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
      
   If sCode <> "" Then
      Call ReplaceStarWithPercent(sCode, sCodeHaveLike)
      If Not SASDAddVar(gSASc, pSASD, "MAKE_CODE", sCode) Then GoTo BEFORE_EXIT
   End If
   
   If sName <> "" Then
      Call ReplaceStarWithPercent(sName, sNameHaveLike)
      If Not SASDAddVar(gSASc, pSASD, "MAKE_NAME", sName) Then GoTo BEFORE_EXIT
   End If
   
   
   If Not SASDAddVar(gSASc, pSASD, "MAKE_CODE_LIKE", sCodeHaveLike) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "MAKE_NAME_LIKE", sNameHaveLike) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", "1") Then GoTo BEFORE_EXIT
'    If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSASc, "E6_LstMake", pSASD, lngOutCode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
   sData = gSASc.SASDGetValue(lngOutCode, "RET_CODE")
   If val(sData) = RET_OVER_MAX_LIMIT_ROW Then  ' มีข้อมูลเกิน limit ที่ตั้งไว้

      blnFlagOverLimitRows = True
   
   ElseIf Not SASDShow_Return_Get(gSASc, lngOutCode) Then
      GoTo BEFORE_EXIT
   End If
   
''   sData = gSASc.SASDGetValue(lngOutCode, "ROWS")
''   Rowcount = val(sData)
''
''   ReDim pData(CONST_COL_COUNT - 1) As String
''
''   For i = 0 To Rowcount - 1
''      pData(CONST_MAKE_CODE) = gSASc.SASDGetValue(lngOutCode, "MAKE_CODE" & "[" & i & "]")
''      pData(CONST_MAKE_NAME) = gSASc.SASDGetValue(lngOutCode, "MAKE_NAME" & "[" & i & "]")
''      pData(CONST_REMARK) = gSASc.SASDGetValue(lngOutCode, "REMARK" & "[" & i & "]")
''      pData(CONST_CREATE_USER) = gSASc.SASDGetValue(lngOutCode, "CREATE_USER" & "[" & i & "]")
''      pData(CONST_CREATE_DATE) = BCDate(gSASc.SASDGetValue(lngOutCode, "CREATE_DATETIME" & "[" & i & "]"))
''      pData(CONST_UPDATE_USER) = gSASc.SASDGetValue(lngOutCode, "UPDATE_USER" & "[" & i & "]")
''      pData(CONST_UPDATE_DATE) = BCDate(gSASc.SASDGetValue(lngOutCode, "UPDATE_DATETIME" & "[" & i & "]"))
''      pData(CONST_MAKE_ID) = gSASc.SASDGetValue(lngOutCode, "MAKE_ID" & "[" & i & "]")
''      mCArray.Add pData
''   Next i

   '19/10/2004
   sData = gSASc.SASDGetValue(lngOutCode, "ROW_COUNT")
   Rowcount = val(sData)

   ReDim pData(CONST_COL_COUNT - 1) As String

   out_MAKE_ID = SASDGetValue(gSASc, lngOutCode, "MAKE_ID")
   out_MAKE_CODE = SASDGetValue(gSASc, lngOutCode, "MAKE_CODE")
   out_MAKE_NAME = SASDGetValue(gSASc, lngOutCode, "MAKE_NAME")
   out_REMARK = SASDGetValue(gSASc, lngOutCode, "REMARK")
   out_CREATE_USER = SASDGetValue(gSASc, lngOutCode, "CREATE_USER")
   out_CREATE_DATE = SASDGetValue(gSASc, lngOutCode, "CREATE_DATETIME")
   out_UPDATE_USER = SASDGetValue(gSASc, lngOutCode, "UPDATE_USER")
   out_UPDATE_DATE = SASDGetValue(gSASc, lngOutCode, "UPDATE_DATETIME")
   
   lng_MAKE_ID = 1
   lng_MAKE_CODE = 1
   lng_MAKE_NAME = 1
   lng_REMARK = 1
   lng_CREATE_USER = 1
   lng_CREATE_DATE = 1
   lng_UPDATE_USER = 1
   lng_UPDATE_DATE = 1
   
   For i = 0 To Rowcount - 1
      pData(CONST_MAKE_ID) = Trim$(GetParam(out_MAKE_ID, lng_MAKE_ID, blnEOF))
      pData(CONST_MAKE_CODE) = Trim$(GetParam(out_MAKE_CODE, lng_MAKE_CODE, blnEOF))
      pData(CONST_MAKE_NAME) = Trim$(GetParam(out_MAKE_NAME, lng_MAKE_NAME, blnEOF))
      pData(CONST_REMARK) = Trim$(GetParam(out_REMARK, lng_REMARK, blnEOF))
      pData(CONST_CREATE_USER) = Trim$(GetParam(out_CREATE_USER, lng_CREATE_USER, blnEOF))
      pData(CONST_CREATE_DATE) = BCDate(Trim$(GetParam(out_CREATE_DATE, lng_CREATE_DATE, blnEOF)))
      pData(CONST_UPDATE_USER) = Trim$(GetParam(out_UPDATE_USER, lng_UPDATE_USER, blnEOF))
      pData(CONST_UPDATE_DATE) = BCDate(Trim$(GetParam(out_UPDATE_DATE, lng_UPDATE_DATE, blnEOF)))
      mCArray.Add pData
   Next i
   '19/10/2004

   mCGridEx.Rebind
   MySearchClick = True

   If grdData.Rowcount <> 0 Then
      cmdChoose.enabled = True
   End If
   
   If blnFlagOverLimitRows Then
      Call GetResMsg(0, GetMsg(Over_Limit_Data_Return, "[" & Rowcount & " Records]" & vbNewLine), , vbInformation, MSG_TITLE_INFORMATION)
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
   Call mLock.Init(Me)
   
   Me.Caption = FORM_TITLE & " [" & SCREEN_ID & "]"
   Call InitForm_Style(Me, True, True)
   Call InitGrid
   m_lMousePointer = Screen.MousePointer
   Screen.MousePointer = vbDefault
   
   cmdChoose.enabled = False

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
   Screen.MousePointer = m_lMousePointer
   
   Set mLock = Nothing
   Set m_colClsMake = Nothing
   Set mCGridEx = Nothing
   Set mCArray = Nothing
   Set frmEMSS629 = Nothing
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
   Call Grid_Init_Default(grdData, False, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสยี่ห้อพัสดุ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อยี่ห้อพัสดุ", 5, jgexAlignLeft)
   
   m_TotalWidth = 7

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)


   Call mCArray.Init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   Call mCGridEx.Rebind

   mCGridEx.ColumnFormat(CONST_MAKE_CODE + 1) = cfNone
   mCGridEx.ColumnFormat(CONST_MAKE_NAME + 1) = cfNone
   
      
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
    Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub


Private Sub txtMakeName_Change()
On Error GoTo ErrHandle
   
   If lost_focus_doc_no <> "" Then
      lost_focus_doc_no = ""
            
      If grdData.ItemCount > 0 Then
         cmdChoose.enabled = False
         Call GridRebind(0)
      End If
      
      mLock.UnlockUI
      txtMAKENAME.SetFocus
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMakeName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMakeName_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtMAKENAME)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMakeName_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMakeNo_Change()
On Error GoTo ErrHandle
   If lost_focus_doc_no <> "" Then
      lost_focus_doc_no = ""
      
      If grdData.ItemCount > 0 Then
         cmdChoose.enabled = False
         Call GridRebind(0)
      End If
      
      mLock.UnlockUI
      txtMakeNo.SetFocus
      
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMakeNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMakeNo_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtMakeNo)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMakeNo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
