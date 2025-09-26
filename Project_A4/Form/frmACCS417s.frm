VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS417s 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาข้อมูลบันทึกบัญชีค่าเสื่อมราคาสินทรัพย์ [ACCS417s]"
   ClientHeight    =   5220
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   8985
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5220
   ScaleWidth      =   8985
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdExit 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   7665
      TabIndex        =   7
      Top             =   4815
      Width           =   1230
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   60
      TabIndex        =   6
      Top             =   4815
      Width           =   1230
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1005
      Left            =   60
      TabIndex        =   0
      Top             =   0
      Width           =   8835
      Begin VB.ComboBox cboIntangible 
         Height          =   315
         ItemData        =   "frmACCS417s.frx":0000
         Left            =   5145
         List            =   "frmACCS417s.frx":0028
         Style           =   2  'Dropdown List
         TabIndex        =   10
         Top             =   345
         Width           =   1665
      End
      Begin EMS.SmartTextBox txtYear 
         Height          =   315
         Left            =   1710
         TabIndex        =   8
         Top             =   345
         Width           =   645
         _ExtentX        =   1138
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
         MaxValue        =   9999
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
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   365
         Left            =   7320
         TabIndex        =   3
         Top             =   540
         Width           =   1335
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   365
         Left            =   7320
         TabIndex        =   2
         Top             =   140
         Width           =   1335
      End
      Begin VB.ComboBox cboMonth 
         ForeColor       =   &H00000000&
         Height          =   315
         ItemData        =   "frmACCS417s.frx":009A
         Left            =   3060
         List            =   "frmACCS417s.frx":00C5
         Style           =   2  'Dropdown List
         TabIndex        =   1
         Top             =   345
         Width           =   1215
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ประเภท"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   4530
         TabIndex        =   11
         Top             =   405
         Width           =   555
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ปีงบประมาณ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   735
         TabIndex        =   5
         Top             =   405
         Width           =   870
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เดือน"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   2535
         TabIndex        =   4
         Top             =   405
         Width           =   390
      End
   End
   Begin GridEX20.GridEX grdData 
      Height          =   3744
      Left            =   60
      TabIndex        =   9
      Top             =   1050
      Width           =   8835
      _ExtentX        =   15584
      _ExtentY        =   6615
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
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmACCS417s.frx":013B
      FormatStyle(2)  =   "frmACCS417s.frx":0297
      FormatStyle(3)  =   "frmACCS417s.frx":0347
      FormatStyle(4)  =   "frmACCS417s.frx":03FB
      FormatStyle(5)  =   "frmACCS417s.frx":04D3
      FormatStyle(6)  =   "frmACCS417s.frx":058B
      FormatStyle(7)  =   "frmACCS417s.frx":066B
      ImageCount      =   0
      PrinterProperties=   "frmACCS417s.frx":068B
   End
End
Attribute VB_Name = "frmACCS417s"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS417s"
Private Const SCREEN_ID = "ACCS417s"
Private Const TITLE_NAME = "ค้นหาข้อมูลบันทึกบัญชีค่าเสื่อมราคาสินทรัพย์"

Private Enum GCOL
   C_BUDGET_YEAR
   C_MONTH
   C_POST_ACC_DATE
   C_JOURNALIST_NAME
   C_STATUS
   C_POST_ACC_MONTHLY_ID
   C_INTANGIBLE_FLAG
   C_COUNT
End Enum

Private mCArray As CgrdArray
Private mCGridEX As CGridEX

Private mcArrayBookBank As CgrdArray

Private mSelected As Boolean
Private mBudgetYear As String
Private mMonth As String
Private mPostDate As String
Private mIntangableFlag As String
Private mJournalistName As String
Private mPostAccID As String
Private mService_option As String

'###############################################
'##                                              Property                                                    ##
'###############################################

Public Property Get P_SELECTED() As Boolean
   P_SELECTED = mSelected
End Property

Public Property Get P_BUDGET_YEAR() As String
   P_BUDGET_YEAR = mBudgetYear
End Property

Public Property Get P_MONTH() As String
   P_MONTH = mMonth
End Property

Public Property Get P_POSTDATE() As String
   P_POSTDATE = mPostDate
End Property

Public Property Get P_JOURNALIST_NAME() As String
   P_JOURNALIST_NAME = mJournalistName
End Property

Public Property Get P_POSTACC_ID() As String
   P_POSTACC_ID = mPostAccID
End Property

Public Property Let P_Service_Option(val As String)
   mService_option = val
End Property

Public Property Get P_INTAGABLE_FLAG() As String
   P_INTAGABLE_FLAG = mIntangableFlag
End Property

Private Sub cboIntangible_Change()
   On Error GoTo ErrHandle
   
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboIntangible_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboMonth_Change()
   On Error GoTo ErrHandle
   
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboMonth_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancel_Click()
   On Error GoTo ErrHandle
   
   Call ClearCondition
   Call ClearGrid
   txtYear.SetFocus
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEnd_Click()
   On Error GoTo ErrHandle
   
   mSelected = False
   
   Unload Me
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'###############################################
'##                                          Form Event                                                  ##
'###############################################

Private Sub Form_Load()
   On Error GoTo ErrHandle

   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then Exit Sub

   Call InitForm_Style(Me, blnSetGrid:=True)
   Call InitialGrid
   Call SetControlProperty
   Call SetTabIndex
   Call InitialData

   cboIntangible.Clear
   cboIntangible.AddItem "สินทรัพย์ทั่วไป"
   cboIntangible.AddItem "สินทรัพย์ไม่มีตัวตน"
   cboIntangible.listindex = 0

   If mService_option = "2" Then
        cboIntangible.Visible = True
        Label1.Visible = True
   Else
        cboIntangible.Visible = False
        Label1.Visible = False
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

'###############################################
'##                                Command Button Event                                    ##
'###############################################

Private Sub cmdSearch_Click()
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not ValidateCondition Then
      GoTo BEFORE_EXIT
   End If
   
   If Not ListData Then
      txtYear.SetFocus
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

Private Sub cmdChoose_Click()
   On Error GoTo ErrHandle

   Call ChooseClick
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdChoose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
   On Error GoTo ErrHandle
   
   mSelected = False
   
   Unload Me
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'###############################################
'##                                     Common Event                                               ##
'###############################################

Private Sub grdData_DblClick()
   On Error GoTo ErrHandle

   Call ChooseClick
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_DblClick")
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

'###############################################
'##                                         Sub & Function                                            ##
'###############################################

Private Sub InitialGrid()
   On Error GoTo ErrHandle
   
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบประมาณ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เดือน", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่บันทึกบัญชี", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้บันทึกบัญชี", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ID", 0, jgexAlignCenter, , , False)
   'Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "INTANGIBLE_FLAG", 0, jgexAlignCenter, , , False)
   
   m_TotalWidth = 19

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.init(GCOL.C_COUNT)
   Call mCGridEX.InitObject(grdData, mCArray, , True)

   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitialGrid")
   Err.Raise gErrhandler.LastErrNo, "InitialGrid", gErrhandler.LastErrMsg
End Sub

Private Sub SetControlProperty()
   On Error GoTo ErrHandle

   Dim obj As control
   Dim i As Integer
   
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.alignMent = vbLeftJustify
         obj.inputStyle = eNormal
         obj.maxLength = 0
         obj.MaxValue = 0
         obj.TabStop = True
      ElseIf TypeOf obj Is MaskEdBox Then
         obj.TabStop = True
      ElseIf TypeOf obj Is CommandButton Then
         obj.TabStop = True
      ElseIf TypeOf obj Is ComboBox Then
         obj.TabStop = True
      End If
   Next
   
   txtYear.maxLength = 20

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetControlProperty")
   Err.Raise gErrhandler.LastErrNo, "SetControlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()
   On Error GoTo ErrHandle
   
   Dim Index As Integer
   
   Index = 0
   txtYear.tabIndex = Index
   Index = Index + 1
   cboMonth.tabIndex = Index
   Index = Index + 1
  
   cmdSearch.tabIndex = Index
   Index = Index + 1
   cmdCancel.tabIndex = Index
   Index = Index + 1
   grdData.tabIndex = Index
   Index = Index + 1
   cmdChoose.tabIndex = Index
   Index = Index + 1
   cmdExit.tabIndex = Index

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   Err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub InitialData()
   On Error GoTo ErrHandle
   
   If mService_option = 1 Then
      Me.Caption = "ค้นหา สรุปบัญชีค่าเสื่อมราคาสินทรัพย์ประจำเดือน กลุ่มเครื่องจักรกล" & " [ACCS419s]"
   ElseIf mService_option = 2 Then
      Me.Caption = "ค้นหา สรุปบัญชีค่าเสื่อมราคาสินทรัพย์ประจำเดือน กลุ่มเครื่องใช้สำนักงาน" & " [ACCS417s]"
   ElseIf mService_option = 3 Then Me.Caption = "ค้นหา สรุปบัญชีค่าเสื่อมราคาสินทรัพย์ประจำเดือน กลุ่มอาคารสถานที่" & " [ACCS418s]"
   End If
   
   txtYear.maxLength = 4
   txtYear.inputStyle = eNumberOnly
   txtYear.alignMent = vbCenter
   
   Screen.MousePointer = vbDefault
   Call LoadComboBudgetMonth(cboMonth, , True)
   mSelected = False
   cmdChoose.Enabled = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitialData")
   Err.Raise gErrhandler.LastErrNo, "InitialData", gErrhandler.LastErrMsg
End Sub

Private Sub ClearCondition()
   On Error GoTo ErrHandle

   txtYear.Text = ""
   cboMonth.listindex = -1
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearData")
   Err.Raise gErrhandler.LastErrNo, "ClearData", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid()
   On Error GoTo ErrHandle
   
   If mCArray.ItemCount = 0 Then
      GoTo BEFORE_EXIT
   End If
   
   mCArray.Clear
   mCGridEX.Rebind
   
   cmdChoose.Enabled = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Sub ChooseClick()
   On Error GoTo ErrHandle
   
   If mCArray.ItemCount = 0 Then
      GoTo BEFORE_EXIT
   End If
   
   mSelected = True
   mBudgetYear = mCArray(grdData.row, GCOL.C_BUDGET_YEAR)
   mMonth = mCArray(grdData.row, GCOL.C_MONTH)
   mPostAccID = mCArray(grdData.row, GCOL.C_POST_ACC_MONTHLY_ID)
   mJournalistName = mCArray(grdData.row, GCOL.C_JOURNALIST_NAME)
   mPostDate = mCArray(grdData.row, GCOL.C_POST_ACC_DATE)
   
   If mCArray(grdData.row, GCOL.C_INTANGIBLE_FLAG) = "Y" Then
      mIntangableFlag = "1"
   Else
      mIntangableFlag = "0"
   End If
   'mIntangableFlag = mCArray(grdData.row, GCOL.C_INTANGIBLE_FLAG)
   
   Unload Me
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChooesClick")
   Err.Raise gErrhandler.LastErrNo, "ChooesClick", gErrhandler.LastErrMsg
End Sub

Private Function ValidateCondition() As Boolean
   On Error GoTo ErrHandle
   
   Dim enErrType As Enum_ErrorType
   
   ValidateCondition = False
   
   If Not AccValidate_Lengh(txtYear.Text, "ปีงบประมาณ", 4, 4, True, True) Then
   
      '   If Len(txtYear.Text) <> 4 Then
      '      If Len(txtYear.Text) = 0 Then
      '      Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณ", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      '      ElseIf Len(txtYear.Text) <> 4 Then
      '      Call GetResMsg(0, GetMsg(Invalid_Lenght, "ปีงบประมาณ", "4"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      '      End If
      
      mLock.UnlockUI
      If txtYear.Enabled Then txtYear.SetFocus
      GoTo BEFORE_EXIT
   End If

   ValidateCondition = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateCondition")
   Err.Raise gErrhandler.LastErrNo, "ValidateCondition", gErrhandler.LastErrMsg
End Function

Private Function ListData() As Boolean
   On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   Dim sMonth As String
   Dim sIntangibleflag As String
   
   Dim i As Integer
   Dim lngRowCount As Long
   Dim lngColCount As Long
   Dim strData() As String
   Dim cls As clsPipeData

   ListData = False
   
   strServiceName = "A4_SrhPostAccMonthly"
   
   mCArray.Clear
   mCGridEX.Rebind

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   Call GetIndexOfCboBudgetMonth(cboMonth, sMonth)
   
   If cboIntangible.listindex = 0 Then
      sIntangibleflag = "N"
   ElseIf cboIntangible.listindex = 1 Then
      sIntangibleflag = "Y"
   Else
      sIntangibleflag = "N"
   End If
   
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_YEAR", txtYear.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "SERVICE_OPTION", mService_option) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "MONTH", sMonth) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "INTANGIBLE_FLAG", sIntangibleflag) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_Get(gSaSc, lngSout, lngRetCode, strRetMsg, True) Then
      GoTo BEFORE_EXIT
   End If

   lngRowCount = val(SASDGetValue(gSaSc, lngSout, "ROW_COUNT"))
   lngColCount = val(SASDGetValue(gSaSc, lngSout, "COL_COUNT"))
   ReDim strData(GCOL.C_COUNT) As String
   Set cls = New clsPipeData
   
   With cls
      If Not .init(gSaSc, columnpipe, lngRowCount, GCOL.C_COUNT, lngSout) Then
         GoTo BEFORE_EXIT
      End If

      Call .SetValue(GCOL.C_BUDGET_YEAR, "BUDGET_YEAR")
      Call .SetValue(GCOL.C_JOURNALIST_NAME, "JOURNALIST_NAME")
      Call .SetValue(GCOL.C_MONTH, "MONTH")
      Call .SetValue(GCOL.C_POST_ACC_DATE, "POST_ACC_DATE")
      Call .SetValue(GCOL.C_STATUS, "STATUS")
      Call .SetValue(GCOL.C_POST_ACC_MONTHLY_ID, "POST_ACC_MONTHLY_ID")
      Call .SetValue(GCOL.C_INTANGIBLE_FLAG, "INTANGIBLE_FLAG")

      For i = 1 To lngRowCount
         strData(GCOL.C_BUDGET_YEAR) = .GetValue(GCOL.C_BUDGET_YEAR)
         strData(GCOL.C_JOURNALIST_NAME) = .GetValue(GCOL.C_JOURNALIST_NAME)
         strData(GCOL.C_MONTH) = LongMonthTH(val(.GetValue(GCOL.C_MONTH)))
         strData(GCOL.C_POST_ACC_DATE) = ThaiDate(.GetValue(GCOL.C_POST_ACC_DATE))
         strData(GCOL.C_STATUS) = .GetValue(GCOL.C_STATUS)
         strData(GCOL.C_POST_ACC_MONTHLY_ID) = .GetValue(GCOL.C_POST_ACC_MONTHLY_ID)
         strData(GCOL.C_INTANGIBLE_FLAG) = .GetValue(GCOL.C_INTANGIBLE_FLAG)

         If Not mCArray.Add(strData) Then
            GoTo BEFORE_EXIT
         End If
      Next i
   End With
   
   mCGridEX.Rebind
   
   ListData = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ListData")
   Err.Raise gErrhandler.LastErrNo, "ListData", gErrhandler.LastErrMsg
End Function

Private Sub txtYear_KeyPress(KeyAscii As Integer)
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   If KeyAscii <> "13" Then GoTo BEFORE_EXIT
   
   If Not ValidateCondition Then
      GoTo BEFORE_EXIT
   End If
   
   If Not ListData Then
      GoTo BEFORE_EXIT
   End If
   
   cmdChoose.Enabled = True

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboMonth_KeyPress(KeyAscii As Integer)
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   If KeyAscii <> "13" Then GoTo BEFORE_EXIT
   
   If Not ValidateCondition Then
      GoTo BEFORE_EXIT
   End If
   
   If Not ListData Then
      GoTo BEFORE_EXIT
   End If
   
   cmdChoose.Enabled = True

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboMonth_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

