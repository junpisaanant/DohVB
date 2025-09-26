VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS407_1 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาสินทรัพย์ อาคารสถานที่"
   ClientHeight    =   6075
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   9120
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6075
   ScaleWidth      =   9120
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1460
      Left            =   60
      TabIndex        =   2
      Top             =   30
      Width           =   8955
      Begin VB.ComboBox cboBuildtype 
         Height          =   315
         Left            =   5280
         Style           =   2  'Dropdown List
         TabIndex        =   14
         Top             =   300
         Width           =   1800
      End
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   1
         Left            =   4890
         Style           =   1  'Graphical
         TabIndex        =   6
         TabStop         =   0   'False
         Top             =   1020
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   0
         Left            =   2970
         Style           =   1  'Graphical
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   1020
         Width           =   375
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   365
         Left            =   7530
         TabIndex        =   4
         Top             =   300
         Width           =   1215
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   365
         Left            =   7530
         TabIndex        =   3
         Top             =   690
         Width           =   1215
      End
      Begin EMS.SmartTextBox txtBuild_id 
         Height          =   315
         Left            =   1800
         TabIndex        =   7
         Top             =   300
         Width           =   1800
         _ExtentX        =   3175
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
         InputStyle      =   1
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
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Index           =   0
         Left            =   1800
         TabIndex        =   8
         Top             =   1020
         Width           =   1140
         _ExtentX        =   2011
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Index           =   1
         Left            =   3720
         TabIndex        =   9
         Top             =   1020
         Width           =   1140
         _ExtentX        =   2011
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtBuild_name 
         Height          =   315
         Left            =   1800
         TabIndex        =   17
         Top             =   660
         Width           =   5235
         _ExtentX        =   9234
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
         InputStyle      =   1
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
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ชื่อครุภัณฑ์"
         Height          =   195
         Left            =   930
         TabIndex        =   16
         Top             =   720
         Width           =   750
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ประเภทครุภัณฑ์"
         Height          =   195
         Left            =   4050
         TabIndex        =   15
         Top             =   360
         Width           =   1110
      End
      Begin VB.Label Label113 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   1
         Left            =   3480
         TabIndex        =   12
         Top             =   1080
         Width           =   180
      End
      Begin VB.Label Label104 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ตรวจรับ"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   1
         Left            =   795
         TabIndex        =   11
         Top             =   1080
         Width           =   885
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเลขครุภัณฑ์"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   480
         TabIndex        =   10
         Top             =   360
         Width           =   1200
      End
   End
   Begin VB.CommandButton cmdEnd 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   7785
      TabIndex        =   1
      Top             =   5655
      Width           =   1230
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   60
      TabIndex        =   0
      Top             =   5655
      Width           =   1230
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4056
      Left            =   60
      TabIndex        =   13
      Top             =   1520
      Width           =   8955
      _ExtentX        =   15796
      _ExtentY        =   7144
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
      FormatStyle(1)  =   "frmACCS407_1.frx":0000
      FormatStyle(2)  =   "frmACCS407_1.frx":015C
      FormatStyle(3)  =   "frmACCS407_1.frx":020C
      FormatStyle(4)  =   "frmACCS407_1.frx":02C0
      FormatStyle(5)  =   "frmACCS407_1.frx":0398
      FormatStyle(6)  =   "frmACCS407_1.frx":0450
      FormatStyle(7)  =   "frmACCS407_1.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmACCS407_1.frx":0550
   End
End
Attribute VB_Name = "frmACCS407_1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS407_1"
Private Const SCREEN_ID = "ACCS407_1"
Private Const TITLE_NAME = "ค้นหาสินทรัพย์ อาคารสถานที่"

Private Enum GCOL
   BUILD_NO
   BUILD_NAME
   RECEIVE_DATE
   PRICE
   BUILD_ID
   BUILD_TYPE_NAME
   C_COUNT
End Enum

Private Const DATE_FROM = 0
Private Const DATE_TO = 1

Private mCArray As CgrdArray
Private mCGridEx As CGridEX
Private mOffTypeData() As BuildingType
Private mcArrayBookBank As CgrdArray

Private mLockedOrg As Boolean
Private mSelected As Boolean
Private mBuildNo As String
Private mBuildType As String
Private mBuildID As String
Private mBuildName As String
Private mReceive_date As String
Private mPrice As String
Private mBuildtypeName As String



'###############################################
'##                                              Property                                                    ##
'###############################################

Public Property Let P_LOCKED_ORG(value As Boolean)
   mLockedOrg = value
End Property

Public Property Get P_SELECTED() As Boolean
   P_SELECTED = mSelected
End Property

Public Property Get P_BUILD_NO() As String
   P_BUILD_NO = mBuildNo
End Property

Public Property Get P_BUILD_ID() As String
   P_BUILD_ID = mBuildID
End Property

Public Property Get P_BUILD_NAME() As String
   P_BUILD_NAME = mBuildName
End Property

Public Property Get P_BUILD_TYPE() As String
   P_BUILD_TYPE = mBuildType
End Property

Public Property Get P_BUILD_TYPE_NAME() As String
   P_BUILD_TYPE_NAME = mBuildtypeName
End Property

Public Property Get P_RECEIVE_DATE() As String
   P_RECEIVE_DATE = mReceive_date
End Property


Public Property Get P_PRICE() As String
   P_PRICE = mPrice
End Property


Private Sub cboBuildtype_Change()
On Error GoTo ErrHandle

 cboBuildtype.tag = mOffTypeData(cboBuildtype.listindex).id
 
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboBuildtype_Change")
   Err.Raise gErrhandler.LastErrNo, "cboBuildtype_Change", gErrhandler.LastErrMsg
End Sub

Private Sub cboBuildtype_Click()
On Error GoTo ErrHandle

 cboBuildtype.tag = mOffTypeData(cboBuildtype.listindex).id
 
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboBuildtype_Click")
   Err.Raise gErrhandler.LastErrNo, "cboBuildtype_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   
   Call ClearCondition
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   
   Call ClickCalendar(mskDate(Index))
   
   mLock.UnlockUI
   If mskDate(Index).Enabled Then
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
   If Not mLock.lockUI Then Exit Sub

   Call InitForm_Style(Me, blnSetGrid:=True)
   Call LoadCboData
   Call InitialGrid
   Call SetControlProperty
   Call SetTabIndex
   Call InitialData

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
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If Not ValidateCondition Then
      GoTo BEFORE_EXIT
   End If
   
   If Not ListAssetBuild Then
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

Private Sub mskDate_Change(Index As Integer)
On Error GoTo ErrHandle
   
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_GotFocus(Index As Integer)
On Error GoTo ErrHandle
   
   Call SetHighLightMaskEdBox(mskDate(Index))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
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

   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, True, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขครุภัณฑ์", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อครุภัณฑ์", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ตรวจรับ", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาทรัพย์สินสุทธิ", 6, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ID", 0, jgexAlignCenter, , , False)

   m_TotalWidth = 20

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.init(GCOL.C_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , True)

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = False
   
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
   

      cmdDate(0).Picture = LoadResPicture("CALENDAR", 0)
      cmdDate(1).Picture = LoadResPicture("CALENDAR", 0)
       txtBuild_id.maxLength = 20
       txtBuild_name.maxLength = 100
   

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
   txtBuild_id.tabIndex = Index
   Index = Index + 1
   cboBuildtype.tabIndex = Index
   Index = Index + 1
   txtBuild_name.tabIndex = Index
   Index = Index + 1
   mskDate(DATE_FROM).tabIndex = Index
   Index = Index + 1
   mskDate(DATE_TO).tabIndex = Index
   Index = Index + 1
   cmdSearch.tabIndex = Index
   Index = Index + 1
   cmdCancel.tabIndex = Index
   Index = Index + 1
   grdData.tabIndex = Index
   Index = Index + 1
   cmdChoose.tabIndex = Index
   Index = Index + 1
   cmdEnd.tabIndex = Index

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   Err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub InitialData()
On Error GoTo ErrHandle
   
   Me.Caption = TITLE_NAME & " [" & SCREEN_ID & "]"
   Screen.MousePointer = vbDefault
   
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
   
 txtBuild_id.Text = ""
 txtBuild_name.Text = ""
 mskDate(0).Text = gConstMskDate
 mskDate(1).Text = gConstMskDate
 cboBuildtype.Text = "ทั้งหมด"

   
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
   mCGridEx.Rebind
   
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
   mBuildNo = mCArray(grdData.row, GCOL.BUILD_NO)
   mBuildID = mCArray(grdData.row, GCOL.BUILD_ID)
   mBuildName = mCArray(grdData.row, GCOL.BUILD_NAME)
   mBuildType = cboBuildtype.Text
   mReceive_date = mCArray(grdData.row, GCOL.RECEIVE_DATE)
   mPrice = mCArray(grdData.row, GCOL.PRICE)
   mBuildtypeName = mCArray(grdData.row, GCOL.BUILD_TYPE_NAME)
   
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
   
   If mskDate(1).Text = gConstMskDate Then mskDate(1).Text = mskDate(0).Text

   If Not AccValidate_Date_FromTo_Ex(mskDate(0), mskDate(1), "วันที่ตรวจรับ" & "(จาก)", "วันที่ตรวจรับ" & "(ถึง)", False, False, False, enErrType) Then
      mLock.UnlockUI
      Select Case enErrType
         Case ERR_TYPE_FROM
            If mskDate(0).Enabled Then
               mskDate(0).SetFocus
            End If
         Case ERR_TYPE_TO
            If mskDate(1).Enabled Then
               mskDate(1).SetFocus
            End If
      End Select
      GoTo BEFORE_EXIT
   End If
    
   ValidateCondition = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateCondition")
   Err.Raise gErrhandler.LastErrNo, "ValidateCondition", gErrhandler.LastErrMsg
End Function

Private Function ListAssetBuild() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim i As Integer
   Dim lngRowCount As Long
   Dim lngColCount As Long
   Dim strData() As String
   Dim cls As clsPipeData

   ListAssetBuild = False
   
   strServiceName = "A4_SrhAssetBuild"
   
   mCArray.Clear
   mCGridEx.Rebind

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If


   If Not SASDAddVar(gSaSc, lngSin, "BUILD_NO", txtBuild_id.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BUILD_NAME", txtBuild_name.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ACC_STATUS", "A") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "LIKE_BUILD_NO", "Y") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BUILD_TYPE_ID", cboBuildtype.tag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "FROM_RECEIVE_DATE", DateDMY2YMD(mskDate(0).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "TO_RECEIVE_DATE", DateDMY2YMD(mskDate(1).Text)) Then GoTo BEFORE_EXIT
  

   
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
      If Not .init(gSaSc, ColumnPipe, lngRowCount, GCOL.C_COUNT, lngSout) Then
         GoTo BEFORE_EXIT
      End If

      Call .SetValue(GCOL.BUILD_ID, "BUILD_ID")
      Call .SetValue(GCOL.BUILD_NAME, "BUILD_NAME")
      Call .SetValue(GCOL.BUILD_NO, "BUILD_NO")
      Call .SetValue(GCOL.PRICE, "PRICE")
      Call .SetValue(GCOL.BUILD_TYPE_NAME, "BUILD_TYPE_NAME")
      Call .SetValue(GCOL.RECEIVE_DATE, "RECEIVE_DATE")


      For i = 1 To lngRowCount
         strData(GCOL.BUILD_ID) = .GetValue(GCOL.BUILD_ID)
         strData(GCOL.BUILD_NAME) = .GetValue(GCOL.BUILD_NAME)
         strData(GCOL.RECEIVE_DATE) = ThaiDate(.GetValue(GCOL.RECEIVE_DATE))
         strData(GCOL.BUILD_NO) = .GetValue(GCOL.BUILD_NO)
         strData(GCOL.PRICE) = Format_Number(.GetValue(GCOL.PRICE))
         strData(GCOL.BUILD_TYPE_NAME) = .GetValue(GCOL.BUILD_TYPE_NAME)
         If Not mCArray.Add(strData) Then
            GoTo BEFORE_EXIT
         End If
      Next i
   End With
   
   mCGridEx.Rebind
   
   ListAssetBuild = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ListAssetBuild")
   Err.Raise gErrhandler.LastErrNo, "ListAssetBuild", gErrhandler.LastErrMsg
End Function


Private Function LoadCboData() As Boolean
On Error GoTo ErrHandle
   
  Call LoadCboBuildingType(cboBuildtype, mOffTypeData, True)
  cboBuildtype.Text = "ทั้งหมด"
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadCboData")
   Err.Raise gErrhandler.LastErrNo, "LoadCboData", gErrhandler.LastErrMsg
End Function

Private Sub txtBuild_id_Change()
On Error GoTo ErrHandle
   
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBuild_id_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtBuild_name_Change()
On Error GoTo ErrHandle

   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBuild_name_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
