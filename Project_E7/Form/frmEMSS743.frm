VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS743 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาเอกสารการคืนซากอะไหล่"
   ClientHeight    =   5925
   ClientLeft      =   2985
   ClientTop       =   2220
   ClientWidth     =   8235
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5925
   ScaleWidth      =   8235
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1635
      Left            =   60
      TabIndex        =   5
      Top             =   90
      Width           =   8100
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   1
         Left            =   4275
         Style           =   1  'Graphical
         TabIndex        =   15
         Top             =   720
         Width           =   315
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   0
         Left            =   2355
         Style           =   1  'Graphical
         TabIndex        =   14
         TabStop         =   0   'False
         Top             =   720
         Width           =   315
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   6450
         TabIndex        =   1
         Top             =   600
         Width           =   1335
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   6450
         TabIndex        =   0
         Top             =   240
         Width           =   1335
      End
      Begin EMS.SmartTextBox txt05 
         Height          =   315
         Left            =   2130
         TabIndex        =   6
         Top             =   2265
         Width           =   4215
         _ExtentX        =   7435
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin EMS.SmartTextBox txtDocNo 
         Height          =   315
         Left            =   1230
         TabIndex        =   10
         Top             =   330
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   0
         Left            =   1230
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
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   1
         Left            =   3150
         TabIndex        =   13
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
      Begin EMS.SmartTextBox txtF104No 
         Height          =   315
         Left            =   1230
         TabIndex        =   16
         Top             =   1110
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่ พ.1-04 "
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   2
         Left            =   255
         TabIndex        =   17
         Top             =   1110
         Width           =   915
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "เอกสารเลขที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   1
         Left            =   285
         TabIndex        =   11
         Top             =   330
         Width           =   885
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่เอกสาร"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   0
         Left            =   330
         TabIndex        =   9
         Top             =   720
         Width           =   840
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
         Left            =   2910
         TabIndex        =   8
         Top             =   720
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
         TabIndex        =   7
         Top             =   2325
         Width           =   990
      End
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   90
      TabIndex        =   3
      Top             =   5445
      Width           =   1230
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   6870
      TabIndex        =   4
      Top             =   5445
      Width           =   1230
   End
   Begin GridEX20.GridEX grdData 
      Height          =   3600
      Left            =   60
      TabIndex        =   2
      Top             =   1770
      Width           =   8085
      _ExtentX        =   14261
      _ExtentY        =   6350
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
      FormatStyle(1)  =   "frmEMSS743.frx":0000
      FormatStyle(2)  =   "frmEMSS743.frx":015C
      FormatStyle(3)  =   "frmEMSS743.frx":020C
      FormatStyle(4)  =   "frmEMSS743.frx":02C0
      FormatStyle(5)  =   "frmEMSS743.frx":0398
      FormatStyle(6)  =   "frmEMSS743.frx":0450
      FormatStyle(7)  =   "frmEMSS743.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmEMSS743.frx":0550
   End
End
Attribute VB_Name = "frmEMSS743"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS743"
Private Const TITLE_NAME = "ค้นหาเอกสารการรับคืนซากอะไหล่"
Private Const SCREEN_ID = "EMSS743"
Private Const CONST_COL_COUNT = 7

Private Const CONST_PART_RETURN_ID = 0
Private Const CONST_DOC_NO = 1
Private Const CONST_DOC_DATE = 2
Private Const CONST_REC_DATE = 3
Private Const CONST_FROM_SECTION = 4
Private Const CONST_TO_SECTION = 5
Private Const CONST_REMARK = 6

Private mCArray As CGrdArray
Private mCGridEx As CGridEX

Private mPartReturnID As String
Private mConfirm As Boolean

'###############################################
'##                                              Property                                                   ##
'###############################################

Public Property Get GetConfirm() As Boolean
   GetConfirm = mConfirm
End Property

Public Property Get GetPartReturnID() As String
   GetPartReturnID = mPartReturnID
End Property

'###############################################
'##                                          Form Event                                                  ##
'###############################################

Private Sub Form_Load()
On Error GoTo ErrHandle

   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   
   Call InitForm_Style(Me, True, True)
   Call InitData
   Call InitGrid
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
   Set frmEMSS743 = Nothing
'   Screen.MousePointer = vbDefault
   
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
   
   If Not SearchReturn Then
      GoTo BEFORE_EXIT
   End If
   
   If mCArray.ItemCount > 0 Then
      cmdChoose.Enabled = True
   Else
      cmdChoose.Enabled = False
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
   
   mConfirm = False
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
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDate(Index))
   
   Me.Enabled = True
   If mskDate(Index).Enabled Then
      mskDate(Index).SetFocus
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Click")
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
   If Not mLock.LockUI Then
      Exit Sub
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

Private Sub InitData()
On Error GoTo ErrHandle
   
   Dim i As Integer
   
   Me.Caption = TITLE_NAME & " [" & SCREEN_ID & "]"
   
   Screen.MousePointer = vbDefault
   cmdChoose.Enabled = False
   
    For i = 0 To cmdDate.count - 1
        cmdDate(i).Picture = LoadResPicture("CALENDAR", 0)
    Next i
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitData")
   Err.Raise gErrhandler.LastErrNo, "InitData", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle

   Dim Index As Integer
   Dim obj As control
   
   For Each obj In Me
      If Not TypeOf obj Is Label And Not TypeOf obj Is Frame Then
         obj.TabStop = True
      End If
   Next
   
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
   txtF104No.TabIndex = Index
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
   Err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub SetInitControlProperty()
On Error GoTo ErrHandle

   txtDocNo.maxLength = 20
   txtF104No.maxLength = 20

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetInitControlProperty")
   Err.Raise gErrhandler.LastErrNo, "SetInitControlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub MyChooseClick()
On Error GoTo ErrHandle
   
   If mCArray.ItemCount = 0 Then
      GoTo BEFORE_EXIT
   End If
   
   mConfirm = True
   mPartReturnID = mCArray.data(grdData.row, CONST_PART_RETURN_ID)
   
   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyChooseClick")
   Err.Raise gErrhandler.LastErrNo, "MyChooseClick", gErrhandler.LastErrMsg
End Sub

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
      If TypeOf obj Is GridEX Then
         mCGridEx.DataClear
      End If
   Next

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

Private Sub InitGrid()
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   
   Set mCGridEx = New CGridEX
   Set mCArray = New CGrdArray
   
   Call Grid_Init_Default(grdData, True, False, False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PART_RETURN_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เอกสาร", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่เอกสาร", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่รับคืน", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จาก", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ถึง", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเหตุ", 5, jgexAlignLeft)

   m_TotalWidth = 20

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)

   Call mCArray.Init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   Call mCGridEx.Rebind
     
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = False

BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
    Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function SearchReturn() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim i As Integer
   Dim lngRowCount As Long
   Dim lngColCount As Long
   Dim strDOH_NO As String
   
   Dim pData() As String
   Dim aStart() As Long
   Dim aString() As String
   Dim aEof() As Boolean

   SearchReturn = False
   
   strServiceName = "E7_LstReturn"
   
   mCArray.Clear
   mCGridEx.Rebind

   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   'Add Var
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", gCurrBudgetType) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.Org_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "DOC_NO", Trim$(txtDocNo.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If mskDate(0).Text <> gConstMskDate Then
      If Not SASDAddVar(gSASc, lngSin, "S_DOC_DATE", DateDMY2YMD(Trim$(mskDate(0).Text))) Then
         GoTo BEFORE_EXIT
      End If
   End If
   If mskDate(1).Text <> gConstMskDate Then
      If Not SASDAddVar(gSASc, lngSin, "E_DOC_DATE", DateDMY2YMD(Trim$(mskDate(1).Text))) Then
         GoTo BEFORE_EXIT
      End If
   End If
   If Not SASDAddVar(gSASc, lngSin, "F104_NO", Trim$(txtF104No.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "RETURN_TYPE", RETURN_TYPE_D) Then
      GoTo BEFORE_EXIT
   End If
   
   'Call Service
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_List(gSASc, lngSout, lngRetCode, strRetMsg, True) Then
      GoTo BEFORE_EXIT
   End If

   If lngRetCode <> RET_OK Then
      cmdChoose.Enabled = False
      GoTo BEFORE_EXIT
   End If
   
   lngRowCount = val(SASDGetValue(gSASc, lngSout, "ROW_COUNT"))
   lngColCount = val(SASDGetValue(gSASc, lngSout, "COL_COUNT"))
   ReDim pData(CONST_COL_COUNT - 1) As String
   
   Dim cls As clsPipeData
   Set cls = New clsPipeData
   
   If Not cls.Init(gSASc, ColumnPipe, lngRowCount, lngColCount, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   Call cls.SetValue(CONST_PART_RETURN_ID, "PART_RETURN_ID")
   Call cls.SetValue(CONST_DOC_NO, "DOC_NO")
   Call cls.SetValue(CONST_DOC_DATE, "DOC_DATE")
   Call cls.SetValue(CONST_REC_DATE, "REC_DATE")
   Call cls.SetValue(CONST_FROM_SECTION, "FROM_SECTION")
   Call cls.SetValue(CONST_TO_SECTION, "TO_SECTION")
   Call cls.SetValue(CONST_REMARK, "REMARK")
   
   mCArray.Clear
   For i = 0 To lngRowCount - 1
      pData(CONST_PART_RETURN_ID) = cls.GetValue(CONST_PART_RETURN_ID)
      pData(CONST_DOC_NO) = cls.GetValue(CONST_DOC_NO)
      pData(CONST_DOC_DATE) = ThaiDate(cls.GetValue(CONST_DOC_DATE))
      pData(CONST_REC_DATE) = ThaiDate(cls.GetValue(CONST_REC_DATE))
      pData(CONST_FROM_SECTION) = cls.GetValue(CONST_FROM_SECTION)
      pData(CONST_TO_SECTION) = cls.GetValue(CONST_TO_SECTION)
      pData(CONST_REMARK) = cls.GetValue(CONST_REMARK)
      
      If Not mCArray.Add(pData) Then
         GoTo BEFORE_EXIT
      End If
   Next i

   
'   ReDim aStart(CONST_COL_COUNT - 1) As Long
'   ReDim aString(CONST_COL_COUNT - 1) As String
'   ReDim aEof(CONST_COL_COUNT - 1) As Boolean
'
'   For i = 0 To CONST_COL_COUNT - 1
'      aStart(i) = 1
'   Next i
'
'   aString(CONST_PART_RETURN_ID) = SASDGetValue(gSaSc, lngSout, "PART_RETURN_ID")
'   aString(CONST_DOC_NO) = SASDGetValue(gSaSc, lngSout, "DOC_NO")
'   aString(CONST_DOC_DATE) = SASDGetValue(gSaSc, lngSout, "DOC_DATE")
'   aString(CONST_REC_DATE) = SASDGetValue(gSaSc, lngSout, "REC_DATE")
'   aString(CONST_FROM_SECTION) = SASDGetValue(gSaSc, lngSout, "FROM_SECTION")
'   aString(CONST_TO_SECTION) = SASDGetValue(gSaSc, lngSout, "TO_SECTION")
'   aString(CONST_REMARK) = SASDGetValue(gSaSc, lngSout, "REMARK")
'
'   For i = 0 To lngRowCount - 1
'
'      pData(CONST_PART_RETURN_ID) = GetParam(aString(CONST_PART_RETURN_ID), aStart(CONST_PART_RETURN_ID), aEof(CONST_PART_RETURN_ID))
'      pData(CONST_DOC_NO) = GetParam(aString(CONST_DOC_NO), aStart(CONST_DOC_NO), aEof(CONST_DOC_NO))
'      pData(CONST_DOC_DATE) = GetParam(aString(CONST_DOC_DATE), aStart(CONST_DOC_DATE), aEof(CONST_DOC_DATE))
'      pData(CONST_REC_DATE) = GetParam(aString(CONST_REC_DATE), aStart(CONST_REC_DATE), aEof(CONST_REC_DATE))
'      pData(CONST_FROM_SECTION) = GetParam(aString(CONST_FROM_SECTION), aStart(CONST_FROM_SECTION), aEof(CONST_FROM_SECTION))
'      pData(CONST_TO_SECTION) = GetParam(aString(CONST_TO_SECTION), aStart(CONST_TO_SECTION), aEof(CONST_TO_SECTION))
'      pData(CONST_REMARK) = GetParam(aString(CONST_REMARK), aStart(CONST_REMARK), aEof(CONST_REMARK))
'
'      If Not mCArray.Add(pData) Then
'         GoTo BEFORE_EXIT
'      End If
'
'   Next i
   
   mCGridEx.Rebind
   
   SearchReturn = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "SearchReturn")
   Err.Raise gErrhandler.LastErrNo, "SearchReturn", gErrhandler.LastErrMsg
End Function

Private Function ValidateData()
On Error GoTo ErrHandle
   
   ValidateData = False
   
   If Len(Trim$(txtDocNo.Text)) = 0 And mskDate(0).Text = gConstMskDate And mskDate(1).Text = gConstMskDate And Len(Trim$(txtF104No.Text)) = 0 Then
      MsgBox GetMsg(Require_Condition), vbExclamation, MSG_TITLE_EXCLAMATION
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateMaskedDate(mskDate(0), "วันที่เอกสาร (จาก) ", False) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateMaskedDate(mskDate(1), "วันที่เอกสาร (ถึง) ", False) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CheckDateFromTo(mskDate(0).Text, mskDate(1).Text, "วันที่เอกสาร (จาก) ", "วันที่เอกสาร (ถึง) ") Then
      Me.Enabled = True
      If mskDate(0).Enabled Then
         mskDate(0).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValiDateData")
   Err.Raise gErrhandler.LastErrNo, "ValiDateData", gErrhandler.LastErrMsg
End Function

Private Function ValidateMaskedDate(obj As MaskEdBox, name As String, Optional isRequire As Boolean = True) As Boolean
On Error GoTo ErrHandle
   
   ValidateMaskedDate = False
   
   If Not Validate_Date(obj.Text, isRequire, , name, , False) Then
      Me.Enabled = True
      If obj.Enabled And obj.Visible Then
         obj.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   ValidateMaskedDate = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateMaskedDate")
   Err.Raise gErrhandler.LastErrNo, "ValidateMaskedDate", gErrhandler.LastErrMsg
End Function
