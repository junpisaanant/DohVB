VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS352s 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นรายงานการรับ-จ่ายน้ำมันหล่อลื่น"
   ClientHeight    =   4935
   ClientLeft      =   2895
   ClientTop       =   1890
   ClientWidth     =   8310
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4935
   ScaleWidth      =   8310
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   300
      Left            =   7140
      TabIndex        =   11
      Top             =   4560
      Width           =   1100
   End
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   300
      Left            =   120
      TabIndex        =   10
      Top             =   4560
      Width           =   1100
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ค้นหา"
      Height          =   1095
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   8085
      Begin VB.ComboBox cboMonth 
         Height          =   315
         Left            =   4200
         Style           =   2  'Dropdown List
         TabIndex        =   4
         Top             =   300
         Width           =   1455
      End
      Begin VB.OptionButton optServiceCar 
         BackColor       =   &H00FFFFFF&
         Caption         =   "รถบริการหล่อลื่น"
         Height          =   255
         Left            =   180
         TabIndex        =   2
         Top             =   720
         Width           =   1455
      End
      Begin VB.OptionButton optServiceCenter 
         BackColor       =   &H00FFFFFF&
         Caption         =   "หน่วยบริการหล่อลื่น"
         Height          =   255
         Left            =   180
         TabIndex        =   1
         Top             =   360
         Width           =   1755
      End
      Begin VB.ComboBox cboServiceCar 
         Height          =   315
         ItemData        =   "frmEMSS352s.frx":0000
         Left            =   1650
         List            =   "frmEMSS352s.frx":0002
         Style           =   2  'Dropdown List
         TabIndex        =   3
         Top             =   660
         Width           =   2085
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   6780
         TabIndex        =   8
         Top             =   600
         Width           =   1100
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   6780
         TabIndex        =   7
         Top             =   240
         Width           =   1100
      End
      Begin EMS.SmartTextBox txtDocNo 
         Height          =   315
         Left            =   4860
         TabIndex        =   6
         Top             =   660
         Width           =   1635
         _ExtentX        =   2884
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   20
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         Id              =   ""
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
      Begin EMS.SmartTextBox txtYear 
         Height          =   315
         Left            =   6060
         TabIndex        =   5
         Top             =   300
         Width           =   435
         _ExtentX        =   767
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   4
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   "2547"
         Id              =   ""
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
      Begin VB.Label lblYear 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "พ.ศ."
         Height          =   255
         Left            =   5580
         TabIndex        =   14
         Top             =   300
         Width           =   435
      End
      Begin VB.Label lblMonth 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ประจำเดือน"
         Height          =   255
         Left            =   3300
         TabIndex        =   13
         Top             =   330
         Width           =   855
      End
      Begin VB.Label lblP607ID 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่ พ.6-07"
         Height          =   255
         Left            =   3840
         TabIndex        =   12
         Top             =   690
         Width           =   975
      End
   End
   Begin GridEX20.GridEX grdData 
      Height          =   3195
      Left            =   120
      TabIndex        =   9
      Top             =   1260
      Width           =   8085
      _ExtentX        =   14261
      _ExtentY        =   5636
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
      ColumnsCount    =   11
      Column(1)       =   "frmEMSS352s.frx":0004
      Column(2)       =   "frmEMSS352s.frx":0148
      Column(3)       =   "frmEMSS352s.frx":0274
      Column(4)       =   "frmEMSS352s.frx":03A0
      Column(5)       =   "frmEMSS352s.frx":04A8
      Column(6)       =   "frmEMSS352s.frx":05D0
      Column(7)       =   "frmEMSS352s.frx":06D8
      Column(8)       =   "frmEMSS352s.frx":07FC
      Column(9)       =   "frmEMSS352s.frx":08FC
      Column(10)      =   "frmEMSS352s.frx":0A00
      Column(11)      =   "frmEMSS352s.frx":0B00
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS352s.frx":0C04
      FormatStyle(2)  =   "frmEMSS352s.frx":0D60
      FormatStyle(3)  =   "frmEMSS352s.frx":0E10
      FormatStyle(4)  =   "frmEMSS352s.frx":0EC4
      FormatStyle(5)  =   "frmEMSS352s.frx":0F9C
      FormatStyle(6)  =   "frmEMSS352s.frx":1054
      ImageCount      =   0
      PrinterProperties=   "frmEMSS352s.frx":1134
   End
End
Attribute VB_Name = "frmEMSS352s"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const CONST_COL_COUNT = 13

Private Const CONST_ORDER = 0
Private Const CONST_SERVICE_TYPE = 1
Private Const CONST_DOH_NO = 2
Private Const CONST_YEAR_MONTH = 3
Private Const CONST_P607 = 4
Private Const CONST_DOC_DATE = 5
Private Const CONST_SERVICE_BOSS_NAME = 6
Private Const CONST_CREATE_USER = 7
Private Const CONST_CREATE_DATETIME = 8
Private Const CONST_UPDATE_USER = 9
Private Const CONST_UPDATE_DATETIME = 10
Private Const CONST_PETROL_CONTROL_ID = 11
Private Const CONST_YYYYMM = 12

Private mCArray As CGrdArray
Private mCGridEx As CGridEX

Private mDocNO As String
Private mSelect As Boolean
Private mMP As String
Private mServiceType As String

Private Const TITLE_NAME As String = "ค้นรายงานการรับ-จ่ายน้ำมันหล่อลื่น"
Private Const MODULE_NAME As String = "frmEMSS352s"
Private mLock As clsLockUI

Public Property Let ServiceType(pServiceType As String)
   mServiceType = pServiceType
End Property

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
   cmdSelect.Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Sub cboMonth_Click()
On Error GoTo ErrHandle

   Call ClearGrid
   If Len(cboMonth.List(cboMonth.listindex)) = 0 Then
      txtYear.Text = ""
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboMonth_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboServiceCar_Click()
On Error GoTo ErrHandle

   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboServiceCar_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClear_Click()
On Error GoTo ErrHandle

   Dim strDate As String
   Dim lngMonth As Long

   strDate = ThaiDate(frmMain.cStatusBar1.CurrentTime, True)
   lngMonth = val(mID$(strDate, 4, 5))
   txtYear.Text = Right$(strDate, 4)
   cboMonth.listindex = lngMonth
   txtDocNo.Text = ""
   
   Call ClearGrid
   cmdSelect.Enabled = False
   
   Me.Enabled = True
   
   If mServiceType = SEVICE_TYPE_CAR_FLAG Then
      If optServiceCar.Enabled Then
         optServiceCar.SetFocus
         optServiceCar.value = True
      End If
   Else
      If optServiceCenter.Enabled Then
         optServiceCenter.SetFocus
         optServiceCenter.value = True
      End If
   End If
   cboServiceCar.listindex = -1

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
   
   mSelect = False
   Me.Hide
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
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

   If Not VAlidateData Then
      GoTo BEFORE_EXIT
   End If

   If Not SearchPetrol Then
      GoTo BEFORE_EXIT
   End If
   
   If mCArray.ItemCount > 0 Then
      cmdSelect.Enabled = True
   Else
      cmdSelect.Enabled = False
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

Private Sub cmdSelect_Click()
On Error GoTo ErrHandle

   Call SelectPetrol

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSelect_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SelectPetrol()
On Error GoTo ErrHandle

   mSelect = True
   mDocNO = mCArray.data(grdData.RowIndex(grdData.row), CONST_P607)
   Me.Hide

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectPetrol")
   err.Raise gErrhandler.LastErrNo, "SelectPetrol", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle

   Set mLock = New clsLockUI
   Call mLock.init(Me)
   
   mMP = Screen.MousePointer
   
   Me.Caption = TITLE_NAME & " [" & SCREENNO(MODULE_NAME) & "]"
   Call InitForm_Style(Me)
   Call CenterForm(Me)
   Call InitGrid
   Call SETUI
   
   If Not ListLubricateCar Then
      GoTo BEFORE_EXIT
   End If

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

   Set mLock = Nothing
   Screen.MousePointer = mMP
   Set frmEMSS352s = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SETUI()
On Error GoTo ErrHandle

   Dim strDate As String
   Dim lngMonth As Long
   Dim i As Long

   If mServiceType = SEVICE_TYPE_CAR_FLAG Then
      optServiceCar.value = True
   Else
      optServiceCenter.value = True
   End If
   cmdSelect.Enabled = False

   cboMonth.Clear
   cboMonth.AddItem ""
   For i = 1 To UBound(LongMonthTH)
      cboMonth.AddItem LongMonthTH(i)
   Next i
   
   strDate = ThaiDate(frmMain.cStatusBar1.CurrentTime, True)
   lngMonth = val(mID$(strDate, 4, 5))
   txtYear.Text = Right$(strDate, 4)
   
   cboMonth.listindex = lngMonth

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetUI")
   err.Raise gErrhandler.LastErrNo, "SetUI", gErrhandler.LastErrMsg
End Sub


Private Function ListLubricateCar() As Boolean
On Error GoTo ErrHandle
   
   Dim i As Long
   Dim lngRow As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRecordCount As Long
   Dim strServiceType As String
   Dim strDohNo As String
   Dim blnHaveServiceCenter As Boolean

   ListLubricateCar = False
   
   strServiceName = "E3_LstLubricateCar"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_OPTION", "2") Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_List(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   lngRecordCount = val(gSASc.SASDGetValue(lngSout, "RECORD_COUNT"))
   
   cboServiceCar.Clear
   optServiceCenter.Enabled = False
   cboServiceCar.AddItem ""
   For i = 1 To lngRecordCount
   
      lngRow = i - 1
      
      strDohNo = SASDGetValue_Array(gSASc, lngSout, "DOH_NO", lngRow)
      If Len(strDohNo) = gBudgetEquipType.Gov_DOH_NO_Lenght Then
         strDohNo = FormatMask(strDohNo, gConstMachineMask8)
      Else
         strDohNo = FormatMask(strDohNo, gConstMachineMask9)
      End If
      strServiceType = SASDGetValue_Array(gSASc, lngSout, "SERVICE_TYPE", lngRow)
      If strServiceType = SEVICE_TYPE_CENTER_FLAG Then
         optServiceCenter.Enabled = True
      ElseIf strServiceType = SEVICE_TYPE_CAR_FLAG Then
         cboServiceCar.AddItem strDohNo
      End If
      
   Next i
   
   If cboServiceCar.ListCount > 0 Then
      cboServiceCar.listindex = 0
   End If
   
   ListLubricateCar = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ListLubricateCar")
   err.Raise gErrhandler.LastErrNo, "ListLubricateCar", gErrhandler.LastErrMsg
End Function

Private Function SearchPetrol() As Boolean
On Error GoTo ErrHandle
   
   Dim i As Long
   Dim lngRecordCount As Long
   Dim lngRow As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim strServiceOption As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   Dim pData() As String
   Dim strLike As String
   Dim strServiceType As String
   Dim strYearMonth As String
   Dim aStart() As Long
   Dim aString() As String
   Dim aEof() As Boolean
   Dim strDohNo As String

   SearchPetrol = False
   
   strServiceName = "E3_SrhPetrol"
   
   mCArray.Clear
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If optServiceCar.value Then
      strServiceType = SEVICE_TYPE_CAR_FLAG
      strDohNo = Trim$(cboServiceCar.List(cboServiceCar.listindex))
      If Len(strDohNo) > 0 Then
         strDohNo = Format_Machine(strDohNo, False)
      End If
      If Not SASDAddVar(gSASc, lngSin, "DOH_NO", strDohNo) Then
         GoTo BEFORE_EXIT
      End If
   Else
      strServiceType = SEVICE_TYPE_CENTER_FLAG
   End If
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_TYPE", strServiceType) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "P607", ReplaceStarWithPercent(Trim$(txtDocNo.Text), strLike)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "P607_LIKE", strLike) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If
   
   If Len(cboMonth.List(cboMonth.listindex)) > 0 Then
      strYearMonth = Trim$(txtYear.Text) & Format$(cboMonth.listindex, "00")
   Else
      strYearMonth = ""
      txtYear.Text = ""
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "YEAR_MONTH", strYearMonth) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_List(gSASc, lngSout, lngRetCode, strRetMsg, True) Then
      GoTo BEFORE_EXIT
   End If
   
   lngRecordCount = val(gSASc.SASDGetValue(lngSout, "ROW_COUNT"))
   ReDim pData(CONST_COL_COUNT - 1) As String
   ReDim aStart(CONST_COL_COUNT - 1) As Long
   ReDim aString(CONST_COL_COUNT - 1) As String
   ReDim aEof(CONST_COL_COUNT - 1) As Boolean
   
   For i = 0 To CONST_COL_COUNT - 1
      aStart(i) = 1
   Next i
   
   aString(CONST_ORDER) = CStr(i + 1)
   aString(CONST_PETROL_CONTROL_ID) = SASDGetValue(gSASc, lngSout, "PETROL_CONTROL_ID")
   aString(CONST_SERVICE_TYPE) = SASDGetValue(gSASc, lngSout, "SERVICE_TYPE")
   aString(CONST_DOH_NO) = SASDGetValue(gSASc, lngSout, "DOH_NO")
   aString(CONST_YEAR_MONTH) = SASDGetValue(gSASc, lngSout, "YEAR_MONTH")
   aString(CONST_P607) = SASDGetValue(gSASc, lngSout, "P607")
   aString(CONST_DOC_DATE) = SASDGetValue(gSASc, lngSout, "DOC_DATE")
   aString(CONST_SERVICE_BOSS_NAME) = SASDGetValue(gSASc, lngSout, "SERVICE_BOSS_NAME")
   
   aString(CONST_CREATE_USER) = SASDGetValue(gSASc, lngSout, "CREATE_USER")
   aString(CONST_CREATE_DATETIME) = SASDGetValue(gSASc, lngSout, "CREATE_DATETIME")
   aString(CONST_UPDATE_USER) = SASDGetValue(gSASc, lngSout, "UPDATE_USER")
   aString(CONST_UPDATE_DATETIME) = SASDGetValue(gSASc, lngSout, "UPDATE_DATETIME")
   
   For i = 0 To lngRecordCount - 1
   
      pData(CONST_ORDER) = CStr(i + 1)
      pData(CONST_PETROL_CONTROL_ID) = GetParam(aString(CONST_PETROL_CONTROL_ID), aStart(CONST_PETROL_CONTROL_ID), aEof(CONST_PETROL_CONTROL_ID))
      strServiceType = GetParam(aString(CONST_SERVICE_TYPE), aStart(CONST_SERVICE_TYPE), aEof(CONST_SERVICE_TYPE))
      pData(CONST_SERVICE_TYPE) = GetServiceTypeDesc2(strServiceType)
      strDohNo = GetParam(aString(CONST_DOH_NO), aStart(CONST_DOH_NO), aEof(CONST_DOH_NO))
      If strServiceType = SEVICE_TYPE_CAR_FLAG Then
         If Len(strDohNo) = gBudgetEquipType.Gov_DOH_NO_Lenght Then
            pData(CONST_DOH_NO) = FormatMask(strDohNo, gConstMachineMask8)
         Else
            pData(CONST_DOH_NO) = FormatMask(strDohNo, gConstMachineMask9)
         End If
         'pData(CONST_DOH_NO) = Format_Machine(strDohNo, True)
      Else
         pData(CONST_DOH_NO) = ""
      End If
      pData(CONST_YYYYMM) = GetParam(aString(CONST_YEAR_MONTH), aStart(CONST_YEAR_MONTH), aEof(CONST_YEAR_MONTH))
      pData(CONST_YEAR_MONTH) = YearMonth(pData(CONST_YYYYMM), True)
      
      pData(CONST_P607) = GetParam(aString(CONST_P607), aStart(CONST_P607), aEof(CONST_P607))
      pData(CONST_DOC_DATE) = UserDateToThai(GetParam(aString(CONST_DOC_DATE), aStart(CONST_DOC_DATE), aEof(CONST_DOC_DATE)))
      pData(CONST_SERVICE_BOSS_NAME) = GetParam(aString(CONST_SERVICE_BOSS_NAME), aStart(CONST_SERVICE_BOSS_NAME), aEof(CONST_SERVICE_BOSS_NAME))
      
      pData(CONST_CREATE_USER) = GetParam(aString(CONST_CREATE_USER), aStart(CONST_CREATE_USER), aEof(CONST_CREATE_USER))
      pData(CONST_CREATE_DATETIME) = UserDateToThai(GetParam(aString(CONST_CREATE_DATETIME), aStart(CONST_CREATE_DATETIME), aEof(CONST_CREATE_DATETIME)))
      pData(CONST_UPDATE_USER) = GetParam(aString(CONST_UPDATE_USER), aStart(CONST_UPDATE_USER), aEof(CONST_UPDATE_USER))
      pData(CONST_UPDATE_DATETIME) = UserDateToThai(GetParam(aString(CONST_UPDATE_DATETIME), aStart(CONST_UPDATE_DATETIME), aEof(CONST_UPDATE_DATETIME)))
             
      If Not mCArray.Add(pData) Then
         GoTo BEFORE_EXIT
      End If
      
   Next i
   
   mCGridEx.Rebind
   
   SearchPetrol = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "SearchPetrol")
   err.Raise gErrhandler.LastErrNo, "SearchPetrol", gErrhandler.LastErrMsg
End Function

Private Sub grdData_DblClick()
On Error GoTo ErrHandle

   Call SelectPetrol

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call SelectPetrol

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optServiceCar_Click()
On Error GoTo ErrHandle

   Call ClearGrid
   cboServiceCar.Visible = optServiceCar.value
   If Not optServiceCar.value Then
      cboServiceCar.listindex = -1
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optServiceCar_Click")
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

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วย/รถบริการ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขรถบริการ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เดือนปีเอกสาร", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เอกสาร", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่เอกสาร", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หัวหน้าหน่วย", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้สร้าง", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่สร้าง", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้แก้ไข", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่แก้ไข", 3, jgexAlignCenter)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "CONST_PETROL_CONTROL_ID", 0, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "CONST_YYYYMM", 0, jgexAlignCenter, jgexNoButton, , False)
   
   m_TotalWidth = 13

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub optServiceCenter_Click()
On Error GoTo ErrHandle

   Call ClearGrid
   cboServiceCar.Visible = Not optServiceCenter.value
   If Not optServiceCar.value Then
      cboServiceCar.listindex = -1
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optServiceCenter_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function VAlidateData() As Boolean
On Error GoTo ErrHandle

   VAlidateData = False

   If Not optServiceCar.value And Not optServiceCenter.value Then
      MsgBox GetMsg(Reguire_OptionButton, "หน่วยหรือรถบริการ"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If optServiceCenter.Enabled Then
         optServiceCenter.SetFocus
         optServiceCenter.value = True
      End If
      GoTo BEFORE_EXIT
   End If
   
   If optServiceCar.value Then
      If cboServiceCar.listindex = -1 Then
         MsgBox GetMsg(Require_Data_Combo, "รถบริการหล่อลื่น"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If cboServiceCar.Enabled Then
            cboServiceCar.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
'   If cboMonth.ListIndex = -1 Then
'      MsgBox GetMsg(Require_Data_Combo, "ประจำเดือน"), vbExclamation, MSG_TITLE_EXCLAMATION
'      Me.Enabled = True
'      If cboMonth.Enabled Then
'         cboMonth.SetFocus
'      End If
'      GoTo BEFORE_EXIT
'   End If
   
   If Len(cboMonth.List(cboMonth.listindex)) > 0 Then
      If Not Validate_Year(txtYear, True) Then
         Me.Enabled = True
         If txtYear.Enabled Then
            txtYear.SetFocus
         End If
      GoTo BEFORE_EXIT
      End If
   End If
   
   VAlidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Public Property Get DocNo() As String
   DocNo = mDocNO
End Property

Public Property Get Selected() As Boolean
   Selected = mSelect
End Property

Private Sub txtDocNo_Change()
On Error GoTo ErrHandle

   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocNo_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtDocNo)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_GotFocus")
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
