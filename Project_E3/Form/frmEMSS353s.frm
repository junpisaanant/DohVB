VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMask32.ocx"
Begin VB.Form frmEMSS353s 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาใบสั่งจ่ายน้ำมัน"
   ClientHeight    =   4935
   ClientLeft      =   3015
   ClientTop       =   2910
   ClientWidth     =   8310
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4935
   ScaleWidth      =   8310
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   300
      Left            =   7140
      TabIndex        =   14
      Top             =   4560
      Width           =   1100
   End
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Enabled         =   0   'False
      Height          =   300
      Left            =   120
      TabIndex        =   13
      Top             =   4560
      Width           =   1100
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ค้นหา"
      Height          =   1755
      Left            =   120
      TabIndex        =   15
      Top             =   120
      Width           =   8055
      Begin VB.ComboBox cboServiceCar 
         Enabled         =   0   'False
         Height          =   315
         ItemData        =   "frmEMSS353s.frx":0000
         Left            =   1740
         List            =   "frmEMSS353s.frx":0002
         Style           =   2  'Dropdown List
         TabIndex        =   8
         Top             =   1320
         Width           =   1635
      End
      Begin VB.OptionButton optServiceCenter 
         BackColor       =   &H00FFFFFF&
         Caption         =   "หน่วยบริการหล่อลื่น"
         Height          =   255
         Left            =   3450
         TabIndex        =   9
         Top             =   1380
         Width           =   1755
      End
      Begin VB.OptionButton optServiceCar 
         BackColor       =   &H00FFFFFF&
         Caption         =   "รถบริการหล่อลื่น"
         Height          =   255
         Left            =   270
         TabIndex        =   7
         Top             =   1380
         Width           =   1455
      End
      Begin VB.CommandButton cmdMachineID 
         Caption         =   "..."
         Height          =   300
         Left            =   3420
         TabIndex        =   2
         Top             =   600
         Width           =   300
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   1
         Left            =   5040
         Style           =   1  'Graphical
         TabIndex        =   6
         Top             =   960
         Width           =   300
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   0
         Left            =   3060
         Style           =   1  'Graphical
         TabIndex        =   4
         Top             =   960
         Width           =   300
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   6780
         TabIndex        =   11
         Top             =   600
         Width           =   1100
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   6780
         TabIndex        =   10
         Top             =   240
         Width           =   1100
      End
      Begin EMS.SmartTextBox txtDocNo 
         Height          =   315
         Left            =   1740
         TabIndex        =   0
         Top             =   240
         Width           =   1635
         _ExtentX        =   2884
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   0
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
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   0
         Left            =   1740
         TabIndex        =   3
         Top             =   960
         Width           =   1275
         _ExtentX        =   2249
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
         Left            =   3720
         TabIndex        =   5
         Top             =   960
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskMachineNo 
         Height          =   300
         Left            =   1740
         TabIndex        =   1
         Top             =   600
         Width           =   1635
         _ExtentX        =   2884
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   18
         Mask            =   "##-#####-####-##-#"
         PromptChar      =   "_"
      End
      Begin VB.Label lblMachineID 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเลขเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   120
         TabIndex        =   19
         Top             =   600
         Width           =   1605
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         Height          =   255
         Index           =   1
         Left            =   3420
         TabIndex        =   18
         Top             =   960
         Width           =   255
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่"
         Height          =   255
         Index           =   0
         Left            =   360
         TabIndex        =   17
         Top             =   960
         Width           =   1335
      End
      Begin VB.Label lblP608ID 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่ พ.1-03"
         Height          =   255
         Left            =   720
         TabIndex        =   16
         Top             =   240
         Width           =   975
      End
   End
   Begin GridEX20.GridEX grdData 
      Height          =   2595
      Left            =   120
      TabIndex        =   12
      Top             =   1920
      Width           =   8085
      _ExtentX        =   14261
      _ExtentY        =   4577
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
      ColumnsCount    =   10
      Column(1)       =   "frmEMSS353s.frx":0004
      Column(2)       =   "frmEMSS353s.frx":0164
      Column(3)       =   "frmEMSS353s.frx":02A0
      Column(4)       =   "frmEMSS353s.frx":03D4
      Column(5)       =   "frmEMSS353s.frx":04D4
      Column(6)       =   "frmEMSS353s.frx":05DC
      Column(7)       =   "frmEMSS353s.frx":06E8
      Column(8)       =   "frmEMSS353s.frx":07E8
      Column(9)       =   "frmEMSS353s.frx":08EC
      Column(10)      =   "frmEMSS353s.frx":09EC
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS353s.frx":0AF0
      FormatStyle(2)  =   "frmEMSS353s.frx":0C4C
      FormatStyle(3)  =   "frmEMSS353s.frx":0CFC
      FormatStyle(4)  =   "frmEMSS353s.frx":0DB0
      FormatStyle(5)  =   "frmEMSS353s.frx":0E88
      FormatStyle(6)  =   "frmEMSS353s.frx":0F40
      ImageCount      =   0
      PrinterProperties=   "frmEMSS353s.frx":1020
   End
End
Attribute VB_Name = "frmEMSS353s"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const CONST_COL_COUNT = 12

Private Const CONST_DOC_DATE = 0
Private Const CONST_PETROL_CONTROL_DOC_NO = 1
Private Const CONST_PETROL_REQ_DOC_NO = 2
Private Const CONST_DOH_NO = 3
Private Const CONST_Doc_Status = 4
Private Const CONST_UPDATE_STOCK_USER = 5
Private Const CONST_UPDATE_STOCK_DATETIME = 6
Private Const CONST_CREATE_USER = 7
Private Const CONST_CREATE_DATETIME = 8
Private Const CONST_UPDATE_USER = 9
Private Const CONST_UPDATE_DATETIME = 10

Private Const CONST_PETROL_REQUEST_ID = 11

Private mCGridEx As CGridEX
Private mCArray As CGrdArray
Private mMP As String
Private mSelect As Boolean
Private mDocNO As String
Private mPetrolControlID As String
Private mServiceType As String

Private Const TITLE_NAME As String = "ค้นหาใบสั่งจ่ายน้ำมัน"
Private Const MODULE_NAME As String = "frmEMSS353s"
Private mLock As clsLockUI

Public Property Let ServiceType(pServiceType As String)
   mServiceType = pServiceType
End Property

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle

   Me.Hide
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_Click")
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
   cmdSelect.Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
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

   txtDocNo.Text = ""
   If gCurrBudgetEquipType = gBudgetEquipType.Gov_Code Then
      mskMachineNo.Text = gConstMachineFormat8
   Else
      mskMachineNo.Text = gConstMachineFormat9
   End If
   mskDate(0).Text = gConstMskDate
   mskDate(1).Text = gConstMskDate
   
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
   
'   optServiceCar.value = False
'   optServiceCenter.value = False
'   cboServiceCar.listindex = 0
'   cboServiceCar.Enabled = False
   
   Call ClearGrid
   cmdSelect.Enabled = False
   
   Me.Enabled = True
   If txtDocNo.Enabled Then
      txtDocNo.SetFocus
   End If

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

Private Sub cmdDate_Click(index As Integer)
On Error GoTo ErrHandle

   Call ClickCalendar(mskDate(index))
   Me.Enabled = True
   If mskDate(index).Enabled Then
      mskDate(index).SetFocus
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

Private Sub cmdMachineID_Click()
On Error GoTo ErrHandle

   Call SelectDOH
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdMachineID_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SelectDOH()
On Error GoTo ErrHandle

   Dim strNo As String
   
   frmEMSS_301.show vbModal
   
      If frmEMSS_301.gConfirm Then
         mskMachineNo.Text = frmEMSS_301.gDOH_NO
         'mDohId = frmEMSS_301.gDOH_ID
      End If
      
   Unload frmEMSS_301

   If mskMachineNo.Enabled Then
      mskMachineNo.SetFocus
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectDOH")
   err.Raise gErrhandler.LastErrNo, "SelectDOH", gErrhandler.LastErrMsg
End Sub

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not VAlidateData Then
      GoTo BEFORE_EXIT
   End If

   If Not SearchPetrolRequest Then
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

   Call SelectPetrolRequest

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSelect_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SelectPetrolRequest()
On Error GoTo ErrHandle

   If grdData.row <= 0 Then
      GoTo BEFORE_EXIT
   End If

   mSelect = True
   mDocNO = mCArray.data(grdData.RowIndex(grdData.row), CONST_PETROL_REQ_DOC_NO)
   Me.Hide

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectPetrolrequest")
   err.Raise gErrhandler.LastErrNo, "SelectPetrolrequest", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle

   Set mLock = New clsLockUI
   Call mLock.init(Me)
   
   mMP = Screen.MousePointer
   Call InitForm_Style(Me)
   Call CenterForm(Me)
   Call InitGrid

   Call InitMaskMachine(mskMachineNo)
'   If gCurrBudgetEquipType = gBudgetEquipType.Gov_Code Then
'      mskMachineNo.Mask = gConstMachineMask8
'   Else
'      mskMachineNo.Mask = gConstMachineMask9
'   End If

   Me.Caption = TITLE_NAME & " [" & SCREENNO(MODULE_NAME) & "]"

   cmdDate(0).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(1).Picture = LoadResPicture("CALENDAR", 0)
   
   If mServiceType = SEVICE_TYPE_CAR_FLAG Then
      optServiceCar.value = True
   Else
      optServiceCenter.value = True
   End If
'   optServiceCar.value = False
'   optServiceCenter.value = False
   cmdSelect.Enabled = False
   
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
   Set frmEMSS353s = Nothing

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
   Set mCArray = New CGrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ใบสั่งจ่ายน้ำมัน", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบรับ-จ่ายน้ำมัน", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบสั่งจ่ายน้ำมัน", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะปิด", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้ตัดน้ำมัน", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ตัดน้ำมัน", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้สร้าง", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่สร้าง", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้แก้ไข", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่แก้ไข", 3, jgexAlignCenter)
   

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "CONST_PETROL_REQUEST_ID", 0, jgexAlignCenter, jgexNoButton, , False)
   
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

Private Function SearchPetrolRequest() As Boolean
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
   Dim aStart() As Long
   Dim aString() As String
   Dim aEof() As Boolean
   
   Dim strServiceType As String
   Dim strDohNo As String

   SearchPetrolRequest = False
   
   strServiceName = "E3_SrhPetrolRequest"
   
   mCArray.Clear
   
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
   If Not SASDAddVar(gSASc, lngSin, "PETROL_REQ_DOC_NO", Trim$(txtDocNo.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "PETROL_CONTROL_ID", Trim$(mPetrolControlID)) Then
      GoTo BEFORE_EXIT
   End If
   
   If mskMachineNo.Text <> gConstMachineFormat8 And mskMachineNo.Text <> gConstMachineFormat9 Then
      strDohNo = Format_Machine(mskMachineNo.Text, False)
   Else
      strDohNo = ""
   End If
   If Not SASDAddVar(gSASc, lngSin, "DOH_NO", strDohNo) Then
      GoTo BEFORE_EXIT
   End If
   
   If mskDate(0).Text <> gConstMskDate Then
      If Not SASDAddVar(gSASc, lngSin, "START_DOC_DATE", DateDMY2YMD(mskDate(0).Text)) Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   If mskDate(1).Text <> gConstMskDate Then
      If Not SASDAddVar(gSASc, lngSin, "END_DOC_DATE", DateDMY2YMD(mskDate(1).Text)) Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   If optServiceCar.value Then
      strServiceType = SEVICE_TYPE_CAR_FLAG
      strDohNo = Trim$(cboServiceCar.List(cboServiceCar.listindex))
      If Len(strDohNo) > 0 Then
         strDohNo = Format_Machine(strDohNo, False)
      End If
      If Not SASDAddVar(gSASc, lngSin, "DOH_CAR_NO", strDohNo) Then
         GoTo BEFORE_EXIT
      End If
   ElseIf optServiceCenter.value Then
      strServiceType = SEVICE_TYPE_CENTER_FLAG
   Else
      strServiceType = ""
   End If
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_TYPE", strServiceType) Then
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
   
   aString(CONST_PETROL_CONTROL_DOC_NO) = SASDGetValue(gSASc, lngSout, "PETROL_CONTROL_DOC_NO")
   aString(CONST_DOC_DATE) = SASDGetValue(gSASc, lngSout, "DOC_DATE")
   aString(CONST_PETROL_REQ_DOC_NO) = SASDGetValue(gSASc, lngSout, "PETROL_REQ_DOC_NO")
   aString(CONST_DOH_NO) = SASDGetValue(gSASc, lngSout, "DOH_NO")
   
   aString(CONST_Doc_Status) = SASDGetValue(gSASc, lngSout, "DOC_STATUS")
   aString(CONST_UPDATE_STOCK_USER) = SASDGetValue(gSASc, lngSout, "UPDATE_STOCK_USER")
   aString(CONST_UPDATE_STOCK_DATETIME) = SASDGetValue(gSASc, lngSout, "UPDATE_STOCK_DATETIME")
   
   aString(CONST_CREATE_USER) = SASDGetValue(gSASc, lngSout, "CREATE_USER")
   aString(CONST_CREATE_DATETIME) = SASDGetValue(gSASc, lngSout, "CREATE_DATETIME")
   aString(CONST_UPDATE_USER) = SASDGetValue(gSASc, lngSout, "UPDATE_USER")
   aString(CONST_UPDATE_DATETIME) = SASDGetValue(gSASc, lngSout, "UPDATE_DATETIME")
   
   For i = 0 To lngRecordCount - 1
   
      pData(CONST_PETROL_CONTROL_DOC_NO) = GetParam(aString(CONST_PETROL_CONTROL_DOC_NO), aStart(CONST_PETROL_CONTROL_DOC_NO), aEof(CONST_PETROL_CONTROL_DOC_NO))
      pData(CONST_DOC_DATE) = UserDateToThai(GetParam(aString(CONST_DOC_DATE), aStart(CONST_DOC_DATE), aEof(CONST_DOC_DATE)))
      pData(CONST_PETROL_REQ_DOC_NO) = GetParam(aString(CONST_PETROL_REQ_DOC_NO), aStart(CONST_PETROL_REQ_DOC_NO), aEof(CONST_PETROL_REQ_DOC_NO))
      pData(CONST_DOH_NO) = Format_Machine(GetParam(aString(CONST_DOH_NO), aStart(CONST_DOH_NO), aEof(CONST_DOH_NO)), True)
            
      pData(CONST_Doc_Status) = GetParam(aString(CONST_Doc_Status), aStart(CONST_Doc_Status), aEof(CONST_Doc_Status))
      If pData(CONST_Doc_Status) = gReqStatus.Close Then
         pData(CONST_Doc_Status) = "ปิด"
      Else
         pData(CONST_Doc_Status) = "ยังไม่ปิด"
      End If
      pData(CONST_UPDATE_STOCK_USER) = GetParam(aString(CONST_UPDATE_STOCK_USER), aStart(CONST_UPDATE_STOCK_USER), aEof(CONST_UPDATE_STOCK_USER))
      pData(CONST_UPDATE_STOCK_DATETIME) = UserDateToThai(GetParam(aString(CONST_UPDATE_STOCK_DATETIME), aStart(CONST_UPDATE_STOCK_DATETIME), aEof(CONST_UPDATE_STOCK_DATETIME)))
      
      pData(CONST_CREATE_USER) = GetParam(aString(CONST_CREATE_USER), aStart(CONST_CREATE_USER), aEof(CONST_CREATE_USER))
      pData(CONST_CREATE_DATETIME) = UserDateToThai(GetParam(aString(CONST_CREATE_DATETIME), aStart(CONST_CREATE_DATETIME), aEof(CONST_CREATE_DATETIME)))
      pData(CONST_UPDATE_USER) = GetParam(aString(CONST_UPDATE_USER), aStart(CONST_UPDATE_USER), aEof(CONST_UPDATE_USER))
      pData(CONST_UPDATE_DATETIME) = UserDateToThai(GetParam(aString(CONST_UPDATE_DATETIME), aStart(CONST_UPDATE_DATETIME), aEof(CONST_UPDATE_DATETIME)))
             
      If Not mCArray.Add(pData) Then
         GoTo BEFORE_EXIT
      End If
      
   Next i
   
   mCGridEx.Rebind
   
   SearchPetrolRequest = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "SearchPetrolRequest")
   err.Raise gErrhandler.LastErrNo, "SearchPetrolRequest", gErrhandler.LastErrMsg
End Function

Private Function VAlidateData() As Boolean
On Error GoTo ErrHandle

   Dim sRetDohID As String

   VAlidateData = False
   
   If Len(Trim$(txtDocNo.Text)) = 0 And _
      (mskMachineNo.Text = gConstMachineFormat8 Or mskMachineNo.Text = gConstMachineFormat9) And _
      mskDate(0) = gConstMskDate And mskDate(1) = gConstMskDate _
   Then
      MsgBox GetMsg(Require_Condition), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtDocNo.Enabled Then
         txtDocNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
'   If Not Validate_MskMachine(mskMachineNo, False, "หมายเลขเครื่องจักรกล") Then
'      Me.Enabled = True
'      If mskMachineNo.Enabled Then
'         mskMachineNo.SetFocus
'      End If
'      GoTo BEFORE_EXIT
'   End If

   If Not Validate_Condition_Machine(mskMachineNo.Text, False, lblMachineID.Caption, sRetDohID) Then
      Me.Enabled = True
      If mskMachineNo.Enabled Then mskMachineNo.SetFocus
      GoTo BEFORE_EXIT
   Else
      mskMachineNo.tag = sRetDohID
   End If
   
   If Not Validate_Date(mskDate(0).Text, False, , "จากวันที่", , False) Then
      Me.Enabled = True
      If mskDate(0).Enabled Then
         mskDate(0).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(1).Text, False, , "ถึงวันที่", , False) Then
      Me.Enabled = True
      If mskDate(0).Enabled Then
         mskDate(0).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not CheckDateFromTo(mskDate(0).Text, mskDate(1), "จากวันที่", "ถึงวันที่") Then
      Me.Enabled = True
      If mskDate(0).Enabled Then
         mskDate(0).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   VAlidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub grdData_DblClick()
On Error GoTo ErrHandle

   Call SelectPetrolRequest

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

   If KeyAscii <> 13 Then
      GoTo BEFORE_EXIT
   End If
   Call SelectPetrolRequest

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_Change(index As Integer)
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

Private Sub mskDate_GotFocus(index As Integer)
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskDate(index))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskMachineNo_Change()
On Error GoTo ErrHandle

   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskMachineNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskMachineNo_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskMachineNo)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskMachineNo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskMachineNo_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   Dim sRetDohID As String

   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode = vbKeyReturn Then
      If Not Validate_Condition_Machine(Trim$(mskMachineNo.Text), False, lblMachineID.Caption, sRetDohID) Then
         Me.Enabled = True
         If mskMachineNo.Enabled Then
            mskMachineNo.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      mskMachineNo.tag = sRetDohID
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskMachineNo_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function Validate_Condition_Machine(ByVal sDohNo As String, ByVal isRequire As Boolean, ByVal pCaption As String, retDohID As String) As Boolean
On Error GoTo ErrHandle
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   
   Validate_Condition_Machine = False
   
   If sDohNo = gConstMachineFormat8 Or sDohNo = gConstMachineFormat9 Then
      If isRequire Then
         MsgBox GetMsg(Missing_Data, pCaption), vbExclamation, MSG_TITLE_EXCLAMATION
      Else
         Validate_Condition_Machine = True
      End If
      GoTo BEFORE_EXIT
   End If
   
   
   If Not Validate_MskMachine(mskMachineNo, isRequire, pCaption) Then GoTo BEFORE_EXIT
   
   
   strServiceName = "E1_GetEquip"

   lngSin = gSASc.SASDAlloc

   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "DOH_NO", Format_Machine(sDohNo, False)) Then GoTo BEFORE_EXIT
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Get(gSASc, lngSout) Then GoTo BEFORE_EXIT
   
   retDohID = gSASc.SASDGetValue(lngSout, "DOH_ID")
   
   
   Validate_Condition_Machine = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Condition_Combo")
   err.Raise gErrhandler.LastErrNo, "Validate_Condition_Combo", gErrhandler.LastErrMsg
End Function

Private Sub optServiceCar_Click()
On Error GoTo ErrHandle

   Call ClearGrid
   cboServiceCar.Enabled = optServiceCar.value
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

Private Sub optServiceCenter_Click()
On Error GoTo ErrHandle

   Call ClearGrid
   cboServiceCar.Enabled = Not optServiceCenter.value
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

Public Property Get DocNo() As String
   DocNo = mDocNO
End Property

Public Property Get Selected() As String
   Selected = mSelect
End Property

Public Property Let PetrolControlID(id As String)
   mPetrolControlID = id
End Property


