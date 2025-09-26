VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS331s 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาใบสั่งการบริการหล่อลื่น"
   ClientHeight    =   4935
   ClientLeft      =   240
   ClientTop       =   3810
   ClientWidth     =   8280
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4935
   ScaleWidth      =   8280
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   300
      Left            =   7110
      TabIndex        =   15
      Top             =   4560
      Width           =   1100
   End
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   300
      Left            =   120
      TabIndex        =   14
      Top             =   4560
      Width           =   1100
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ค้นหา"
      Height          =   2115
      Left            =   120
      TabIndex        =   16
      Top             =   60
      Width           =   8055
      Begin VB.ComboBox cboServiceSelect 
         Height          =   315
         ItemData        =   "frmEMSS331s.frx":0000
         Left            =   1740
         List            =   "frmEMSS331s.frx":0002
         Style           =   2  'Dropdown List
         TabIndex        =   10
         Top             =   1710
         Width           =   1995
      End
      Begin VB.CommandButton cmdMachineID 
         Caption         =   "..."
         Height          =   300
         Left            =   3420
         TabIndex        =   9
         Top             =   1350
         Width           =   300
      End
      Begin MSMask.MaskEdBox mskOrgCode 
         Height          =   315
         Left            =   1740
         TabIndex        =   5
         Top             =   960
         Width           =   615
         _ExtentX        =   1085
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         PromptChar      =   "_"
      End
      Begin VB.CommandButton cmdTo 
         Caption         =   "..."
         Height          =   300
         Left            =   2400
         TabIndex        =   6
         TabStop         =   0   'False
         Top             =   960
         Width           =   300
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   1
         Left            =   5040
         Style           =   1  'Graphical
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   600
         Width           =   300
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   0
         Left            =   3060
         Style           =   1  'Graphical
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   600
         Width           =   300
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   6780
         TabIndex        =   12
         Top             =   600
         Width           =   1100
      End
      Begin VB.CommandButton cmdFind 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   6780
         TabIndex        =   11
         Top             =   240
         Width           =   1100
      End
      Begin EMS.SmartTextBox txtP608NO 
         Height          =   315
         Left            =   1740
         TabIndex        =   0
         Top             =   210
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
         TabIndex        =   1
         Top             =   600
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
         TabIndex        =   3
         Top             =   600
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Left            =   2760
         TabIndex        =   7
         TabStop         =   0   'False
         Top             =   960
         Width           =   4035
         _ExtentX        =   7117
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         Enabled         =   0   'False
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
      Begin MSMask.MaskEdBox mskMachineID 
         Height          =   300
         Left            =   1740
         TabIndex        =   8
         Top             =   1350
         Width           =   1635
         _ExtentX        =   2884
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   18
         Mask            =   "##-#####-####-##-#"
         PromptChar      =   "_"
      End
      Begin VB.Label lblTo 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ถึงหน่วยบริการ"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   360
         TabIndex        =   22
         Top             =   1770
         Width           =   1335
      End
      Begin VB.Label lblMachineID 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเลขเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   135
         TabIndex        =   21
         Top             =   1350
         Width           =   1560
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         Height          =   255
         Index           =   1
         Left            =   3420
         TabIndex        =   20
         Top             =   600
         Width           =   255
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "จากวันที่"
         Height          =   255
         Index           =   0
         Left            =   480
         TabIndex        =   19
         Top             =   600
         Width           =   1215
      End
      Begin VB.Label lblOrg 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ศูนย์เครื่องจักรกลผู้เช่า"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   75
         TabIndex        =   18
         Top             =   960
         Width           =   1620
      End
      Begin VB.Label lblP608ID 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่ พ.6-08"
         Height          =   255
         Left            =   720
         TabIndex        =   17
         Top             =   210
         Width           =   975
      End
   End
   Begin GridEX20.GridEX grdData 
      Height          =   2295
      Left            =   120
      TabIndex        =   13
      Top             =   2190
      Width           =   8085
      _ExtentX        =   14261
      _ExtentY        =   4048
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
      Column(1)       =   "frmEMSS331s.frx":0004
      Column(2)       =   "frmEMSS331s.frx":0150
      Column(3)       =   "frmEMSS331s.frx":026C
      Column(4)       =   "frmEMSS331s.frx":03A4
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS331s.frx":04D0
      FormatStyle(2)  =   "frmEMSS331s.frx":062C
      FormatStyle(3)  =   "frmEMSS331s.frx":06DC
      FormatStyle(4)  =   "frmEMSS331s.frx":0790
      FormatStyle(5)  =   "frmEMSS331s.frx":0868
      FormatStyle(6)  =   "frmEMSS331s.frx":0920
      ImageCount      =   0
      PrinterProperties=   "frmEMSS331s.frx":0A00
   End
End
Attribute VB_Name = "frmEMSS331s"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const CONST_COL_COUNT = 7
Private Const CONST_DOC_NO = 0
Private Const CONST_DOC_DATE = 1
Private Const CONST_SERVICE_TYPE_DESC = 2
Private Const CONST_DOH_NO_CAR = 3
Private Const CONST_SERVICE_ORDER_ID = 4
Private Const CONST_SERVICE_TYPE = 5
Private Const CONST_DOH_ID_CAR = 6

Private mMP As String
Private mSelect As Boolean
Private mClickData As Boolean

Private mSerivceOrderID As String
Private mDocNO As String

Private mOrgID As String
Private mSpId As String
Private mOrgCode As String
Private mOrgSubCode As String
Private mOrgName As String
Private mDohId As String

Private mCGridEx As CGridEX
Private mCArray As CgrdArray

Private Const TITLE_NAME As String = "ค้นหาใบสั่งการบริการหล่อลื่น"
Private Const MODULE_NAME As String = "frmEMSS331s"
Private mLock As clsLockUI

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
   
   cmdSelect.enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Sub cboServiceSelect_Click()
   Call ClearGrid
End Sub

Private Sub cmdClear_Click()
On Error GoTo ErrHandle

   txtP608NO.Text = ""
   'mskOrgCode.Text =  gConstOrgAddressFormat
   'txtOrgName.Text = ""
   mskOrgCode.Text = gUser.Org_Code & "-" & gUser.Org_SubCode
   txtOrgName.Text = gUser.ORG_NAME
   mOrgID = gUser.ORG_ID
   mskDate(0).Text = "__/__/____"
   mskDate(1).Text = "__/__/____"
   If gCurrBudgetEquipType = gBudgetEquipType.Gov_Code Then
      mskMachineID.Text = gConstMachineFormat8
   Else
      mskMachineID.Text = gConstMachineFormat9
   End If
   cboServiceSelect.listindex = -1
   Call ClearGrid
   cmdSelect.enabled = False
   
   Me.enabled = True
   If grdData.enabled Then
      txtP608NO.SetFocus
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

Private Sub cmdFind_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not ValidateData Then
      GoTo BEFORE_EXIT
   End If
   
   If Len(txtOrgName.Text) = 0 Then
      If Not GetOrg Then
         GoTo BEFORE_EXIT
      End If
   End If

   If Not SearchServiceOrder Then
      GoTo BEFORE_EXIT
   End If
   
   If mCArray.ItemCount > 0 Then
      cmdSelect.enabled = True
   Else
      cmdSelect.enabled = False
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

   Dim sRetDohID As String

   ValidateData = False
   
   If Not Validate_Date(mskDate(0).Text, False, , "จากวันที่", , False) Then
      Me.enabled = True
       
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(1).Text, False, , "ถึงวันที่", , False) Then
      Me.enabled = True
      If mskDate(0).enabled Then
         mskDate(0).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not CheckDateFromTo(mskDate(0).Text, mskDate(1), "จากวันที่", "ถึงวันที่") Then
      Me.enabled = True
      If mskDate(0).enabled Then
         mskDate(0).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateOrgCode Then
      Me.enabled = True
      If mskOrgCode.enabled Then
        GoTo BEFORE_EXIT
      End If
   End If
   
'   If Not Validate_MskMachine(mskMachineID, False, "หมายเลขเครื่องจักรกล") Then
'      Me.Enabled = True
'      If mskMachineID.Enabled Then
'         mskMachineID.SetFocus
'      End If
'      GoTo BEFORE_EXIT
'   End If

   If Not Validate_Condition_Machine(mskMachineID.Text, False, lblMachineID.Caption, sRetDohID) Then
      Me.enabled = True
      If mskMachineID.enabled Then mskMachineID.SetFocus
      GoTo BEFORE_EXIT
   Else
      mskMachineID.tag = sRetDohID
   End If

   ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function SearchServiceOrder() As Boolean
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
   Dim strDohNo As String
   Dim strServiceType As String

   Dim cls As clsPipeData

   SearchServiceOrder = False
   
   strServiceName = "E3_SrhServiceOrder"
   
   mCArray.Clear
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", mOrgID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "DOC_NO", ReplaceStarWithPercent(Trim$(txtP608NO.Text), strLike)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "DOC_NO_LIKE", strLike) Then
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
   
   If mskMachineID.Text <> gConstMachineFormat8 And mskMachineID.Text <> gConstMachineFormat9 Then
      strDohNo = Format_Machine(mskMachineID.Text, False)
   Else
      strDohNo = ""
   End If
   If Not SASDAddVar(gSASc, lngSin, "DOH_NO", strDohNo) Then
      GoTo BEFORE_EXIT
   End If
   
   If cboServiceSelect.listindex = 0 Then
      strServiceType = ""
   Else
      Call GetServiceTypeDesc(cboServiceSelect.listindex, strServiceType)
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
   Set cls = New clsPipeData
   
   With cls
      
      If Not cls.init(gSASc, ColumnPipe, lngRecordCount, CONST_COL_COUNT, lngSout) Then
         GoTo BEFORE_EXIT
      End If
      
      Call .SetValue(CONST_DOC_NO, "DOC_NO")
      Call .SetValue(CONST_DOC_DATE, "DOC_DATE")
      Call .SetValue(CONST_SERVICE_TYPE_DESC, "SERVICE_TYPE_DESC")
      Call .SetValue(CONST_DOH_NO_CAR, "DOH_NO_CAR")
      Call .SetValue(CONST_SERVICE_ORDER_ID, "SERVICE_ORDER_ID")
      Call .SetValue(CONST_SERVICE_TYPE, "SERVICE_TYPE")
      Call .SetValue(CONST_DOH_ID_CAR, "DOH_ID_CAR")
   
      For i = 1 To lngRecordCount
      
         lngRow = i - 1
           
         pData(CONST_DOC_NO) = .GetValue(CONST_DOC_NO)
         pData(CONST_DOC_DATE) = UserDateToThai(.GetValue(CONST_DOC_DATE), True)
         pData(CONST_SERVICE_TYPE_DESC) = .GetValue(CONST_SERVICE_TYPE_DESC)
         
         strDohNo = .GetValue(CONST_DOH_NO_CAR)
      If Len(strDohNo) > 0 Then
         'pData(CONST_DOH_NO_CAR) = Format_Machine(strDohNo, True)
         If Len(strDohNo) = gBudgetEquipType.Gov_DOH_NO_Lenght Then
            pData(CONST_DOH_NO_CAR) = FormatMask(strDohNo, gConstMachineMask8)
         Else
            pData(CONST_DOH_NO_CAR) = FormatMask(strDohNo, gConstMachineMask9)
         End If
      Else
         pData(CONST_DOH_NO_CAR) = ""
      End If
     
         
         pData(CONST_SERVICE_ORDER_ID) = .GetValue(CONST_SERVICE_ORDER_ID)
         pData(CONST_SERVICE_TYPE) = .GetValue(CONST_SERVICE_TYPE)
         pData(CONST_DOH_ID_CAR) = .GetValue(CONST_DOH_ID_CAR)
         
         If Not mCArray.Add(pData) Then
            GoTo BEFORE_EXIT
         End If
         
      Next i
   
   End With

   mCGridEx.Rebind
   grdData.ColumnAutoResize = True
   
   SearchServiceOrder = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "SearchServiceOrder")
   err.Raise gErrhandler.LastErrNo, "SearchServiceOrder", gErrhandler.LastErrMsg
End Function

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
         mskMachineID.Text = frmEMSS_301.gDOH_NO
         mDohId = frmEMSS_301.gDOH_ID
      End If
      
   Unload frmEMSS_301

   If mskMachineID.enabled Then
      mskMachineID.SetFocus
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectDOH")
   err.Raise gErrhandler.LastErrNo, "SelectDOH", gErrhandler.LastErrMsg
End Sub

Private Sub cmdSelect_Click()
On Error GoTo ErrHandle

   Call SelectDocNo

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSelect_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SelectDocNo()
On Error GoTo ErrHandle
   
   If mCArray.ItemCount = 0 Then
      GoTo BEFORE_EXIT
   End If
   
   mSelect = True
   mSerivceOrderID = mCArray.Data(grdData.RowIndex(grdData.row), CONST_SERVICE_ORDER_ID)
   mDocNO = mCArray.Data(grdData.RowIndex(grdData.row), CONST_DOC_NO)
   Me.Hide
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectDocNo")
   err.Raise gErrhandler.LastErrNo, "SelectDocNo", gErrhandler.LastErrMsg
End Sub

Private Sub cmdTo_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call SelectOrg

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdTo_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SelectOrg()
On Error GoTo ErrHandle

   Dim Frm As frmEMSS815
   Set Frm = New frmEMSS815
   
   Frm.gAMPHUR_LEVEL = "N" 'ไม่แสดงหมวด
   Frm.gSCREEN_ID = "frmEMSS815"
   Frm.gTITLE_NAME = "ค้นหาหน่วยงาน"
   Frm.gService_Type = gUser.Org_Level
   Frm.show vbModal
   If Not Frm.SelectCancel Then
      mOrgID = Frm.gORG_ID
      mOrgCode = Frm.gORG_CODE
      mOrgSubCode = Frm.gORG_SUBCODE
      mOrgName = Frm.gOrg_Name
      mskOrgCode.Text = mOrgCode & "-" & mOrgSubCode
      txtOrgName.Text = mOrgName
   End If
   Unload Frm
   
   Me.enabled = True
   If mskOrgCode.enabled Then
      mskOrgCode.SetFocus
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectOrg")
   err.Raise gErrhandler.LastErrNo, "SelectOrg", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle

   Dim i As Long

   Set mLock = New clsLockUI
   Call mLock.init(Me)
   
   mMP = Screen.MousePointer
   Call InitForm_Style(Me)
   Call CenterForm(Me)
   Call InitGrid
   
   Call InitMaskMachine(mskMachineID)
   
   cboServiceSelect.Clear
   cboServiceSelect.AddItem ""
   For i = 1 To SEVICE_TYPE_COUNT
      cboServiceSelect.AddItem GetServiceTypeDesc(i)
   Next i

   Me.Caption = TITLE_NAME & " [" & SCREENNO(MODULE_NAME) & "]"

   cmdDate(0).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(1).Picture = LoadResPicture("CALENDAR", 0)
   mskOrgCode.Mask = gConstOrgAddressMask
   cmdSelect.enabled = False
   
   mskOrgCode.Text = gUser.Org_Code & "-" & gUser.Org_SubCode
   txtOrgName.Text = gUser.ORG_NAME
   mOrgID = gUser.ORG_ID
    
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

Private Sub InitGrid()
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ พ.6-08", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เครื่องจักรกลให้บริการ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขรถบริการ", 3, jgexAlignCenter)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ID", 3, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "SERVICE_TYPE", 3, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "CAR_ID", 3, jgexAlignCenter, jgexNoButton, , False)
   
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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Screen.MousePointer = mMP
   Set frmEMSS331s = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateOrgCode() As Boolean
On Error GoTo ErrHandle

   Dim strOrg As String

   ValidateOrgCode = False
   
   If mskOrgCode.Text = gConstOrgAddressFormat Then
      MsgBox GetMsg(Missing_Data, "หน่วยงานผู้เช่า"), vbExclamation, MSG_TITLE_EXCLAMATION
      If mskOrgCode.enabled Then
         mskOrgCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   strOrg = ReplaceMask(mskOrgCode.Text)
   If Len(strOrg) <> 3 And Len(strOrg) <> 5 Then
      MsgBox GetMsg(Invalid_Data, "หน่วยงาน"), vbExclamation, MSG_TITLE_EXCLAMATION
      If mskOrgCode.enabled Then
         mskOrgCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   ValidateOrgCode = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateOrgCode")
   err.Raise gErrhandler.LastErrNo, "ValidateOrgCode", gErrhandler.LastErrMsg
End Function

Private Function GetOrg() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim sData As String
   Dim strData As String
   Dim mServiceName As String
   Dim strOrgCode As String
   Dim strOrgSubCode As String
   Dim strTemp As String

   GetOrg = False

   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
   
   strTemp = ReplaceMask(mskOrgCode.Text)
   strOrgCode = Left$(strTemp, 3)
   If Len(strTemp) = 5 Then
      strOrgSubCode = Right$(strTemp, 2)
   Else
      strOrgSubCode = "00"
      mskOrgCode.Text = strOrgCode & "-" & strOrgSubCode
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "ORG_CODE", strOrgCode) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "ORG_SUBCODE", strOrgSubCode) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "ORG_INT_TYPE", "I") Then
      GoTo BEFORE_EXIT
   End If
   
   mServiceName = "E1_GetOrg"
   If Not CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Get(gSASc, rcode, , , , "หน่วยงาน") Then
      GoTo BEFORE_EXIT
   End If
   
   strData = SASDGetValue(gSASc, rcode, "ORG_NAME")
   mOrgID = SASDGetValue(gSASc, rcode, "ORG_ID")
   txtOrgName.Text = strData
   
   GetOrg = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetOrg")
   err.Raise gErrhandler.LastErrNo, "GetOrg", gErrhandler.LastErrMsg
End Function

Private Sub grdData_DblClick()
On Error GoTo ErrHandle

   If Not mClickData Then
      GoTo BEFORE_EXIT
   End If

   Call SelectDocNo

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle

   If KeyCode = 13 Then
      Call SelectDocNo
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

Private Sub grdData_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrHandle

   mClickData = False
   
   If Not grdData.HitTest(X, Y) = jgexHTCell Then
      GoTo BEFORE_EXIT
   End If
   
   mClickData = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_MouseDown")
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

Private Sub mskMachineID_Change()
   Call ClearGrid
End Sub

Private Sub mskMachineID_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightMaskEdBox(mskMachineID)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskMachineID_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskMachineID_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   Dim sRetDohID As String

   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode = vbKeyReturn Then
      If Not Validate_Condition_Machine(Trim$(mskMachineID.Text), False, lblMachineID.Caption, sRetDohID) Then
         Me.enabled = True
         If mskMachineID.enabled Then
            mskMachineID.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      mskMachineID.tag = sRetDohID
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskMachineID_KeyDown")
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
   
   
   If Not Validate_MskMachine(mskMachineID, isRequire, pCaption) Then GoTo BEFORE_EXIT
   
   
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

Private Sub mskOrgCode_Change()
On Error GoTo ErrHandle

   txtOrgName.Text = ""
   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskOrgCode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii = vbKeyReturn Then
      If Not ValidateOrgCode Then
         GoTo BEFORE_EXIT
      End If
      If Not GetOrg Then
         GoTo BEFORE_EXIT
      End If
      If Not GetOrg Then
         GoTo BEFORE_EXIT
      End If
      
      Me.enabled = True
      If mskOrgCode.enabled Then
         Call SetHighLightMaskEdBox(mskOrgCode)
      End If
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtP608NO_Change()
On Error GoTo ErrHandle

   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtP608NO_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtP608NO_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtP608NO)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtP608NO_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Public Property Get ServiceOrderID() As String
   ServiceOrderID = mSerivceOrderID
End Property

Public Property Get Selected() As Boolean
   Selected = mSelect
End Property

Public Property Get DocNo() As String
   DocNo = mDocNO
End Property

Public Property Get OrgID() As String
   OrgID = mOrgID
End Property
