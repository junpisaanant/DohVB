VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMask32.ocx"
Begin VB.Form frmEMSS392 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7095
   ClientLeft      =   630
   ClientTop       =   1485
   ClientWidth     =   11655
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7095
   ScaleWidth      =   11655
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   360
      Left            =   10320
      TabIndex        =   14
      Top             =   6630
      Width           =   1215
   End
   Begin VB.CommandButton cmdView 
      Caption         =   "ดูรายละเอียด"
      Enabled         =   0   'False
      Height          =   360
      Left            =   120
      TabIndex        =   12
      Top             =   6600
      Width           =   1215
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการสืบค้น"
      Height          =   1455
      Left            =   60
      TabIndex        =   16
      Top             =   0
      Width           =   11535
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   9960
         TabIndex        =   11
         Top             =   600
         Width           =   1215
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   9960
         TabIndex        =   10
         Top             =   240
         Width           =   1215
      End
      Begin VB.Frame fraCondition 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "Frame2"
         Height          =   1095
         Left            =   180
         TabIndex        =   17
         Top             =   240
         Width           =   8895
         Begin VB.CheckBox chkFlagForTrans 
            BackColor       =   &H00FFFFFF&
            Caption         =   "แสดงประวัติก่อนโอนเข้างานเงินทุน"
            Height          =   315
            Left            =   5970
            TabIndex        =   9
            Top             =   780
            Width           =   3435
         End
         Begin VB.ComboBox cboFlagForJob 
            Height          =   315
            ItemData        =   "frmEMSS392.frx":0000
            Left            =   1860
            List            =   "frmEMSS392.frx":0002
            Style           =   2  'Dropdown List
            TabIndex        =   3
            Top             =   390
            Width           =   3255
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   1
            Left            =   5100
            Style           =   1  'Graphical
            TabIndex        =   8
            Top             =   780
            Width           =   300
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   0
            Left            =   3120
            Style           =   1  'Graphical
            TabIndex        =   6
            Top             =   780
            Width           =   300
         End
         Begin VB.CommandButton cmdMachineCode 
            Caption         =   "..."
            Height          =   300
            Left            =   3540
            TabIndex        =   1
            TabStop         =   0   'False
            Top             =   0
            Width           =   300
         End
         Begin MSMask.MaskEdBox mskMachineCode 
            Height          =   300
            Left            =   1860
            TabIndex        =   0
            Top             =   0
            Width           =   1635
            _ExtentX        =   2884
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   0
            Left            =   1860
            TabIndex        =   5
            Top             =   780
            Width           =   1215
            _ExtentX        =   2143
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
            Left            =   3840
            TabIndex        =   7
            Top             =   780
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtMakeName_ModelName 
            Height          =   315
            Left            =   6000
            TabIndex        =   4
            TabStop         =   0   'False
            Top             =   390
            Width           =   2715
            _ExtentX        =   4789
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   0
            MaxLength       =   100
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
         Begin EMS.SmartTextBox txtOrg 
            Height          =   315
            Left            =   6000
            TabIndex        =   2
            TabStop         =   0   'False
            Top             =   0
            Width           =   2715
            _ExtentX        =   4789
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   0
            MaxLength       =   100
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
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "สังกัด"
            Height          =   255
            Left            =   5280
            TabIndex        =   23
            Top             =   0
            Width           =   615
         End
         Begin VB.Label Label18 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ยี่ห้อ-รุ่น"
            Height          =   255
            Left            =   5130
            TabIndex        =   22
            Top             =   390
            Width           =   795
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "หล่อลื่น/ซ่อม"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   840
            TabIndex        =   21
            Top             =   390
            Width           =   975
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            Height          =   255
            Index           =   1
            Left            =   3540
            TabIndex        =   20
            Top             =   780
            Width           =   255
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            Height          =   255
            Index           =   0
            Left            =   480
            TabIndex        =   19
            Top             =   780
            Width           =   1335
         End
         Begin VB.Label lblOilID 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเลขเครื่องจักรกล"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   240
            TabIndex        =   18
            Top             =   0
            Width           =   1575
         End
      End
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4995
      Left            =   120
      TabIndex        =   15
      Top             =   1500
      Width           =   11415
      _ExtentX        =   20135
      _ExtentY        =   8811
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      MethodHoldFields=   -1  'True
      ForeColorInfoText=   255
      BackColorInfoText=   15649962
      GroupByBoxInfoText=   "ลากหัวคอลัมน์มาวางที่นี่ เพื่อจัดแสดงข้อมูลเป็นกลุ่ม"
      GroupByBoxVisible=   0   'False
      BackColorGBBox  =   15649962
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   12
      Column(1)       =   "frmEMSS392.frx":0004
      Column(2)       =   "frmEMSS392.frx":0148
      Column(3)       =   "frmEMSS392.frx":0254
      Column(4)       =   "frmEMSS392.frx":0384
      Column(5)       =   "frmEMSS392.frx":04C0
      Column(6)       =   "frmEMSS392.frx":05EC
      Column(7)       =   "frmEMSS392.frx":0744
      Column(8)       =   "frmEMSS392.frx":08B4
      Column(9)       =   "frmEMSS392.frx":0A08
      Column(10)      =   "frmEMSS392.frx":0B58
      Column(11)      =   "frmEMSS392.frx":0C54
      Column(12)      =   "frmEMSS392.frx":0D80
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS392.frx":0EE0
      FormatStyle(2)  =   "frmEMSS392.frx":0FC0
      FormatStyle(3)  =   "frmEMSS392.frx":111C
      FormatStyle(4)  =   "frmEMSS392.frx":11CC
      FormatStyle(5)  =   "frmEMSS392.frx":1280
      FormatStyle(6)  =   "frmEMSS392.frx":1358
      ImageCount      =   0
      PrinterProperties=   "frmEMSS392.frx":1410
   End
   Begin EMS.uEMSPrintSearch ctlPrintFile 
      Height          =   495
      Left            =   1350
      TabIndex        =   13
      Top             =   6550
      Width           =   7995
      _ExtentX        =   14102
      _ExtentY        =   873
   End
End
Attribute VB_Name = "frmEMSS392"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

Private Const CONST_COL_COUNT = 14

Private Const CONST_CLOSE_DATE = 0
Private Const CONST_FLAG_FOR_JOB = 1
Private Const CONST_DOC_NO = 2
Private Const CONST_DOC_DATE = 3
Private Const CONST_METER_DEFINE = 4
Private Const CONST_METER_ACTUAL = 5
Private Const CONST_SUM_PETROL = 6
Private Const CONST_SUM_PART = 7
Private Const CONST_SUM_LABOUR = 8
Private Const CONST_SUM_PRIVATE = 9
Private Const CONST_SERVICE_CODE = 10
Private Const CONST_OPERATE_NAME = 11

Private Const CONST_DOC_ID = 12
Private Const CONST_FLAG_FOR_JOB_FLAG = 13

Private mCArray As CGrdArray
Private mCGridEx As CGridEX

Private mDohId As String
Private maFlagForJob() As String

Private mDohNo As String
Private mOrg As String
Private mMakeModelName As String
Private mFlagForJobDesc As String
Private mDateFrom As String
Private mDateTo As String

Private mScreenNo As String
Private Const MODULE_NAME = "frmEMSS392"
Private Const TITLE_NAME = "การสืบค้นประวัติการซ่อม"
Private mLock As clsLockUI

Private Sub cboFlagForJob_Click()
On Error GoTo ErrHandle

   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboFlagForJob_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkFlagForTrans_Click()
On Error GoTo ErrHandle

   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkFlagForTrans_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClear_Click()
On Error GoTo ErrHandle

   Call ClearMsk_DOH_Code(mskMachineCode)
   If cboFlagForJob.ListCount > 0 Then
      cboFlagForJob.listindex = 0
   End If
   mskDate(0).Text = gConstMskDate
   mskDate(1).Text = gConstMskDate
   
   Call ClearGrid
   ctlPrintFile.ClearField
   cmdView.Enabled = False
   
   Me.Enabled = True
   If mskMachineCode.Enabled Then
      mskMachineCode.SetFocus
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
   ctlPrintFile.ClearField
   cmdView.Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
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

Private Sub cmdMachineCode_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not SelectDOH Then
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdMachineCode_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function SelectDOH() As Boolean
On Error GoTo ErrHandle

   Dim strNo As String
   Dim blnSelect As Boolean
   Dim strID As String
   
   SelectDOH = False
   
   frmEMSS_301.gFromSrh = True
   frmEMSS_301.SearchEqStatus = "Y"
   frmEMSS_301.show vbModal
   
      blnSelect = frmEMSS_301.gConfirm
      strNo = frmEMSS_301.gDOH_NO
      strID = frmEMSS_301.gDOH_ID
   
   Unload frmEMSS_301
   
   If Not blnSelect Then
      GoTo BEFORE_EXIT
   End If
   
   mskMachineCode.Text = strNo
   mDohId = strID

   If Not GetEquipRepairHistory Then
      GoTo BEFORE_EXIT
   End If
   
   SelectDOH = True

BEFORE_EXIT:

   Me.Enabled = True
   If mskMachineCode.Enabled Then
      mskMachineCode.SetFocus
   End If
   
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectDOH")
   err.Raise gErrhandler.LastErrNo, "SelectDOH", gErrhandler.LastErrMsg
End Function

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim errcode As Long
   Dim mClsReport As clsReport
   Dim strModelType As String
   Dim strOrg As String
   
   Set mClsReport = New clsRptEMSF392
 
'#############  Load Form Preview ################
   Load frmPreview
   Set mClsReport.CGridArray = mCArray
   Set mClsReport.VSPrinter = frmPreview.mSVSP

   Call mClsReport.AddParam(mDohNo, "DOH_NO")
   Call mClsReport.AddParam(mOrg, "ORG")
   Call mClsReport.AddParam(mMakeModelName, "MAKE_MODEL_NAME")
   Call mClsReport.AddParam(mFlagForJobDesc, "FLAG_FOR_JOB_DESC")
   Call mClsReport.AddParam(mDateFrom, "DATE_FORM")
   Call mClsReport.AddParam(mDateTo, "DATE_TO")
      
'############# Preview Report ################
   If Not mClsReport.Previews(errcode) Then GoTo BEFORE_EXIT
'############# Show Report ################

   Call Openform_Child(frmPreview, , True)
   

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrint_Click")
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

   If Not ValidateData Then
      GoTo BEFORE_EXIT
   End If

   If Not SearchRepairHistory Then
      GoTo BEFORE_EXIT
   End If
   
   ctlPrintFile.Enabled = True
   
   If mCArray.ItemCount = 0 Then
      cmdView.Enabled = False
   Else
      cmdView.Enabled = True
   End If
   
   Call FillData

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

Private Function SearchRepairHistory() As Boolean
On Error GoTo ErrHandle

   Dim i As Long
   Dim j As Long
   Dim lngRecordCount As Long
   Dim lngRow As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim strServiceOption As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   Dim pData() As String
   Dim aStart() As Long
   Dim aString() As String
   Dim aEof() As Boolean
   Dim strLike As String
   
   Dim strDate0 As String
   Dim strDate1 As String

   SearchRepairHistory = False

   strServiceName = "E3_SrhRepairHistory"

   mCArray.Clear
   mCGridEx.Rebind

   lngSin = gSASc.SASDAlloc

   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "DOH_ID", mDohId) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, lngSin, "FLAG_FOR_JOB", maFlagForJob(cboFlagForJob.listindex)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "FLAG_FOR_TRANS", IIf(chkFlagForTrans.value = 1, "Y", "N")) Then
      GoTo BEFORE_EXIT
   End If
   If mskDate(0).Text <> gConstMskDate Then
      strDate0 = DateDMY2YMD(mskDate(0).Text)
   Else
      strDate0 = ""
   End If
   If Not SASDAddVar(gSASc, lngSin, "DATE_FROM", strDate0) Then
      GoTo BEFORE_EXIT
   End If
   If mskDate(1).Text <> gConstMskDate Then
      strDate1 = DateDMY2YMD(mskDate(1).Text)
   Else
      If strDate0 <> gConstMskDate Then
         strDate1 = strDate0
      Else
         strDate1 = ""
      End If
   End If
   If Not SASDAddVar(gSASc, lngSin, "DATE_TO", strDate1) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_List(gSASc, lngSout, lngRetCode, strRetMsg, True) Then
      GoTo BEFORE_EXIT
   End If
   
   If lngRetCode > 0 Then GoTo BEFORE_EXIT

   lngRecordCount = val(gSASc.SASDGetValue(lngSout, "ROW_COUNT"))
   ReDim pData(CONST_COL_COUNT - 1) As String
   ReDim aStart(CONST_COL_COUNT - 1) As Long
   ReDim aString(CONST_COL_COUNT - 1) As String
   ReDim aEof(CONST_COL_COUNT - 1) As Boolean

   For i = 0 To CONST_COL_COUNT - 1
      aStart(i) = 1
   Next i

   aString(CONST_CLOSE_DATE) = SASDGetValue(gSASc, lngSout, "CLOSE_DATE")
   aString(CONST_FLAG_FOR_JOB_FLAG) = SASDGetValue(gSASc, lngSout, "FLAG_FOR_JOB")
   aString(CONST_DOC_NO) = SASDGetValue(gSASc, lngSout, "DOC_NO")
   aString(CONST_METER_DEFINE) = SASDGetValue(gSASc, lngSout, "METER_DEFINE")
   aString(CONST_METER_ACTUAL) = SASDGetValue(gSASc, lngSout, "METER_ACTUAL")
   aString(CONST_SUM_PETROL) = SASDGetValue(gSASc, lngSout, "SUM_PETROL")
   aString(CONST_SUM_PART) = SASDGetValue(gSASc, lngSout, "SUM_PART")
   aString(CONST_SUM_LABOUR) = SASDGetValue(gSASc, lngSout, "SUM_LABOUR")
   aString(CONST_SUM_PRIVATE) = SASDGetValue(gSASc, lngSout, "SUM_PRIVATE")
   aString(CONST_SERVICE_CODE) = SASDGetValue(gSASc, lngSout, "SERVICE_CODE")
   aString(CONST_OPERATE_NAME) = SASDGetValue(gSASc, lngSout, "OPERATE_NAME")
   aString(CONST_DOC_ID) = SASDGetValue(gSASc, lngSout, "DOC_ID")
   aString(CONST_DOC_DATE) = SASDGetValue(gSASc, lngSout, "DOC_DATE")

   For i = 0 To lngRecordCount - 1

      pData(CONST_CLOSE_DATE) = UserDateToThai(GetParam(aString(CONST_CLOSE_DATE), aStart(CONST_CLOSE_DATE), aEof(CONST_CLOSE_DATE)), True)
      pData(CONST_FLAG_FOR_JOB_FLAG) = GetParam(aString(CONST_FLAG_FOR_JOB_FLAG), aStart(CONST_FLAG_FOR_JOB_FLAG), aEof(CONST_FLAG_FOR_JOB_FLAG))
      pData(CONST_FLAG_FOR_JOB) = GetFlagForJobDesc(pData(CONST_FLAG_FOR_JOB_FLAG))
      pData(CONST_DOC_NO) = GetParam(aString(CONST_DOC_NO), aStart(CONST_DOC_NO), aEof(CONST_DOC_NO))
      pData(CONST_METER_DEFINE) = GetParam(aString(CONST_METER_DEFINE), aStart(CONST_METER_DEFINE), aEof(CONST_METER_DEFINE))
      pData(CONST_METER_ACTUAL) = GetParam(aString(CONST_METER_ACTUAL), aStart(CONST_METER_ACTUAL), aEof(CONST_METER_ACTUAL))
      pData(CONST_SUM_PETROL) = GetParam(aString(CONST_SUM_PETROL), aStart(CONST_SUM_PETROL), aEof(CONST_SUM_PETROL))
      pData(CONST_SUM_PART) = GetParam(aString(CONST_SUM_PART), aStart(CONST_SUM_PART), aEof(CONST_SUM_PART))
      pData(CONST_SUM_LABOUR) = GetParam(aString(CONST_SUM_LABOUR), aStart(CONST_SUM_LABOUR), aEof(CONST_SUM_LABOUR))
      pData(CONST_SUM_PRIVATE) = GetParam(aString(CONST_SUM_PRIVATE), aStart(CONST_SUM_PRIVATE), aEof(CONST_SUM_PRIVATE))
      pData(CONST_SERVICE_CODE) = GetParam(aString(CONST_SERVICE_CODE), aStart(CONST_SERVICE_CODE), aEof(CONST_SERVICE_CODE))
      pData(CONST_OPERATE_NAME) = GetParam(aString(CONST_OPERATE_NAME), aStart(CONST_OPERATE_NAME), aEof(CONST_OPERATE_NAME))
      pData(CONST_DOC_ID) = GetParam(aString(CONST_DOC_ID), aStart(CONST_DOC_ID), aEof(CONST_DOC_ID))
      pData(CONST_DOC_DATE) = GetParam(aString(CONST_DOC_DATE), aStart(CONST_DOC_DATE), aEof(CONST_DOC_DATE))
      
      If pData(CONST_DOC_DATE) <> "" Then
         pData(CONST_DOC_DATE) = ThaiDate(pData(CONST_DOC_DATE))
      End If
         pData(CONST_SUM_PETROL) = Format$(pData(CONST_SUM_PETROL), "#,###0.00")
         pData(CONST_SUM_PART) = Format$(pData(CONST_SUM_PART), "#,###0.00")
         pData(CONST_SUM_LABOUR) = Format$(pData(CONST_SUM_LABOUR), "#,###0.00")
         pData(CONST_SUM_PRIVATE) = Format$(pData(CONST_SUM_PRIVATE), "#,###0.00")
      
      If Not mCArray.Add(pData) Then
         GoTo BEFORE_EXIT
      End If

   Next i

   mDohNo = mskMachineCode.Text
   mOrg = txtORG.Text
   mMakeModelName = txtMakeName_ModelName.Text
   mFlagForJobDesc = cboFlagForJob.List(cboFlagForJob.listindex)
   mDateFrom = mskDate(0).Text
   mDateTo = mskDate(1).Text

   mCGridEx.Rebind

   SearchRepairHistory = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "SearchRepairHistory")
   err.Raise gErrhandler.LastErrNo, "SearchRepairHistory", gErrhandler.LastErrMsg
End Function

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False

   If Not Validate_MskMachine(mskMachineCode, True, "หมายเลขเครื่องจักรกล") Then
      Me.Enabled = True
      If mskMachineCode.Enabled Then
         mskMachineCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(txtMakeName_ModelName.Text) = 0 Then
      If Not GetEquipRepairHistory Then
         Me.Enabled = True
         If mskMachineCode.Enabled Then
            mskMachineCode.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not Validate_Date(mskDate(0).Text, False, , "วันที่เริ่มต้น", , False) Then
      Me.Enabled = True
      If mskDate(0).Enabled Then
         mskDate(0).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(1).Text, False, , "ถึงวันที่", , False) Then
      Me.Enabled = True
      If mskDate(1).Enabled Then
         mskDate(1).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not CheckDateFromTo(mskDate(0).Text, mskDate(1).Text, "วันที่จาก", "วันที่ถึง") Then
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
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub initGrid()
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridEx = New CGridEX
   Set mCArray = New CGrdArray

   Call Grid_Init_Default(grdData, False, True, False)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ปิดบริการ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หล่อลื่น/ซ่อม", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ พ.6-08/6-01", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่เอกสาร", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "กำหนดบริการ", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "มิเตอร์เข้าบริการ", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าน้ำมัน", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าอะไหล่", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าแรงงาน", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าจ้าง", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสบริการ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์" & vbCrLf & "เครื่องจักรกล" & vbCrLf & "ที่ให้บริการ", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "CONST_DOC_ID", 0, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "CONST_FLAG_FOR_JOB_FLAG", 0, jgexAlignCenter, jgexNoButton, , False)

   m_TotalWidth = 25

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   'grdData.ColumnAutoResize = True
   grdData.AllowEdit = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub cmdView_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call SelectDetail
     
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdView_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SelectDetail()
On Error GoTo ErrHandle

   Dim strFFJ As String

   If grdData.row <= 0 Then
   GoTo BEFORE_EXIT
   End If

   strFFJ = mCArray.DATA(grdData.RowIndex(grdData.row), CONST_FLAG_FOR_JOB_FLAG)
   If strFFJ = FLAG_FOR_JOB_EMERGENCY_FLAG Then
      GoTo BEFORE_EXIT
   End If

   frmEMSS392a.DohID = mDohId
   frmEMSS392a.DohNo = mDohNo
   frmEMSS392a.DocId = mCArray.DATA(grdData.RowIndex(grdData.row), CONST_DOC_ID)
   frmEMSS392a.DocNo = mCArray.DATA(grdData.RowIndex(grdData.row), CONST_DOC_NO)
   frmEMSS392a.FlagForJob = mCArray.DATA(grdData.RowIndex(grdData.row), CONST_FLAG_FOR_JOB_FLAG)
   Call Openform_Child(frmEMSS392a, , True)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectDetail")
   err.Raise gErrhandler.LastErrNo, "SelectDetail", gErrhandler.LastErrMsg
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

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

Private Sub SETUI()
On Error GoTo ErrHandle

   Call InitMaskMachine(mskMachineCode)
   Call InitCombo_FlagForJob(cboFlagForJob, maFlagForJob)
   If cboFlagForJob.ListCount > 0 Then
      cboFlagForJob.listindex = 0
   End If
   cmdDate(0).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(1).Picture = LoadResPicture("CALENDAR", 0)
   cmdView.Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetUI")
   err.Raise gErrhandler.LastErrNo, "SetUI", gErrhandler.LastErrMsg
End Sub

Private Sub ctlPrintFile_BeforePrint()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim separateChar As String
   Dim pCondition As String

   If mCArray.ItemCount = 0 Then
      mDohNo = mskMachineCode.Text
      mOrg = txtORG.Text
      mMakeModelName = txtMakeName_ModelName.Text
      mFlagForJobDesc = cboFlagForJob.List(cboFlagForJob.listindex)
      mDateFrom = mskDate(0).Text
      mDateTo = mskDate(1).Text
   End If

   separateChar = ""
   
   If mDohNo <> gConstMachineMask8 And mDohNo <> gConstMachineMask9 Then
      pCondition = pCondition & separateChar & "หมายเลขเครื่องจักรกล " & mDohNo
      separateChar = ", "
   End If
   
   If Len(mFlagForJobDesc) > 0 Then
      pCondition = pCondition & separateChar & mFlagForJobDesc
      separateChar = ", "
   End If
   
   If mDateFrom <> gConstMskDate Then
      pCondition = pCondition & separateChar & "วันที่ " & mDateFrom
      If mDateTo <> gConstMskDate Then
         pCondition = pCondition & " ถึง " & mDateTo
      End If
      separateChar = ", "
   End If

   ctlPrintFile.ReportCondition = pCondition
   ctlPrintFile.UseDefault = True
   ctlPrintFile.GridData = grdData
   ctlPrintFile.DGrd = mCGridEx
   ctlPrintFile.GridArr = mCArray
   ctlPrintFile.ReportName = TITLE_NAME
   ctlPrintFile.SCREEN_NO = mScreenNo
   ctlPrintFile.PrintColumn = CONST_COL_COUNT
   ctlPrintFile.HeaderFormat = "^8|^14|^13|^9|^9|^9|^7|^7|^7|^7|^7|^7|"
   Call ctlPrintFile.ReadyPrint

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "ctlPrintFile_BeforePrint")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle

   frmMain.cStatusBar1.FormNo = mScreenNo
   frmMain.lblScreenName.Caption = TITLE_NAME
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   
   mScreenNo = SCREENNO(MODULE_NAME) & "-" & gCurrBudgetEquipType
   
   Call InitForm_Style(Me)
   Call initGrid
   Call SETUI
   
   ctlPrintFile.Enabled = False
   ctlPrintFile.SCREEN_NO = mScreenNo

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
   Set frmEMSS392 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_DblClick()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call SelectDetail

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

Private Sub grdData_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle

   Call FillData

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub FillData()
On Error GoTo ErrHandle

   Dim strFFJ As String

   strFFJ = mCArray.DATA(grdData.RowIndex(grdData.row), CONST_FLAG_FOR_JOB_FLAG)
   If strFFJ = FLAG_FOR_JOB_EMERGENCY_FLAG Then
      cmdView.Enabled = False
   Else
      cmdView.Enabled = True
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillData")
   err.Raise gErrhandler.LastErrNo, "FillData", gErrhandler.LastErrMsg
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

Private Sub mskMachineCode_Change()
On Error GoTo ErrHandle

   mDohId = ""
   mDohNo = ""
   txtORG.Text = ""
   txtMakeName_ModelName.Text = ""
   
   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskMachineCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskMachineCode_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskMachineCode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskMachineCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskMachineCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If KeyAscii <> 13 Then
      GoTo BEFORE_EXIT
   End If
   
   If mskMachineCode.Text = gConstMachineFormat8 Or mskMachineCode.Text = gConstMachineFormat9 Then
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_MskMachine(mskMachineCode, True, "หมายเลขเครื่องจักรกล") Then
      Me.Enabled = True
      If mskMachineCode.Enabled Then
         mskMachineCode.SetFocus
      End If
      Me.Enabled = True
      If mskMachineCode.Enabled Then
         mskMachineCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   If Not GetEquipRepairHistory Then
      Me.Enabled = True
      If mskMachineCode.Enabled Then
         mskMachineCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   Me.Enabled = True
   If mskMachineCode.Enabled Then
      Call SetHighLightMaskEdBox(mskMachineCode)
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskMachineCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function GetEquipRepairHistory() As Boolean
On Error GoTo ErrHandle

   Dim i As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String

   GetEquipRepairHistory = False
   
   strServiceName = "E3_GetEquipRepairHistory"

   lngSin = gSASc.SASDAlloc

   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, lngSin, "DOH_NO", Format_Machine(mskMachineCode.Text, False)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Get(gSASc, lngSout, , , True) Then
      GoTo BEFORE_EXIT
   End If
 
   mDohId = gSASc.SASDGetValue(lngSout, "DOH_ID")
   txtMakeName_ModelName.Text = gSASc.SASDGetValue(lngSout, "EQ_MAKE_NAME") & " - " & gSASc.SASDGetValue(lngSout, "EQ_MODEL_NAME")
   txtORG.Text = gSASc.SASDGetValue(lngSout, "ORG_CODE") & " " & gSASc.SASDGetValue(lngSout, "ORG_NAME")
   
   GetEquipRepairHistory = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetEquipRepairHistory")
   err.Raise gErrhandler.LastErrNo, "GetEquipRepairHistory", gErrhandler.LastErrMsg
End Function
