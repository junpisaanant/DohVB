VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS392a 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   6960
   ClientLeft      =   540
   ClientTop       =   2550
   ClientWidth     =   11655
   LinkTopic       =   "Form1"
   ScaleHeight     =   6960
   ScaleWidth      =   11655
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdSelect 
      Caption         =   "ไปยังเอกสาร"
      Enabled         =   0   'False
      Height          =   300
      Left            =   120
      TabIndex        =   8
      Top             =   6600
      Width           =   1100
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00D1F1F0&
      Height          =   1095
      Left            =   60
      TabIndex        =   2
      Top             =   0
      Width           =   11535
      Begin VB.Frame fraCondition 
         BackColor       =   &H00D1F1F0&
         BorderStyle     =   0  'None
         Caption         =   "Frame2"
         Height          =   675
         Left            =   1260
         TabIndex        =   3
         Top             =   120
         Width           =   8475
         Begin MSMask.MaskEdBox mskMachineNo 
            Height          =   300
            Left            =   2130
            TabIndex        =   5
            Top             =   240
            Width           =   1635
            _ExtentX        =   2884
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            BackColor       =   14737632
            Enabled         =   0   'False
            MaxLength       =   18
            Mask            =   "##-#####-####-##-#"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtDocNo 
            Height          =   315
            Left            =   5610
            TabIndex        =   7
            Top             =   210
            Width           =   2115
            _ExtentX        =   3731
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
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
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่ พ.6-08/6-01"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   4170
            TabIndex        =   6
            Top             =   240
            Width           =   1395
         End
         Begin VB.Label lblOilID 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเลขเครื่องจักรกล"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   450
            TabIndex        =   4
            Top             =   240
            Width           =   1635
         End
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   300
      Left            =   10440
      TabIndex        =   1
      Top             =   6600
      Width           =   1100
   End
   Begin GridEX20.GridEX grdData 
      Height          =   5355
      Left            =   120
      TabIndex        =   0
      Top             =   1140
      Width           =   11415
      _ExtentX        =   20135
      _ExtentY        =   9446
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
      ColumnsCount    =   3
      Column(1)       =   "frmEMSS392a.frx":0000
      Column(2)       =   "frmEMSS392a.frx":0130
      Column(3)       =   "frmEMSS392a.frx":025C
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS392a.frx":038C
      FormatStyle(2)  =   "frmEMSS392a.frx":046C
      FormatStyle(3)  =   "frmEMSS392a.frx":05C8
      FormatStyle(4)  =   "frmEMSS392a.frx":0678
      FormatStyle(5)  =   "frmEMSS392a.frx":072C
      FormatStyle(6)  =   "frmEMSS392a.frx":0804
      ImageCount      =   0
      PrinterProperties=   "frmEMSS392a.frx":08BC
   End
End
Attribute VB_Name = "frmEMSS392a"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const CONST_COL_COUNT = 7

Private Const CONST_DOC_DATE = 0
Private Const CONST_DOC_NAME = 1
Private Const CONST_DOC_NO = 2
Private Const CONST_DOC_ID = 3
Private Const CONST_DOC_CODE = 4

Private Const CONST_ORG_ID = 5
Private Const CONST_BUDGET_EQUIP_TYPE = 6

Private mCArray As CgrdArray
Private mCGridEx As CGridEX

Private mDohNo As String
Private mDohId As String
Private mDocId As String
Private mDocNO As String
Private mFlagForJob As String

Private Const MODULE_NAME = "frmEMSS392a"
Private Const TITLE_NAME = "ประวัติการซ่อม"
Private mLock As clsLockUI

Private Sub cmdMachineCode_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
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

Private Function PrintReport(errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim clsReport As clsReport

Dim sDoc_Code As String
Dim sDOC_NO As String
Dim sDoc_ID As String
Dim sOrg_ID As String
Dim sBudget_Equip_type As String

   PrintReport = False
   
   sDoc_Code = mCArray(grdData.RowIndex(grdData.row), CONST_DOC_CODE)
   sDOC_NO = mCArray(grdData.RowIndex(grdData.row), CONST_DOC_NO)
   sDoc_ID = mCArray(grdData.RowIndex(grdData.row), CONST_DOC_ID)
   sOrg_ID = mCArray(grdData.RowIndex(grdData.row), CONST_ORG_ID)
   sBudget_Equip_type = mCArray(grdData.RowIndex(grdData.row), CONST_BUDGET_EQUIP_TYPE)
   
   Select Case sDoc_Code
   Case "EMSF302"
      Set clsReport = New clsRptEMSF302
      Call clsReport.AddParam(sDOC_NO, "DOC_NO")
      Call clsReport.AddParam(sOrg_ID, "ORG_ID")
      Call clsReport.AddParam(sBudget_Equip_type, "BUDGET_EQUIP_TYPE")
      
   Case "EMSF303"
      Set clsReport = New clsRptEMSF303
      Call clsReport.AddParam("2", "SERVICE_OPTION")
      Call clsReport.AddParam(sDOC_NO, "DOC_NO")
      Call clsReport.AddParam(sOrg_ID, "ORG_ID")
      Call clsReport.AddParam(sBudget_Equip_type, "BUDGET_EQUIP_TYPE")
   
   Case "EMSF305"
      Set clsReport = New clsRptEMSF305
      Call clsReport.AddParam(sDOC_NO, "DOC_NO")
      Call clsReport.AddParam(sOrg_ID, "ORG_ID")
      Call clsReport.AddParam(sBudget_Equip_type, "BUDGET_EQUIP_TYPE")
      
   Case "EMSF307"
      Set clsReport = New clsRptEMSF307
      Call clsReport.AddParam(sDoc_ID, "SERVICE_TABLE_ID")
      
   Case "EMSF401"
      Set clsReport = New clsRptEMSF401
      Call clsReport.AddParam(sDOC_NO, "DOC_NO")
      Call clsReport.AddParam(sOrg_ID, "ORG_ID")
      Call clsReport.AddParam(gUser.Org_Center, "ORG_CENTER")
      Call clsReport.AddParam(sBudget_Equip_type, "BUDGET_EQUIP_TYPE")
      Call clsReport.AddParam("E", "SERVICE_OPTION")
      Call clsReport.AddParam("", "REPAIR_REQ_ID") 'Protect error in class
         
   Case "EMSF402"
      Set clsReport = New clsRptEMSF402
      Call clsReport.AddParam(sDOC_NO, "DOC_NO")
      Call clsReport.AddParam(sOrg_ID, "ORG_ID")
      Call clsReport.AddParam(gUser.Org_Center, "ORG_CENTER")
      Call clsReport.AddParam(sBudget_Equip_type, "BUDGET_EQUIP_TYPE")
      Call clsReport.AddParam("E", "SERVICE_OPTION")
      Call clsReport.AddParam("", "REPAIR_ORDER_ID") 'Protect error in class
      
   Case "EMSF403"
      Set clsReport = New clsRptEMSF403
         Call clsReport.AddParam(sDOC_NO, "DOC_NO")
      Call clsReport.AddParam(sOrg_ID, "ORG_ID")
      Call clsReport.AddParam(gUser.Org_Center, "ORG_CENTER")
      Call clsReport.AddParam(sBudget_Equip_type, "BUDGET_EQUIP_TYPE")
      Call clsReport.AddParam("E", "SERVICE_OPTION")
      Call clsReport.AddParam("", "SERVICE_PRIVATE_ID") 'Protect error in class
            
   End Select
   
   Load frmPreview
   Set clsReport.VSPrinter = frmPreview.mSVSP
   
   
      
   If Not clsReport.Prints(errcode) Then GoTo BEFORE_EXIT
   
   PrintReport = True
   
BEFORE_EXIT:
   Set clsReport = Nothing
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintReport")
   err.Raise gErrhandler.LastErrNo, "PrintReport", gErrhandler.LastErrMsg
End Function

Private Sub cmdSelect_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim errcode As Long

   If Not PrintReport(errcode) Then GoTo BEFORE_EXIT

   Call Openform_Child(frmPreview, frmMain.hwnd, True)


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSelect_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle

   frmMain.cStatusBar1.FormNo = MODULE_NAME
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
   
   Call InitForm_Style(Me)
   Call InitGrid
   Call InitMaskMachine(mskMachineNo)
   
   mskMachineNo.Text = mDohNo
   txtDocNo.Text = mDocNO
   cmdSelect.enabled = False
   
   If Not SearchRepairHistoryDoc Then
      GoTo BEFORE_EXIT
   End If
   
   If mCArray.ItemCount > 0 Then
      cmdSelect.enabled = True
   Else
      cmdSelect.enabled = False
   End If
            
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
   Set frmEMSS392a = Nothing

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

   Call Grid_Init_Default(grdData, False, True, False)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่บริการ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อเอกสาร", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เอกสาร", 2, jgexAlignLeft)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ID", 0, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ID", 0, jgexAlignCenter, jgexNoButton, , False)

   m_TotalWidth = 10

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = False
   grdData.ColumnAutoResize = True
   grdData.AllowEdit = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function SearchRepairHistoryDoc() As Boolean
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
   
   Dim strDate As String

   SearchRepairHistoryDoc = False

   strServiceName = "E3_SrhRepairHistoryDoc"

   mCArray.Clear
   mCGridEx.Rebind
   grdData.ColumnAutoResize = True

   lngSin = gSASc.SASDAlloc

   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "DOC_ID", mDocId) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "FLAG_FOR_JOB", mFlagForJob) Then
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

   aString(CONST_DOC_ID) = SASDGetValue(gSASc, lngSout, "DOC_ID")
   aString(CONST_DOC_DATE) = SASDGetValue(gSASc, lngSout, "DOC_DATE")
   aString(CONST_DOC_CODE) = SASDGetValue(gSASc, lngSout, "DOC_CODE")
   aString(CONST_DOC_NO) = SASDGetValue(gSASc, lngSout, "DOC_NO")
   
   aString(CONST_ORG_ID) = SASDGetValue(gSASc, lngSout, "ORG_ID")
   aString(CONST_BUDGET_EQUIP_TYPE) = SASDGetValue(gSASc, lngSout, "BUDGET_EQUIP_TYPE")

   For i = 0 To lngRecordCount - 1

      pData(CONST_DOC_ID) = GetParam(aString(CONST_DOC_ID), aStart(CONST_DOC_ID), aEof(CONST_DOC_ID))
      pData(CONST_DOC_DATE) = UserDateToThai(GetParam(aString(CONST_DOC_DATE), aStart(CONST_DOC_DATE), aEof(CONST_DOC_DATE)), True)
      pData(CONST_DOC_CODE) = GetParam(aString(CONST_DOC_CODE), aStart(CONST_DOC_CODE), aEof(CONST_DOC_CODE))
      
      pData(CONST_ORG_ID) = GetParam(aString(CONST_ORG_ID), aStart(CONST_ORG_ID), aEof(CONST_ORG_ID))
      pData(CONST_BUDGET_EQUIP_TYPE) = GetParam(aString(CONST_BUDGET_EQUIP_TYPE), aStart(CONST_BUDGET_EQUIP_TYPE), aEof(CONST_BUDGET_EQUIP_TYPE))
      pData(CONST_DOC_NAME) = GetDocName(pData(CONST_DOC_CODE))
'      Select Case pData(CONST_DOC_CODE)
'         Case CONST_EMSF302_FLAG
'            pData(CONST_DOC_NAME) = CONST_EMSF302_DESC
'         Case CONST_EMSF303_FLAG
'            pData(CONST_DOC_NAME) = CONST_EMSF303_DESC
'         Case CONST_EMSF305_FLAG
'            pData(CONST_DOC_NAME) = CONST_EMSF305_DESC
'         Case CONST_EMSF307_FLAG
'            pData(CONST_DOC_NAME) = CONST_EMSF307_DESC
'         Case CONST_EMSF401_FLAG
'            pData(CONST_DOC_NAME) = CONST_EMSF401_DESC
'         Case CONST_EMSF402_FLAG
'            pData(CONST_DOC_NAME) = CONST_EMSF402_DESC
'         Case CONST_EMSF403_FLAG
'            pData(CONST_DOC_NAME) = CONST_EMSF403_DESC
'         Case Else
'            pData(CONST_DOC_NAME) = ""
'      End Select
      pData(CONST_DOC_NO) = GetParam(aString(CONST_DOC_NO), aStart(CONST_DOC_NO), aEof(CONST_DOC_NO))

      If Not mCArray.Add(pData) Then
         GoTo BEFORE_EXIT
      End If

   Next i

   mCGridEx.Rebind
   grdData.ColumnAutoResize = True

   SearchRepairHistoryDoc = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "SearchRepairHistoryDoc")
   err.Raise gErrhandler.LastErrNo, "SearchRepairHistoryDoc", gErrhandler.LastErrMsg
End Function

Public Property Let DocId(pDocId As String)
   mDocId = pDocId
End Property

Public Property Let DocNo(pDocNo As String)
   mDocNO = pDocNo
End Property

Public Property Let FlagForJob(pFlagForJob As String)
   mFlagForJob = pFlagForJob
End Property

Public Property Let DohID(pDohID As String)
   mDohId = pDohID
End Property

Public Property Let DohNo(pDohno As String)
   mDohNo = pDohno
End Property

