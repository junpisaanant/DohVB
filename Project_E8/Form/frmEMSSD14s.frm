VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSSD14s 
   BackColor       =   &H00FFFFFF&
   Caption         =   "ค้นหาเลขที่ พ.1-26"
   ClientHeight    =   5160
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   8340
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   5160
   ScaleWidth      =   8340
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1425
      Left            =   60
      TabIndex        =   12
      Top             =   0
      Width           =   8235
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   375
         Left            =   6720
         TabIndex        =   7
         Top             =   240
         Width           =   1335
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   375
         Left            =   6720
         TabIndex        =   8
         Top             =   645
         Width           =   1335
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   0
         Left            =   3300
         Picture         =   "frmEMSSD14s.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   630
         Width           =   405
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   1
         Left            =   6150
         Picture         =   "frmEMSSD14s.frx":0700
         Style           =   1  'Graphical
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   630
         Width           =   405
      End
      Begin EMS.SmartTextBox txtBudgetYear 
         Height          =   315
         Left            =   1995
         TabIndex        =   0
         Top             =   255
         Width           =   705
         _ExtentX        =   1244
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
         InputStyle      =   1
         MaxValue        =   0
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
      Begin EMS.SmartTextBox txtP126_DocNo 
         Height          =   315
         Left            =   4830
         TabIndex        =   1
         Top             =   255
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
         MaxValue        =   0
         MaxLength       =   40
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
         Left            =   1995
         TabIndex        =   2
         Top             =   630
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
         Left            =   4845
         TabIndex        =   4
         Top             =   630
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtAnnDocNo 
         Height          =   315
         Left            =   1995
         TabIndex        =   6
         Top             =   990
         Width           =   1425
         _ExtentX        =   2514
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
         MaxValue        =   0
         MaxLength       =   40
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
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่ประกาศ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1050
         TabIndex        =   17
         Top             =   1050
         Width           =   825
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ประจำปีงบประมาณ "
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   555
         TabIndex        =   16
         Top             =   315
         Width           =   1350
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่พ.1-26"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3915
         TabIndex        =   15
         Top             =   315
         Width           =   825
      End
      Begin VB.Label lblDate_to 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         Height          =   195
         Left            =   4590
         TabIndex        =   14
         Top             =   690
         Width           =   180
      End
      Begin VB.Label lblDate_from 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ พ.1-26"
         Height          =   195
         Left            =   1035
         TabIndex        =   13
         Top             =   690
         Width           =   825
      End
   End
   Begin VB.CommandButton cmdOk 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   60
      TabIndex        =   10
      Top             =   4740
      Width           =   1230
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   7080
      TabIndex        =   11
      Top             =   4740
      Width           =   1230
   End
   Begin GridEX20.GridEX grdData 
      Height          =   3195
      Left            =   60
      TabIndex        =   9
      Top             =   1485
      Width           =   8205
      _ExtentX        =   14473
      _ExtentY        =   5636
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      HideSelection   =   2
      HeaderStyle     =   3
      MethodHoldFields=   -1  'True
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
      FormatStyle(1)  =   "frmEMSSD14s.frx":0E00
      FormatStyle(2)  =   "frmEMSSD14s.frx":0F5C
      FormatStyle(3)  =   "frmEMSSD14s.frx":100C
      FormatStyle(4)  =   "frmEMSSD14s.frx":10C0
      FormatStyle(5)  =   "frmEMSSD14s.frx":1198
      FormatStyle(6)  =   "frmEMSSD14s.frx":1250
      ImageCount      =   0
      PrinterProperties=   "frmEMSSD14s.frx":1330
   End
End
Attribute VB_Name = "frmEMSSD14s"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSD14s"
Private Const TITLE_NAME = "ค้นหาข้อมูลผลการขายทอดตลาด"
Private Const TITLE_NAME2 = "ค้นหาข้อมูลการจำหน่ายโดยวิธีอื่น"
Private Const SCREEN_ID = "EMSSD14s"

Private Const P126_STATUS_N As String = "N" ' ยังไม่ปรับปรุง
Private Const P126_STATUS_Y As String = "Y" ' ปรับปรุงแล้ว
Private Const P126_STATUS_X As String = "X" ' ยกเลิก

Private Const P126_STATUS_N_DESC As String = "ยังไม่ปรับปรุงสถานะครุภัณฑ์"
Private Const P126_STATUS_Y_DESC As String = "ปรับปรุงสถานะครุภัณฑ์"
Private Const P126_STATUS_X_DESC As String = "ยกเลิกผลการขายทอดตลาด"

Private Enum GCOL
   C_BUDGET_YEAR = 0
   C_ANN_DOC_NO
   C_ANN_DOC_DATE
   C_P126_DOC_NO
   C_P126_DOC_DATE
   C_DOC_STATUS_DISP
   C_DISPOSAL_DATE
   C_DISPOSAL_ID
   C_DOC_STATUS
   
   C_ORG_ID
   C_ORG_CODE
   C_ORG_SUBCODE
   C_ORG_NAME
   C_SURVEY_P126_ID
   C_SURVEY_DISPOSAL_ID
   C_BUDGET_TYPE
   
   C_PAY_STATUS
   C_CREATE_USER
   C_CREATE_DATETIME
   C_UPDATE_USER
   C_UPDATE_DATETIME

   C_COUNT
End Enum

Private m_AnnDocNo As String
Private m_AnnDocDate As String
Private m_P126_ID As String
Private m_P126_DocNo As String
Private m_P126_DocDate As String
Private m_Disposal_ID As String
Private m_Disposal_Date As String
Private m_Disposal_Status As String

Private mCArray As CgrdArray
Private mCGridEx As CGridEX

Private mDialogResult As VbMsgBoxResult
Private mDisposalMethodID As String

Public Property Get DialogResult() As VbMsgBoxResult
   DialogResult = mDialogResult
End Property

Public Property Let DisposalMethodID(pValue As String)
   mDisposalMethodID = pValue
End Property

Public Property Get gP126_ID() As String
   gP126_ID = m_P126_ID
End Property

Private Sub ClearResult()
On Error GoTo ErrHandle
   
   mCArray.Clear
   mCGridEx.Rebind

   Call SetLocalMode(Initial)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearResult")
   Err.Raise gErrhandler.LastErrNo, "ClearResult", gErrhandler.LastErrMsg
End Sub

Private Sub DoSearch()
On Error GoTo ErrHandle

   If Not ValidateData() Then GoTo BEFORE_EXIT
   If Not LoadData() Then GoTo BEFORE_EXIT
   
   Call SetLocalMode(Ready)
   
   mLock.UnlockUI
   If grdData.Visible And grdData.enabled Then
      grdData.SetFocus
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoSearch")
   Err.Raise gErrhandler.LastErrNo, "DoSearch", gErrhandler.LastErrMsg
End Sub

Private Sub FillData()
On Error GoTo ErrHandle

   Dim iRow As Long: iRow = grdData.RowIndex(grdData.Row)
   
   m_AnnDocNo = mCArray(iRow, GCOL.C_ANN_DOC_NO)
   m_AnnDocDate = mCArray(iRow, GCOL.C_ANN_DOC_DATE)
   
   m_P126_ID = mCArray(iRow, GCOL.C_SURVEY_P126_ID)
   m_P126_DocNo = mCArray(iRow, GCOL.C_P126_DOC_NO)
   m_P126_DocDate = mCArray(iRow, GCOL.C_P126_DOC_DATE)
   
   m_Disposal_ID = mCArray(iRow, GCOL.C_DISPOSAL_ID)
   m_Disposal_Date = mCArray(iRow, GCOL.C_DISPOSAL_DATE)
   m_Disposal_Status = mCArray(iRow, GCOL.C_DOC_STATUS)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillData")
   Err.Raise gErrhandler.LastErrNo, "FillData", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrid()
   On Error GoTo ErrHandle
   
   Dim aCols() As GXColumn
   Dim nCols As Long
   Set mCArray = New CgrdArray
   Set mCGridEx = New CGridEX

   Call Grid_Init_Default(grdData, False, True, True)
   
   Call AddGridColumn(aCols, nCols, jgexText, jgexEditNone, "ปีงบประมาณ", 3, jgexAlignCenter)
   Call AddGridColumn(aCols, nCols, jgexText, jgexEditNone, "เลขที่ประกาศ", 4, jgexAlignLeft)
   Call AddGridColumn(aCols, nCols, jgexText, jgexEditNone, "วันที่จัดทำ", 3, jgexAlignCenter)
   Call AddGridColumn(aCols, nCols, jgexText, jgexEditNone, "เลขที่ พ.1-26", 3, jgexAlignLeft)
   Call AddGridColumn(aCols, nCols, jgexText, jgexEditNone, "วันที่ พ.1-26", 4, jgexAlignCenter)
   Call AddGridColumn(aCols, nCols, jgexText, jgexEditNone, "สถานะปรับปรุง", 4, jgexAlignLeft)
   Call AddGridColumn(aCols, nCols, jgexText, jgexEditNone, "วันที่จำหน่าย", 4, jgexAlignCenter)
   
   Call CrateGrid(grdData, aCols, 18)
   Call mCArray.init(GCOL.C_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function LoadData() As Boolean
   On Error GoTo ErrHandle
   Dim lngSin As Long
   Dim lngSout As Long
   Dim mServiceName As String
   
   Dim i As Long, lngRowCount As Long
   Dim pData() As String
   Dim cls As clsPipeData
   
   Dim sBudgetYear As String
   Dim sP126DocNo As String
   Dim sDateFr As String
   Dim sDateTo As String
   Dim sAnnDocNo As String
   
   LoadData = False
   
   mCArray.Clear
   mCGridEx.Rebind
   mServiceName = "E13_LstSurveyDisP126"
   
   'Precondition Data ---------------------
   If mDisposalMethodID = "" Then
      mDisposalMethodID = gConst_EXACTLY_METHOD_ID
   End If
   sBudgetYear = Trim$(txtBudgetYear.Text)
   sP126DocNo = Trim$(txtP126_DocNo.Text)
   sDateFr = DateDMY2YMD(mskDate(0).Text)
   sDateTo = DateDMY2YMD(mskDate(1).Text)
   sAnnDocNo = Trim$(txtAnnDocNo.Text)
   
   'Call Service -----------------
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not modUtil.SASDAddVar(gSaSc, lngSin, "SERVICE_OPTION", mDisposalMethodID) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, lngSin, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, lngSin, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, lngSin, "DISPOSAL_METHOD_ID", gConstDISPOSAL_METHOD_ID_1) Then GoTo BEFORE_EXIT
   
   
   If Len(sBudgetYear) > 0 Then
      If Not modUtil.SASDAddVar(gSaSc, lngSin, "BUDGET_YEAR", sBudgetYear) Then GoTo BEFORE_EXIT
   End If
   If Len(sP126DocNo) > 0 Then
      If Not modUtil.SASDAddVar(gSaSc, lngSin, "P126_DOC_NO", sP126DocNo) Then GoTo BEFORE_EXIT
   End If
   If Len(sDateFr) > 0 Then
      If Not modUtil.SASDAddVar(gSaSc, lngSin, "P126_DOC_DATE_FR", sDateFr) Then GoTo BEFORE_EXIT
   End If
   If Len(sDateTo) > 0 Then
      If Not modUtil.SASDAddVar(gSaSc, lngSin, "P126_DOC_DATE_TO", sDateTo) Then GoTo BEFORE_EXIT
   End If
   If Len(sAnnDocNo) > 0 Then
      If Not modUtil.SASDAddVar(gSaSc, lngSin, "ANN_DOC_NO", sAnnDocNo) Then GoTo BEFORE_EXIT
   End If
   
   If Not modUtil.CallService(gSaSc, mServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   
   lngRowCount = val(SASDGetValue(gSaSc, lngSout, ROW_COUNT))
   If lngRowCount = 0 Then GoTo BEFORE_EXIT
   
   ReDim pData(GCOL.C_COUNT) As String
   Set cls = New clsPipeData
   
   With cls
   
      If Not .init(gSaSc, ColumnPipe, lngRowCount, GCOL.C_COUNT, lngSout) Then GoTo BEFORE_EXIT
   
      Call .SetValue(GCOL.C_ORG_ID, "ORG_ID")
      Call .SetValue(GCOL.C_ORG_CODE, "ORG_CODE")
      Call .SetValue(GCOL.C_ORG_SUBCODE, "ORG_SUBCODE")
      Call .SetValue(GCOL.C_ORG_NAME, "ORG_NAME")
      Call .SetValue(GCOL.C_SURVEY_P126_ID, "SURVEY_P126_ID")
      Call .SetValue(GCOL.C_SURVEY_DISPOSAL_ID, "SURVEY_DISPOSAL_ID")
      Call .SetValue(GCOL.C_BUDGET_TYPE, "BUDGET_TYPE")
      Call .SetValue(GCOL.C_BUDGET_YEAR, "BUDGET_YEAR")
      Call .SetValue(GCOL.C_ANN_DOC_NO, "ANN_DOC_NO")
      Call .SetValue(GCOL.C_ANN_DOC_DATE, "ANN_DOC_DATE")
      Call .SetValue(GCOL.C_P126_DOC_NO, "P126_DOC_NO")
      Call .SetValue(GCOL.C_P126_DOC_DATE, "P126_DOC_DATE")
      Call .SetValue(GCOL.C_DOC_STATUS, "DOC_STATUS")
      Call .SetValue(GCOL.C_PAY_STATUS, "PAY_STATUS")
      Call .SetValue(GCOL.C_DISPOSAL_DATE, "DISPOSAL_DATE")
      
      Call .SetValue(GCOL.C_CREATE_USER, "CREATE_USER")
      Call .SetValue(GCOL.C_CREATE_DATETIME, "CREATE_DATETIME")
      Call .SetValue(GCOL.C_UPDATE_USER, "UPDATE_USER")
      Call .SetValue(GCOL.C_UPDATE_DATETIME, "UPDATE_DATETIME")

      For i = 1 To lngRowCount
         
         pData(GCOL.C_ORG_ID) = .GetValue(GCOL.C_ORG_ID)
         pData(GCOL.C_ORG_CODE) = .GetValue(GCOL.C_ORG_CODE)
         pData(GCOL.C_ORG_SUBCODE) = .GetValue(GCOL.C_ORG_SUBCODE)
         pData(GCOL.C_ORG_NAME) = .GetValue(GCOL.C_ORG_NAME)
         pData(GCOL.C_SURVEY_P126_ID) = .GetValue(GCOL.C_SURVEY_P126_ID)
         pData(GCOL.C_SURVEY_DISPOSAL_ID) = .GetValue(GCOL.C_SURVEY_DISPOSAL_ID)
         pData(GCOL.C_BUDGET_TYPE) = .GetValue(GCOL.C_BUDGET_TYPE)
         pData(GCOL.C_BUDGET_YEAR) = .GetValue(GCOL.C_BUDGET_YEAR)
         pData(GCOL.C_ANN_DOC_NO) = .GetValue(GCOL.C_ANN_DOC_NO)
         pData(GCOL.C_ANN_DOC_DATE) = ThaiDate(.GetValue(GCOL.C_ANN_DOC_DATE))
         pData(GCOL.C_P126_DOC_NO) = .GetValue(GCOL.C_P126_DOC_NO)
         pData(GCOL.C_P126_DOC_DATE) = ThaiDate(.GetValue(GCOL.C_P126_DOC_DATE))
         pData(GCOL.C_DOC_STATUS) = .GetValue(GCOL.C_DOC_STATUS)
         pData(GCOL.C_PAY_STATUS) = .GetValue(GCOL.C_PAY_STATUS)
         pData(GCOL.C_DISPOSAL_DATE) = ThaiDate(.GetValue(GCOL.C_DISPOSAL_DATE))
         pData(GCOL.C_CREATE_USER) = .GetValue(GCOL.C_CREATE_USER)
         pData(GCOL.C_CREATE_DATETIME) = ThaiDate(.GetValue(GCOL.C_CREATE_DATETIME))
         pData(GCOL.C_UPDATE_USER) = .GetValue(GCOL.C_UPDATE_USER)
         pData(GCOL.C_UPDATE_DATETIME) = ThaiDate(.GetValue(GCOL.C_UPDATE_DATETIME))
         
         Select Case pData(GCOL.C_DOC_STATUS)
            Case P126_OFF_EQ_DOC_STATUS_CANCEL
               pData(GCOL.C_DOC_STATUS_DISP) = P126_OFF_EQ_DOC_STATUS_CANCEL_DESC
            Case P126_OFF_EQ_DOC_STATUS_NO
               pData(GCOL.C_DOC_STATUS_DISP) = P126_OFF_EQ_DOC_STATUS_NO_DESC
            Case P126_OFF_EQ_DOC_STATUS_YES
               pData(GCOL.C_DOC_STATUS_DISP) = P126_OFF_EQ_DOC_STATUS_YES_DESC
         End Select
         
         mCArray.Add pData

      Next i
   End With
   
   LoadData = True

BEFORE_EXIT:
   mCGridEx.Rebind
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub SelectResult()
On Error GoTo ErrHandle

   mDialogResult = vbOK
   Call FillData
   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectResult")
   Err.Raise gErrhandler.LastErrNo, "SelectResult", gErrhandler.LastErrMsg
End Sub

Private Sub SetLocalMode(enScrMode As Enum_ScrMode)
On Error GoTo ErrHandle

   Select Case enScrMode
      Case Enum_ScrMode.Initial
         cmdOk.enabled = False
         grdData.enabled = False
      Case Enum_ScrMode.Ready
         cmdOk.enabled = True
         grdData.enabled = True
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
   On Error GoTo ErrHandle
   Dim isAllEmpty As Boolean

   If Trim$(txtBudgetYear.Text) = "" _
      And Trim$(txtP126_DocNo.Text) = "" _
      And mskDate(0).Text = gConstMskDate _
      And mskDate(1).Text = gConstMskDate _
      And Trim$(txtAnnDocNo.Text) = "" Then
      Call GetResMsg(0, GetMsg(Require_Condition), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtBudgetYear.Visible And txtBudgetYear.enabled Then
         txtBudgetYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   If Not Validate_Year(txtBudgetYear, False) Then
      mLock.UnlockUI
      txtBudgetYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If mskDate(0).Text = gConstMskDate And mskDate(1).Text <> gConstMskDate Then
      Call GetResMsg(0, GetMsg(Missing_Data, "วันที่ พ.1-26 (จาก)"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If mskDate(0).Visible And mskDate(0).enabled Then
         mskDate(0).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(0).Text, False, , "วันที่ พ.1-26 (จาก)", , False) Then
      mLock.UnlockUI
      If mskDate(0).enabled And mskDate(0).Visible Then
         mskDate(0).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If mskDate(1).Text = gConstMskDate And mskDate(0).Text <> gConstMskDate Then
      mskDate(1).Text = mskDate(0).Text
   End If
   
   If Not Validate_Date(mskDate(1).Text, False, , "วันที่ พ.1-26 (ถึง)", , False) Then
      mLock.UnlockUI
      If mskDate(1).enabled And mskDate(1).Visible Then
         mskDate(1).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   If Not ValidateDateRange(mskDate(0).Text, mskDate(1).Text, "วันที่พ.1-26 (จาก)", "วันที่พ.1-26 (ถึง)") Then
      mLock.UnlockUI
      If mskDate(0).enabled And mskDate(0).Visible Then mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If

   ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub Form_Activate()
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Dim title As String
   
   If mDisposalMethodID = gConst_EXCLUDE_METHOD_ID Then
      title = TITLE_NAME2
   Else
      title = TITLE_NAME
   End If
   Me.Caption = title & Space(1) & "[" & SCREEN_ID & "]"
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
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
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call InitForm_Style(Me, True, True, True)
   Call CenterForm(Me)
   Call InitGrid
   Call ClearResult
   
   Call SetLocalMode(Initial)
   
   cmdDate(0).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(1).Picture = LoadResPicture("CALENDAR", 0)
   
   mDialogResult = vbCancel
   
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

Private Sub Form_Unload(Cancel As Integer)
   On Error GoTo ErrHandle

   If Not mCGridEx Is Nothing Then Set mCGridEx = Nothing
   If Not mCArray Is Nothing Then Set mCArray = Nothing
   If Not mLock Is Nothing Then Set mLock = Nothing
   If Not frmEMSS841 Is Nothing Then Set frmEMSS841 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

Private Sub cmdCancel_Click()
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   txtBudgetYear.Text = ""
   txtP126_DocNo.Text = ""
   mskDate(0).Text = gConstMskDate
   mskDate(1).Text = gConstMskDate
   txtAnnDocNo.Text = ""

   Call ClearResult
   
   mCArray.Clear
   mCGridEx.Rebind
   
   Call SetLocalMode(Initial)
   
   mLock.UnlockUI
   txtBudgetYear.SetFocus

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

Private Sub cmdDate_Click(Index As Integer)
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDate(Index))
   If Not mLock Is Nothing Then mLock.UnlockUI
   If mskDate(Index).Visible And mskDate(Index).enabled Then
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

Private Sub cmdExit_Click()
   On Error GoTo ErrHandle
   
   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdExit_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cmdOk_Click()
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Call SelectResult
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOk_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSearch_Click()
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call DoSearch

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

Private Sub grdData_DblClick()
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Call SelectResult

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdEX_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If KeyCode <> vbKeyReturn Then GoTo BEFORE_EXIT

   Call SelectResult

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_Change(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If mCArray.ItemCount > 0 Then
      Call ClearResult
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If Not IsCtrlEnter(KeyCode, Shift) Then GoTo BEFORE_EXIT
   Call DoSearch

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAnnDocNo_Change()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If mCArray.ItemCount > 0 Then
      Call ClearResult
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtAnnDocNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAnnDocNo_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If Not IsCtrlEnter(KeyCode, Shift) Then GoTo BEFORE_EXIT
   Call DoSearch

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtAnnDocNo_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtBudgetYear_Change()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If mCArray.ItemCount > 0 Then
      Call ClearResult
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtBudgetYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtBudgetYear_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If Not IsCtrlEnter(KeyCode, Shift) Then GoTo BEFORE_EXIT
   Call DoSearch

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtBudgetYear_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtP126_DocNo_Change()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If mCArray.ItemCount > 0 Then
      Call ClearResult
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtP126_DocNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtP126_DocNo_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If Not IsCtrlEnter(KeyCode, Shift) Then GoTo BEFORE_EXIT
   Call DoSearch
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtP126_DocNo_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


