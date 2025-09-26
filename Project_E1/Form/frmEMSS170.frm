VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS170 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Form1"
   ClientHeight    =   7095
   ClientLeft      =   615
   ClientTop       =   3375
   ClientWidth     =   9960
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7095
   ScaleWidth      =   9960
   StartUpPosition =   1  'CenterOwner
   Begin GridEX20.GridEX grdData 
      Height          =   5235
      Left            =   90
      TabIndex        =   13
      Top             =   1200
      Width           =   9780
      _ExtentX        =   17251
      _ExtentY        =   9234
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      MethodHoldFields=   -1  'True
      GroupByBoxVisible=   0   'False
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmEMSS170.frx":0000
      FormatStyle(2)  =   "frmEMSS170.frx":015C
      FormatStyle(3)  =   "frmEMSS170.frx":020C
      FormatStyle(4)  =   "frmEMSS170.frx":02C0
      FormatStyle(5)  =   "frmEMSS170.frx":0398
      FormatStyle(6)  =   "frmEMSS170.frx":0450
      FormatStyle(7)  =   "frmEMSS170.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmEMSS170.frx":0550
   End
   Begin VB.Frame Frame4 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1125
      Left            =   90
      TabIndex        =   7
      Top             =   45
      Width           =   9780
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Left            =   6930
         Style           =   1  'Graphical
         TabIndex        =   14
         TabStop         =   0   'False
         Top             =   300
         Width           =   315
      End
      Begin VB.CommandButton cmdEquip 
         Caption         =   "..."
         Height          =   300
         Left            =   3760
         Style           =   1  'Graphical
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   660
         Width           =   315
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   8580
         TabIndex        =   6
         Top             =   660
         Width           =   1095
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   8580
         TabIndex        =   5
         Top             =   300
         Width           =   1095
      End
      Begin EMS.SmartTextBox txtDoc_NO 
         Height          =   315
         Left            =   2040
         TabIndex        =   0
         Top             =   300
         Width           =   2070
         _ExtentX        =   3651
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin EMS.SmartTextBox txtLicense 
         Height          =   315
         Left            =   5640
         TabIndex        =   3
         Top             =   660
         Width           =   1605
         _ExtentX        =   2831
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   10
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
      Begin MSMask.MaskEdBox mskEquip 
         Height          =   300
         Left            =   2040
         TabIndex        =   2
         Top             =   660
         Width           =   1710
         _ExtentX        =   3016
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   12
         Mask            =   "##-####-##-#"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Left            =   5640
         TabIndex        =   1
         Top             =   300
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         BackColor       =   16777215
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "วันที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   5190
         TabIndex        =   15
         Top             =   300
         Width           =   315
      End
      Begin VB.Label lblLicense 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "หมายเลขทะเบียน"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   4305
         TabIndex        =   12
         Top             =   660
         Width           =   1275
      End
      Begin VB.Label lblDoc_NO 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลขที่ใบสั่งซื้อ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1005
         TabIndex        =   11
         Top             =   300
         Width           =   915
      End
      Begin VB.Label lblEquip 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "หมายเลขเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   360
         TabIndex        =   10
         Top             =   660
         Width           =   1560
      End
   End
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   90
      TabIndex        =   8
      Top             =   6555
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   8535
      TabIndex        =   9
      Top             =   6555
      Width           =   1335
   End
End
Attribute VB_Name = "frmEMSS170"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmEMSS170"
Private Const SCREEN_ID = "EMSS170"
Private Const TITLE_NAME = "ค้นหาข้อมูลการจัดซื้อกรมธรรม์ประกันภัย"

Private mLock As clsLockUI
Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Private ID As String
Private num As String
Private mSTATUS As String
Private Const CONST_COL_COUNT = 6
Private mCancel As Boolean

Private Const CONST_COL1 = 1
Private Const CONST_COL2 = 2
Private Const CONST_COL3 = 3
Private Const CONST_COL5 = 5

Private Enum COL
   ORDER_NO = 0
   doc_no
   DOC_DATE
   Company
   Status
   InsurPurchase_ID
End Enum
Public Property Get Cancel() As Boolean
   Cancel = mCancel
End Property
Public Property Get InsurPurchaseID() As String
   InsurPurchaseID = ID
End Property

Public Property Get DocNO() As String
   DocNO = num
End Property

Public Property Let Status_Y_N(value As String)
   mSTATUS = value
End Property

'==================================== SUB PROGRAM ==============================

Private Function initGrid() As Boolean
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   
   Call Grid_Init_Default(grdData, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบสั่งซื้อ", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "บริษัทประกันภัย", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 2, jgexAlignLeft)

   m_TotalWidth = 9

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 350)
   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   
   grdData.Columns(CONST_COL1).Width = 720
   grdData.Columns(CONST_COL2).Width = 2100
   grdData.Columns(CONST_COL3).Width = 1455
   grdData.Columns(CONST_COL5).Width = 2670
   
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   grdData.AllowEdit = False

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "initGrid")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False
   
'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@
'@@@@@  Check Null  @@@@@  Check Null  @@@@@  Check Null  @@@@@  Check Null  @@@@@  Check Null  @
'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@
   
   If txtDoc_NO.Text = "" _
      And (mskEquip.Text = gConstMachineFormat9 Or mskEquip.Text = gConstMachineFormat8) _
      And mskDate.Text = gConstMskDate And txtLicense.Text = "" Then

      Call GetResMsg(0, GetMsg(Require_Condition), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      mskDate.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date_MaskEd(mskDate, lblDate.Caption, False) Then
      mLock.UnlockUI
      If mskDate.enabled Then mskDate.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   ValidateData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function LoadData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim sData As String
   Dim pData(CONST_COL_COUNT) As String
   Dim i As Long
   Dim DocNO As String
   Dim docDate As String
   Dim EquipNO As String
   Dim LicenseNO As String
   Dim sStatus As String
   'ข้อมูลสำหรับเก็บลง pipe
   Dim out_InsurPurchase_ID As String
   Dim out_DOC_NO As String
   Dim out_DOC_DATE As String
   Dim out_Company As String
   Dim out_Status As String

   'ตัวเลขบอกลำดับข้อมูลบน pipe
   Dim lng_InsurPurchase_ID As Long
   Dim lng_DOC_NO As Long
   Dim lng_DOC_DATE As Long
   Dim lng_Company As Long
   Dim lng_Status As Long
   Dim blnEOF As Boolean

   LoadData = False

   mCArray.Clear
   mCGridEx.Rebind

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
   
   DocNO = Trim$(txtDoc_NO.Text)
   
   docDate = DateDMY2YMD(mskDate.Text)


   EquipNO = Replace(Format_Machine(mskEquip.Text, False), "_", "")
   
   LicenseNO = Trim$(txtLicense.Text)
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "UPD_EQUIP_STATUS", mSTATUS) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", DocNO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_DATE", docDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOH_NO", EquipNO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "LICENSE_NUM", LicenseNO) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, "E1_LstInsurPurchase", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   out_InsurPurchase_ID = SASDGetValue(gSaSc, rcode, "INSUR_PURC_ID")
   out_DOC_NO = SASDGetValue(gSaSc, rcode, "DOC_NO")
   out_DOC_DATE = SASDGetValue(gSaSc, rcode, "DOC_DATE")
   out_Company = SASDGetValue(gSaSc, rcode, "INSUR_COP_NAME")
   out_Status = SASDGetValue(gSaSc, rcode, "UPD_EQUIP_STATUS")
   RowCount = val(SASDGetValue(gSaSc, rcode, ROW_COUNT))

   lng_InsurPurchase_ID = 1
   lng_DOC_NO = 1
   lng_DOC_DATE = 1
   lng_Company = 1
   lng_Status = 1

   For i = 0 To RowCount - 1
      pData(COL.ORDER_NO) = i + 1
      pData(COL.doc_no) = Trim$(GetParam(out_DOC_NO, lng_DOC_NO, blnEOF))
      pData(COL.DOC_DATE) = modDate.ThaiDate(Trim$(GetParam(out_DOC_DATE, lng_DOC_DATE, blnEOF)))
      pData(COL.Company) = Trim$(GetParam(out_Company, lng_Company, blnEOF))
      sStatus = Trim$(GetParam(out_Status, lng_Status, blnEOF))
      If sStatus = "N" Then
         pData(COL.Status) = "ยังไม่ปรับปรุงการซื้อกรมธรรม์"
      Else
         pData(COL.Status) = "ปรับปรุงการซื้อกรมธรรม์"
      End If
      pData(COL.InsurPurchase_ID) = Trim$(GetParam(out_InsurPurchase_ID, lng_InsurPurchase_ID, blnEOF))
      mCArray.Add pData
   Next i

   mCGridEx.Rebind
   LoadData = True
   cmdSelect.enabled = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

'================================== EVENT ======================================

Private Sub Form_Load()
On Error GoTo ErrHandle

   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Me.Caption = TITLE_NAME & " [" & SCREEN_ID & "]"
   
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   
   Call InitForm_Style(Me, True, True)
   Call initGrid
   
   cmdDate.Picture = LoadResPicture("CALENDAR", 0)
   cmdSelect.enabled = False
   mskEquip.Mask = GetDohMask
   mCancel = True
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

   Set mLock = Nothing
   Set mCGridEx = Nothing
   Set mCArray = Nothing
   Set frmEMSS170 = Nothing
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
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
   Call SelectData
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
Private Function SelectData()
On Error GoTo ErrHandle

   If mCArray Is Nothing Then GoTo BEFORE_EXIT
   If mCArray.ItemCount <= 0 Then GoTo BEFORE_EXIT

   ID = mCArray(grdData.row, COL.InsurPurchase_ID)
   num = mCArray(grdData.row, COL.doc_no)

   mCancel = False
   Me.Hide
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectData")
   Err.Raise gErrhandler.LastErrNo, "SelectData", gErrhandler.LastErrMsg
End Function
'======================================= BUTTON ================================

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   
   mCancel = True
   Me.Hide
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClear_Click()
On Error GoTo ErrHandle

   Dim obj As control
   For Each obj In Me
       If (TypeOf obj Is SmartTextBox) Then
           obj.Text = ""
       End If
       If (TypeOf obj Is MaskEdBox) Then
           obj.Text = ClearMskEd(obj)
       End If
   Next obj
   
   Call ClearGrid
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
Private Function ClearGrid()
On Error GoTo ErrHandle
      
   If mCArray.ItemCount <= 0 Then GoTo BEFORE_EXIT
   mCArray.Clear
   mCGridEx.Rebind
   cmdSelect.enabled = False
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Function
Private Sub cmdDate_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDate)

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

Private Sub cmdEquip_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim frm As frmEMSS128
   Set frm = New frmEMSS128
   
   Load frm
   frm.Show vbModal
   If frm.SelectCancel Then GoTo BEFORE_EXIT
   mskEquip.Text = frm.DOH_NO

BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEquip_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSelect_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call SelectData
   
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

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not LoadData Then GoTo BEFORE_EXIT
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtSearch_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub lblDoc_NO_Click()

End Sub

Private Sub mskDate_Change()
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

Private Sub mskEquip_Change()
On Error GoTo ErrHandle
   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskEquip_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDoc_NO_Change()
On Error GoTo ErrHandle
   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDoc_NO_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtLicense_Change()
On Error GoTo ErrHandle
   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtLicense_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
