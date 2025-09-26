VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS251 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7260
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11820
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7260
   ScaleWidth      =   11820
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdDetail 
      Caption         =   "รายละเอียด"
      Height          =   375
      Left            =   1500
      TabIndex        =   7
      Top             =   6705
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   6495
      Left            =   90
      TabIndex        =   2
      Top             =   180
      Width           =   11625
      Begin EMS.SmartTextBox txtCode 
         Height          =   315
         Left            =   1845
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   45
         Width           =   690
         _extentx        =   1217
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         enabled         =   0   'False
         maxvalue        =   0
         maxlength       =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmACCS251.frx":0000
      End
      Begin GridEX20.GridEX grdData 
         Height          =   6045
         Left            =   45
         TabIndex        =   3
         Top             =   405
         Width           =   11490
         _ExtentX        =   20267
         _ExtentY        =   10663
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         HideSelection   =   2
         HeaderStyle     =   3
         MethodHoldFields=   -1  'True
         AllowEdit       =   0   'False
         BorderStyle     =   3
         GroupByBoxVisible=   0   'False
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmACCS251.frx":002C
         FormatStyle(2)  =   "frmACCS251.frx":0188
         FormatStyle(3)  =   "frmACCS251.frx":0238
         FormatStyle(4)  =   "frmACCS251.frx":02EC
         FormatStyle(5)  =   "frmACCS251.frx":03C4
         FormatStyle(6)  =   "frmACCS251.frx":047C
         FormatStyle(7)  =   "frmACCS251.frx":055C
         ImageCount      =   0
         PrinterProperties=   "frmACCS251.frx":057C
      End
      Begin EMS.SmartTextBox txtName 
         Height          =   315
         Left            =   2610
         TabIndex        =   6
         TabStop         =   0   'False
         Top             =   45
         Width           =   3435
         _extentx        =   6059
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         enabled         =   0   'False
         maxvalue        =   0
         maxlength       =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmACCS251.frx":0754
      End
      Begin VB.Label lblORG 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ศูนย์เครื่องจักรกล"
         Height          =   195
         Left            =   540
         TabIndex        =   5
         Top             =   45
         Width           =   1260
      End
   End
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   120
      TabIndex        =   1
      Top             =   6705
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   0
      Top             =   6705
      Width           =   1335
   End
End
Attribute VB_Name = "frmACCS251"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmACCS251"
Private Const SCREEN_ID = "ACCS251"
Private Const TITLE_NAME = "รายการงานค้างดำเนินการ"

Private mLock As ClsLockUI
Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Private mfrmMainMenu As Boolean


Private Enum COL
   WARN_TYPE
   BUDGET_YEAR
   WARN_DESC
   WARN_DOC_TYPE
   org_name
   WARN_DOC_NO
   ORG_ID
   org_fullcode
   WARN_ID
   REVENUE_TYPE_ID
   E13_P126_FLAG
   DOH_ID
   count
End Enum

'==================================== SUB PROGRAM ==============================
Public Property Let FrmMainMenu(val As Boolean)
   mfrmMainMenu = val
End Property

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim rowcount As Long
Dim cls As clsPipeData
Dim i As Integer
Dim pData() As String

   cmdSelect.Enabled = False
   mCArray.Clear
   If Not A2_LstWarning(pSASD, rcode) Then GoTo BEFORE_EXIT
   rowcount = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT"))
   Set cls = New clsPipeData
   If Not cls.Init(gSaSc, ColumnPipe, rowcount, COL.count, rcode) Then GoTo BEFORE_EXIT
   
   Call cls.SetValue(COL.WARN_TYPE, "WARN_TYPE")
   Call cls.SetValue(COL.BUDGET_YEAR, "BUDGET_YEAR")
   Call cls.SetValue(COL.WARN_DESC, "WARN_DESC")
   Call cls.SetValue(COL.ORG_ID, "ORG_ID")
   Call cls.SetValue(COL.org_name, "ORG_NAME")
   Call cls.SetValue(COL.WARN_DOC_NO, "WARN_DOC_NO")
   Call cls.SetValue(COL.WARN_DOC_TYPE, "WARN_DOC_TYPE")
   Call cls.SetValue(COL.org_fullcode, "ORG_FULLCODE")
   Call cls.SetValue(COL.WARN_ID, "WARN_ID")
   Call cls.SetValue(COL.REVENUE_TYPE_ID, "REVENUE_TYPE_ID")
   Call cls.SetValue(COL.E13_P126_FLAG, "E13_P126_FLAG")
   Call cls.SetValue(COL.DOH_ID, "DOH_ID")
  
   For i = 1 To rowcount
      ReDim pData(0 To COL.count) As String
      pData(COL.WARN_TYPE) = cls.GetValue(COL.WARN_TYPE)
      pData(COL.BUDGET_YEAR) = cls.GetValue(COL.BUDGET_YEAR)
      pData(COL.WARN_DESC) = cls.GetValue(COL.WARN_DESC)
      pData(COL.WARN_DOC_TYPE) = cls.GetValue(COL.WARN_DOC_TYPE)
      pData(COL.ORG_ID) = cls.GetValue(COL.ORG_ID)
      pData(COL.org_name) = cls.GetValue(COL.org_name)
      pData(COL.WARN_DOC_NO) = cls.GetValue(COL.WARN_DOC_NO)
      pData(COL.org_fullcode) = cls.GetValue(COL.org_fullcode)
      pData(COL.WARN_ID) = cls.GetValue(COL.WARN_ID)
      pData(COL.REVENUE_TYPE_ID) = cls.GetValue(COL.REVENUE_TYPE_ID)
      pData(COL.E13_P126_FLAG) = cls.GetValue(COL.E13_P126_FLAG)
      pData(COL.DOH_ID) = cls.GetValue(COL.DOH_ID)
      mCArray.Add pData
   Next i
   cmdSelect.Enabled = True
BEFORE_EXIT:
   mCGridEx.Rebind
   Set cls = Nothing
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Set cls = Nothing
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

'================================== EVENT GRID ======================================

Private Function initGrid() As Boolean
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, True, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทการแจ้งเตือน", 3, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบประมาณ/ที่แจ้งเรื่อง ", 3, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายละเอียด", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทเอกสารที่ได้รับ", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อหน่วยงานต้นสังกัด หรือ ผู้แจ้ง", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เอกสาร", 3, jgexAlignLeft)

   m_TotalWidth = 18
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 400)
   Call mCArray.Init(COL.count)
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   grdData.AllowEdit = False

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "initGrid")
   err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub cmdDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim errCode As Long
   Dim clsRpt As clsReport
   
   Select Case val(mCArray(grdData.Row, COL.WARN_TYPE))
      Case 20
         Set clsRpt = New clsRptACCR220

      Case 22
         Set clsRpt = New clsRptACCR222
         
   End Select

   Call clsRpt.AddParam(mCArray(grdData.Row, COL.BUDGET_YEAR), "BUDGET_YEAR")
   Call clsRpt.AddParam(mCArray(grdData.Row, COL.ORG_ID), "ORG_ID")

   Load frmPreview
   Set clsRpt.VSPrinter = frmPreview.mSVSP
   '#############  Preview report  ################
   If Not clsRpt.Previews(errCode) Then
      If errCode <> RET_OK Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   '############# show report  ################
   Call Openform_Child(frmPreview, frmMain.hwnd, True)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDetail_Click")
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

   If mCArray.ItemCount <= 0 Then GoTo BEFORE_EXIT
   If grdData.Row < 1 Then GoTo BEFORE_EXIT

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

'================================== EVENT FORM ======================================

Private Sub Form_Load()
On Error GoTo ErrHandle

   Set mLock = New ClsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray

   Call InitForm_Style(Me, True, True)
   Call initGrid
   Call LoadData

   txtCode.Text = gUser.Org_Code & "-" & gUser.Org_SubCode
   txtName.Text = gUser.org_name

   With cmdDetail
      .Visible = False
      .Enabled = False
   End With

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

Private Sub Form_Activate()
On Error GoTo ErrHandle


   frmMain.cStatusBar1.FormNo = SCREEN_ID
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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCGridEx = Nothing
   Set mCArray = Nothing
   Set frmACCS251 = Nothing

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

'======================================= BUTTON ================================

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

   
   If mfrmMainMenu Then
      Unload Me
      GoTo BEFORE_EXIT
   End If
   
   Call Openform_Child(frmACCM201, , True)
   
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

Private Sub cmdSelect_Click()
On Error GoTo ErrHandle
   
   cmdSelect.Enabled = False
   
   Call SelectData

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSelect_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim iRow As Integer
   Dim wType As String
   
   iRow = grdData.RowIndex(grdData.Row)
   wType = mCArray(iRow, COL.WARN_TYPE)
   
   Select Case wType
      Case 20, 22
         cmdSelect.Enabled = False
         With cmdDetail
            .Visible = True
            .Enabled = True
         End With
      Case 21
         cmdSelect.Enabled = False
         With cmdDetail
            .Visible = False
            .Enabled = False
         End With
      Case Else
         cmdSelect.Enabled = True
         With cmdDetail
            .Visible = False
            .Enabled = False
         End With
   End Select
   

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function SelectData()
On Error GoTo ErrHandle

   Dim iRow As Long

   Dim sWarnId As String
   Dim sWarnDocNo As String
   Dim sOrgId As String
   Dim sBudgetYear As String
   Dim sE13Flag As String
   
   Dim clsRpt As clsReport
   
   iRow = grdData.RowIndex(grdData.Row)
   
   sWarnId = mCArray(iRow, COL.WARN_ID)
   sWarnDocNo = mCArray(iRow, COL.WARN_DOC_NO)
   sOrgId = mCArray(iRow, COL.ORG_ID)
   sBudgetYear = mCArray(iRow, COL.BUDGET_YEAR)
   sE13Flag = mCArray(iRow, COL.E13_P126_FLAG)
   
   Dim frm As Form

   '1 : ประมวลผลใบแจ้งหนี้ค่าเช่า
   '2 : ประมวลผลใบเพิ่มหนี้ / ลดหนี้ / แก้ไขรหัสค่าเช่า
   '4 : ดำเนินการขอถอนคืนเงินค่าเช่าเครื่องจักรกล
   '5 : บันทึกรับเงินรายได้
   '6 : บันทึกยืนยันรายได้ค่าเช่ารอถอนคืน
   '7 : บันทึกวงเงินเดบิต
   '8 : ชำระค่าเช่าที่มีใบแจ้งเตือนมา
   '9 : พิจารณาอนุมัติ / ไม่อนุมัติการขอถอนคืนเงิน
   
   'ไปหน้าใบเสร็จ
   '3 : ดำเนินการชำระเงินค่าเช่าเครื่องจักรกล
   '10 : ดำเนินการรับเงินหลักประกันสู้ราคาขายทอดตลาดเครื่องจักร
   '11 : ดำเนินการรับเงินหลักประกันสู้ราคาขายทอดตลาดพัสดุ
   '12 : ดำเนินการรับเงินหลักประกันสู้ราคาขายทอดตลาดครุภัณฑ์
   '13 : ดำเนินการรับเงินหลักประกันสู้ราคาขายทอดตลาดอาคาร / สำนักงาน
   '14 : ดำเนินการรับเงินค่าขายทอดตลาดเครื่องจักร
   '15 : ดำเนินการรับเงินค่าขายทอดตลาดพัสดุ
   '16 : ดำเนินการรับเงินค่าขายทอดตลาดครุภัณฑ์
   '17 : ดำเนินการรับเงินค่าขายทอดตลาดอาคาร / สำนักงาน
   '25 : ดำเนินการออกใบเสร็จรับเงินดอกเบี้ยเงินฝากธนาคาร
   '26: เงินหลักประกันสู้ราคาขายทอดตลาด ครุภัณฑ์สำรวจ
   '27: รับเงินค่าขายทอดตลาด ครุภัณฑ์สำรวจ

   Select Case val(mCArray(grdData.Row, COL.WARN_TYPE))
      Case 1 ': ประมวลผลใบแจ้งหนี้ค่าเช่า
          If Not CheckScreenPermission("ACCM201", "ACCS206") Then
            GoTo BEFORE_EXIT
         End If
         
         If Not CheckScreenPermission("ACCS206", "PROCESS", "ประมวลผล") Then
            GoTo BEFORE_EXIT
         End If
         
         Set frm = New frmACCS207
         frm.pFrom201 = mfrmMainMenu
         frm.pRentOrgId = mCArray(grdData.Row, COL.ORG_ID)
         frm.pRentOrgCode = mCArray(grdData.Row, COL.org_fullcode)
         frm.pRentOrgName = mCArray(grdData.Row, COL.org_name)
         frm.pFrom251 = True
         
      Case 2 'ประมวลผลใบเพิ่มหนี้ / ลดหนี้ / แก้ไขรหัสค่าเช่า
          If Not CheckScreenPermission("ACCM201", "ACCS208") Then
            GoTo BEFORE_EXIT
         End If
         
         If Not CheckScreenPermission("ACCS208", "PROCESS", "ประมวลผล") Then
            GoTo BEFORE_EXIT
         End If
         
         Set frm = New frmACCS209
         frm.pFrom201 = mfrmMainMenu
         frm.pRentOrgId = mCArray(grdData.Row, COL.ORG_ID)
         frm.pRentOrgCode = mCArray(grdData.Row, COL.org_fullcode)
         frm.pRentOrgName = mCArray(grdData.Row, COL.org_name)
         frm.pFrom251 = True
         
      Case 3, 10, 11, 12, 13, 14, 15, 16, 17, 25, 26, 27 'ไปหน้าใบเสร็จ
                  
         If Not CheckScreenPermission("ACCS224", "ADD", "เพิ่ม") Then
            GoTo BEFORE_EXIT
         End If
         
         Set frm = New frmACCS224
         frm.pFrom201 = mfrmMainMenu
         frm.pBudgetYear = mCArray(grdData.Row, COL.BUDGET_YEAR)
         frm.pRefDocNo = mCArray(grdData.Row, COL.WARN_DOC_NO)
         frm.pWarnType = mCArray(grdData.Row, COL.WARN_TYPE)
         frm.pE13Flag = mCArray(grdData.Row, COL.E13_P126_FLAG)
         frm.pWarnId = mCArray(grdData.Row, COL.WARN_ID)
         frm.pFrom251 = True
         frm.pDohID = mCArray(grdData.Row, COL.DOH_ID)
         
         
      Case 4 'ดำเนินการขอถอนคืนเงินค่าเช่าเครื่องจักรกล
         If Not CheckScreenPermission("ACCS216", "ADD", "เพิ่ม") Then
            GoTo BEFORE_EXIT
         End If
         
         Set frm = New frmACCS216
         frm.pRevenueTypeId = mCArray(iRow, COL.REVENUE_TYPE_ID)
         frm.pBudgetYear = mCArray(grdData.Row, COL.BUDGET_YEAR)
         frm.pFrom201 = mfrmMainMenu
         frm.pRefDocID = mCArray(grdData.Row, COL.WARN_ID)
         frm.pRefDocNo = mCArray(grdData.Row, COL.WARN_DOC_NO)
         frm.pFrom251 = True
         frm.pWarnType = "4"
         Load frm
         
      Case 5 'บันทึกรับเงินรายได้

         If Not CheckScreenPermission("ACCS201", "SEARCH", "ค้นหา") Then
            GoTo BEFORE_EXIT
         End If
         
         Set frm = New frmACCS201
         frm.pFrom201 = mfrmMainMenu
         frm.pBudgetYear = mCArray(grdData.Row, COL.BUDGET_YEAR)
         frm.pOrgCode = mCArray(grdData.Row, COL.org_fullcode)
         frm.pFrom251 = True
         Load frm
         
      Case 6 'บันทึกยืนยันรายได้ค่าเช่ารอถอนคืน
         
         If Not CheckScreenPermission("ACCS202", "SEARCH", "ค้นหา") Then
            GoTo BEFORE_EXIT
         End If
         
         Set frm = New frmACCS202
         frm.pFrom201 = mfrmMainMenu
         frm.pBudgetYear = mCArray(grdData.Row, COL.BUDGET_YEAR)
         frm.pOrgCode = mCArray(grdData.Row, COL.org_fullcode)
         frm.pFrom251 = True
         Load frm
         
      Case 7 'บันทึกวงเงินเดบิต
         If Not CheckScreenPermission("ACCS204", "ADD", "เพิ่ม") Then
            GoTo BEFORE_EXIT
         End If
         
         Set frm = New frmACCS204
         frm.pFrom201 = mfrmMainMenu
         frm.pBudgetYear = mCArray(grdData.Row, COL.BUDGET_YEAR)
         frm.pFrom251 = True
         Load frm
         
      Case 8 'ชำระค่าเช่าที่มีใบแจ้งเตือนมา
                 
         If Not CheckScreenPermission("ACCS211", "ADD", "เพิ่ม") Then
            GoTo BEFORE_EXIT
         End If
         
         Set frm = New frmACCS211
         frm.pFrom201 = mfrmMainMenu
         frm.pBudgetYear = mCArray(grdData.Row, COL.BUDGET_YEAR)
         frm.pRefDocNo = Mid$(mCArray(grdData.Row, COL.WARN_DOC_NO), 1, 15)
         frm.pFrom251 = True
      
      Case 9 'พิจารณาอนุมัติ / ไม่อนุมัติการขอถอนคืนเงิน
         
         If Not CheckScreenPermission("ACCS216", "SEARCH", "ค้นหา") Then
            GoTo BEFORE_EXIT
         End If
         
         Set frm = New frmACCS216
         frm.pFrom201 = mfrmMainMenu
         frm.pBudgetYear = mCArray(grdData.Row, COL.BUDGET_YEAR)
         frm.pWD_DOC_NO = mCArray(grdData.Row, COL.WARN_DOC_NO)
         frm.pFrom251 = True
         frm.pWarnType = "9"
         Load frm
   
      Case 18 ' ดำเนินการคืนเงินหลักประกันสู้ราคาขายทอดตลาด
         If Not CheckScreenPermission("ACCS233", "ADD", "เพิ่ม") Then
            GoTo BEFORE_EXIT
         End If
         
         Set frm = New frmACCS233
         frm.pBudgetYear = sBudgetYear
         frm.pOrgID = sOrgId
         frm.pCrtId = sWarnId
         frm.pRcpNo = sWarnDocNo
         frm.pImode = Add
         frm.pFrom201 = mfrmMainMenu
         frm.pFrom251 = True
         
         If Not frm.PrepareFromLstWarning() Then
            GoTo BEFORE_EXIT
         End If
         
         Load frm
            
      Case 19 ' ดำเนินการขอถอนคืนเงินหลักประกันสู้ราคาขายทอดตลาด
         If Not CheckScreenPermission("ACCS216", "ADD", "เพิ่ม") Then
            GoTo BEFORE_EXIT
         End If
         
         Set frm = New frmACCS216
         frm.pRefDocID = sWarnId
         frm.pRefDocNo = sWarnDocNo
         frm.pRevenueTypeId = mCArray(iRow, COL.REVENUE_TYPE_ID)
         frm.pBudgetYear = sBudgetYear
         frm.pOrgID = sOrgId
         frm.pFrom201 = mfrmMainMenu
         frm.pFrom251 = True
         frm.pWarnType = "19"
         
'         If Not frm.PrepareFromLstWarning Then
'            GoTo BEFORE_EXIT
'         End If
         
         Load frm
      Case 20, 21, 22
            Exit Function
      
      Case 23, 24  'แก้ไขข้อมูลการนำส่งเงิน, ส่งข้อมูลให้ส่วนกลาง
         
         If Not CheckScreenPermission("ACCS229", "SEARCH", "ค้นหา") Then
            GoTo BEFORE_EXIT
         End If
         
         Set frm = New frmACCS229
         frm.pFrom201 = mfrmMainMenu
         frm.pSendTreasuryNo = mCArray(grdData.Row, COL.WARN_DOC_NO)
         frm.pFrom251 = True
         Load frm

   End Select
   
   Call Openform_Child(frm, , True)

BEFORE_EXIT:
   Unload Me
   Set clsRpt = Nothing
   Exit Function
ErrHandle:
   Set clsRpt = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "SelectData")
   err.Raise gErrhandler.LastErrNo, "SelectData", gErrhandler.LastErrMsg
End Function
