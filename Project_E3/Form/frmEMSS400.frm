VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS400 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "รายการงานค้างดำเนินการ [EMSS400]"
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
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10300
      TabIndex        =   6
      Top             =   6600
      Width           =   1335
   End
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   120
      TabIndex        =   5
      Top             =   6600
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   6495
      Left            =   90
      TabIndex        =   0
      Top             =   90
      Width           =   11625
      Begin EMS.SmartTextBox txtCode 
         Height          =   315
         Left            =   1845
         TabIndex        =   1
         TabStop         =   0   'False
         Top             =   45
         Width           =   690
         _ExtentX        =   1217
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
      Begin GridEX20.GridEX grdData 
         Height          =   6045
         Left            =   45
         TabIndex        =   2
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
         FormatStyle(1)  =   "frmEMSS400.frx":0000
         FormatStyle(2)  =   "frmEMSS400.frx":015C
         FormatStyle(3)  =   "frmEMSS400.frx":020C
         FormatStyle(4)  =   "frmEMSS400.frx":02C0
         FormatStyle(5)  =   "frmEMSS400.frx":0398
         FormatStyle(6)  =   "frmEMSS400.frx":0450
         FormatStyle(7)  =   "frmEMSS400.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmEMSS400.frx":0550
      End
      Begin EMS.SmartTextBox txtName 
         Height          =   315
         Left            =   2580
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   45
         Width           =   3675
         _ExtentX        =   6482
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
      Begin VB.Label lblORG 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ศูนย์เครื่องจักรกล"
         Height          =   195
         Left            =   540
         TabIndex        =   4
         Top             =   105
         Width           =   1260
      End
   End
End
Attribute VB_Name = "frmEMSS400"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmEMSS400"
Private Const TITLE_NAME = "รายการงานค้างดำเนินการ"

Private mLock As clsLockUI
Private mCGridEx As CGridEX
Private mCArray As CGrdArray
Private mFromMenu As Boolean
Private mScreenNo As String

Private Enum COL
    C_DOC_ID = 0
    C_FLAG_FOR_JOB
    C_DOC_TYPE
    C_DOC_DESC
    C_DOC_DATE
    C_DOC_NO
    C_DOH_NO
    C_ORDER_NO2
    C_COUNT
End Enum

'==================================== SUB PROGRAM ==============================
Public Property Let pFromMenu(Val As Boolean)
   mFromMenu = Val
End Property

Public Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim cls As clsPipeData
Dim i As Integer
Dim pData() As String
Dim DohNo As String
   cmdSelect.Enabled = False
   mCArray.Clear
   If Not E4_LstWarning(pSASD, rcode, gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   RowCount = Val(SASDGetValue(gSASc, rcode, "ROW_COUNT"))
   Set cls = New clsPipeData
   If Not cls.init(gSASc, ColumnPipe, RowCount, COL.C_COUNT, rcode) Then GoTo BEFORE_EXIT
   
   Call cls.SetValue(COL.C_DOC_ID, "DOC_ID")
   Call cls.SetValue(COL.C_FLAG_FOR_JOB, "FLAG_FOR_JOB")
   Call cls.SetValue(COL.C_DOC_TYPE, "DOC_TYPE")
   Call cls.SetValue(COL.C_DOC_DESC, "DOC_DESC")
   Call cls.SetValue(COL.C_DOC_DATE, "DOC_DATE")
   Call cls.SetValue(COL.C_DOC_NO, "DOC_NO")
   Call cls.SetValue(COL.C_ORDER_NO2, "ORDER_NO2")
  
   For i = 1 To RowCount
      ReDim pData(0 To COL.C_COUNT) As String
      pData(COL.C_DOC_ID) = cls.GetValue(COL.C_DOC_ID)
      pData(COL.C_FLAG_FOR_JOB) = cls.GetValue(COL.C_FLAG_FOR_JOB)
      pData(COL.C_DOC_TYPE) = cls.GetValue(COL.C_DOC_TYPE)
      pData(COL.C_DOC_DESC) = cls.GetValue(COL.C_DOC_DESC)
      pData(COL.C_DOC_DATE) = ThaiDate(cls.GetValue(COL.C_DOC_DATE))
      pData(COL.C_DOC_NO) = cls.GetValue(COL.C_DOC_NO)
      DohNo = cls.GetValue(COL.C_DOH_NO)
      If DohNo <> "" Then
        pData(COL.C_DOH_NO) = Format_Machine(DohNo)
      Else
        pData(COL.C_DOH_NO) = ""
      End If
      pData(COL.C_ORDER_NO2) = cls.GetValue(COL.C_ORDER_NO2)
      mCArray.Add pData
   Next i
   cmdSelect.Enabled = True
   
BEFORE_EXIT:
   mCGridEx.Rebind
   Set cls = Nothing
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Set cls = Nothing
   Call CallSASDFree(gSASc, pSASD, rcode)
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
   Set mCArray = New CGrdArray

   Call Grid_Init_Default(grdData, True, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสอ้างอิงเอกสาร", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสระบบงาน", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทเอกสาร", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายละเอียด", 7, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่เอกสาร", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เอกสาร", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 4, jgexAlignCenter)

   m_TotalWidth = 18
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 400)
   Call mCArray.init(COL.C_COUNT)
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

Private Sub grdData_DblClick()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If mCArray.ItemCount <= 0 Then GoTo BEFORE_EXIT
   If grdData.row < 1 Then GoTo BEFORE_EXIT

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

   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set mCGridEx = New CGridEX
   Set mCArray = New CGrdArray

   mScreenNo = SCREENNO(MODULE_NAME) & "-" & gCurrBudgetEquipType
   
   Call InitForm_Style(Me, True, True)
   Call initGrid
   Call LoadData

   txtCode.Text = gUser.Org_Code & "-" & gUser.Org_SubCode
   txtName.Text = gUser.ORG_NAME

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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCGridEx = Nothing
   Set mCArray = Nothing
   Set frmEMSS400 = Nothing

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

   If mFromMenu Then
      Unload Me
      GoTo BEFORE_EXIT
   End If
   
   Call Openform_Child(frmMainMenu, , True)
   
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
   
'   cmdSelect.Enabled = False
   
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

Private Function SelectData()
On Error GoTo ErrHandle

   Dim iRow As Long

   Dim sDocId As String
   Dim sDocNo As String
   Dim sFlagForJob As String
   Dim sDocType As String
   Dim sOrderNo2 As String
   Dim sBDYear As String
   Dim sMonth As String
   Dim mScreen As String
   
   Dim clsRpt As clsReport
   
   iRow = grdData.RowIndex(grdData.row)
   
   sDocId = mCArray(iRow, COL.C_DOC_ID)
   sDocNo = mCArray(iRow, COL.C_DOC_NO)
   sFlagForJob = mCArray(iRow, COL.C_FLAG_FOR_JOB)
   sDocType = mCArray(iRow, COL.C_DOC_TYPE)
   sOrderNo2 = mCArray(iRow, COL.C_ORDER_NO2)
   If Trim$(sOrderNo2) <> "" And Len(sOrderNo2) = 6 Then
      sBDYear = Left$(sOrderNo2, 4)
      sMonth = Right$(sOrderNo2, 2)
   End If
   
   If sFlagForJob = "L" Then
        mScreen = "EMSM30" & "-" & gCurrBudgetEquipType
        SystemCode = CONST_SYSTEM_CODE_E3
        gFlagForJob = FLAG_FOR_JOB_LUBRICATE_FLAG
   Else
        mScreen = "EMSM40" & "-" & gCurrBudgetEquipType
        SystemCode = CONST_SYSTEM_CODE_E4
        gFlagForJob = FLAG_FOR_JOB_REPAIR_FLAG
   End If
   
   Dim frm As Form

    'EA2 = บันทึกงานซ่อม หรือ บริการส่วนเอกชน (frmEMSS423)
    'P68 = ตารางการบำรุงรักษาและบริการหล่อลื่น (frmEMSS332)
    'PET = รายละเอียดใบรับ - จ่ายน้ำมัน (frmEMSS352)
    'P45 = ใบสั่งงานและบันทึกการซ่อม (frmEMSS422)
    'P61 = ใบรายงานขอซ่อมเครื่องจักรกล / ยานพาหนะ / อุปกรณ์ (frmEMSS421)
    'EXS = สรุปค่าใช้จ่ายการซ่อมประจำเดือน (EMSS512)

   Select Case mCArray(grdData.row, COL.C_DOC_TYPE)
      Case "EA2"   ' บันทึกงานซ่อม หรือ บริการส่วนเอกชน
          If Not CheckScreenPermission(mScreen, "EMSS323" & "-" & gCurrBudgetEquipType) Then
            GoTo BEFORE_EXIT
         End If

         If Not CheckScreenPermission("EMSS323" & "-" & gCurrBudgetEquipType, "SEARCH", "ค้นหา") Then
            GoTo BEFORE_EXIT
         End If

         Set frm = New frmEMSS423
         frm.SetScreenMode = sFlagForJob
         frm.SetServicePrivateID = sDocId
         frm.SetIsWarning = True
         frm.SetFromMenu = mFromMenu
         
      Case "P68"    'ตารางการบำรุงรักษาและบริการหล่อลื่น
          If Not CheckScreenPermission(mScreen, "EMSS332" & "-" & gCurrBudgetEquipType) Then
            GoTo BEFORE_EXIT
         End If

         If Not CheckScreenPermission("EMSS332" & "-" & gCurrBudgetEquipType, "SEARCH", "ค้นหา") Then
            GoTo BEFORE_EXIT
         End If

         Set frm = New frmEMSS332
         frm.ServiceTableID = sDocId
         frm.GetDataOnload = True
         frm.SetIsWarning = True
         frm.SetFromMenu = mFromMenu
         
      Case "PET"  'รายละเอียดใบรับ - จ่ายน้ำมัน
                  
         If Not CheckScreenPermission(mScreen, "EMSS351" & "-" & gCurrBudgetEquipType) Then
            GoTo BEFORE_EXIT
         End If
         
         If Not CheckScreenPermission("EMSS351" & "-" & gCurrBudgetEquipType, "EMSS352-" & gCurrBudgetEquipType) Then
            GoTo BEFORE_EXIT
         End If
         
         If Not CheckScreenPermission("EMSS352-" & gCurrBudgetEquipType, "SEARCH", "ค้นหา") Then
            GoTo BEFORE_EXIT
         End If

         Set frm = New frmEMSS352
         frm.PetrolControlID = sDocId
         frm.SetIsWarning = True
         frm.SetFromMenu = mFromMenu
         
      Case "P45"  'ใบสั่งงานและบันทึกการซ่อม(frmEMSS422)
      
         If Not CheckScreenPermission(mScreen, "EMSS422" & "-" & gCurrBudgetEquipType) Then
            GoTo BEFORE_EXIT
         End If
         
         If Not CheckScreenPermission("EMSS422" & "-" & gCurrBudgetEquipType, "SEARCH", "ค้นหา") Then
            GoTo BEFORE_EXIT
         End If

         Set frm = New frmEMSS422
         frm.SetRepairOrderID = sDocId
         frm.SetIsWarning = True
         frm.SetFromMenu = mFromMenu
         
      Case "P61"   'ใบรายงานขอซ่อมเครื่องจักรกล / ยานพาหนะ / อุปกรณ์
         If Not CheckScreenPermission(mScreen, "EMSS421" & "-" & gCurrBudgetEquipType) Then
            GoTo BEFORE_EXIT
         End If
         
         If Not CheckScreenPermission("EMSS421" & "-" & gCurrBudgetEquipType, "SEARCH", "ค้นหา") Then
            GoTo BEFORE_EXIT
         End If

         Set frm = New frmEMSS421
         frm.SetRepairReqID = sDocId
         frm.SetIsWarning = True
         frm.SetFromMenu = mFromMenu
         
      Case "EXS"  'สรุปค่าใช้จ่ายการซ่อมประจำเดือน (EMSS512) (เคยสรุปแล้ว)
         If Not CheckScreenPermission(mScreen, "EMSS512" & "-" & gCurrBudgetEquipType) Then
            GoTo BEFORE_EXIT
         End If
         
         If Not CheckScreenPermission("EMSS512" & "-" & gCurrBudgetEquipType, "SEARCH", "ค้นหา") Then
            GoTo BEFORE_EXIT
         End If

         Set frm = New frmEMSS512
         frm.SetSumID = sDocId
         frm.SetIsWarning = True
         frm.SetFromMenu = mFromMenu
      
      Case "EXI"  'สรุปค่าใช้จ่ายการซ่อมประจำเดือน (EMSS512)  (ยังไม่เคยสรุป)
         If Not CheckScreenPermission(mScreen, "EMSS512" & "-" & gCurrBudgetEquipType) Then
            GoTo BEFORE_EXIT
         End If
         
         If Not CheckScreenPermission("EMSS512" & "-" & gCurrBudgetEquipType, "EXP_SUM", "ประมวลผล") Then
            GoTo BEFORE_EXIT
         End If

         Set frm = New frmEMSS512
         'frm.SetSumID = sDocId
         frm.SetInput(gUser.ORG_ID, gUser.ORG_FULLCODE, sMonth) = sBDYear
         frm.SetIsWarning = True
         frm.SetFromMenu = mFromMenu
         
      End Select
   
   If Not frm Is Nothing Then
      Call Openform_Child(frm, , True)
   End If
   
BEFORE_EXIT:
   Unload Me
   Set clsRpt = Nothing
   Exit Function
ErrHandle:
   Set clsRpt = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "SelectData")
   err.Raise gErrhandler.LastErrNo, "SelectData", gErrhandler.LastErrMsg
End Function

