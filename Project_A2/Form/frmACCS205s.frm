VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS205s 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาข้อมูลการปิดใบแจ้งหนี้ค่าเช่า (กรณียังชำระไม่ครบ) [ACCS205s]"
   ClientHeight    =   5490
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   9570
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5490
   ScaleWidth      =   9570
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   5700
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   9555
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   1440
         Left            =   120
         TabIndex        =   3
         Top             =   60
         Width           =   9345
         Begin EMS.SmartTextBox txtYear 
            Height          =   315
            Left            =   1920
            TabIndex        =   21
            Top             =   270
            Width           =   705
            _extentx        =   1244
            _extenty        =   556
            alignment       =   2
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            maxvalue        =   0
            maxlength       =   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS205s.frx":0000
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   1
            Left            =   6150
            Style           =   1  'Graphical
            TabIndex        =   16
            TabStop         =   0   'False
            Top             =   630
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   0
            Left            =   3030
            Style           =   1  'Graphical
            TabIndex        =   15
            TabStop         =   0   'False
            Top             =   630
            Width           =   375
         End
         Begin VB.ComboBox cboRenter 
            Height          =   315
            Left            =   1920
            Style           =   2  'Dropdown List
            TabIndex        =   13
            Top             =   990
            Width           =   1740
         End
         Begin EMS.SmartTextBox txtRenterCode 
            Height          =   315
            Left            =   3660
            TabIndex        =   10
            Top             =   990
            Width           =   660
            _extentx        =   1164
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   16777215
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS205s.frx":002C
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   375
            Left            =   7995
            TabIndex        =   6
            Top             =   240
            Width           =   1215
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   375
            Left            =   7995
            TabIndex        =   5
            Top             =   660
            Width           =   1215
         End
         Begin VB.CommandButton cmdRenter 
            Caption         =   "..."
            Height          =   315
            Left            =   4320
            TabIndex        =   4
            TabStop         =   0   'False
            Top             =   990
            Width           =   375
         End
         Begin EMS.SmartTextBox txtRenterName 
            Height          =   315
            Left            =   4725
            TabIndex        =   7
            TabStop         =   0   'False
            Top             =   990
            Width           =   3195
            _extentx        =   5636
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
            textfont        =   "frmACCS205s.frx":0058
         End
         Begin EMS.SmartTextBox txtDocNo 
            Height          =   315
            Left            =   5040
            TabIndex        =   11
            Top             =   270
            Width           =   1725
            _extentx        =   3043
            _extenty        =   556
            alignment       =   2
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            maxvalue        =   0
            maxlength       =   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS205s.frx":0084
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   1
            Left            =   5040
            TabIndex        =   17
            Top             =   630
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            AllowPrompt     =   -1  'True
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   0
            Left            =   1920
            TabIndex        =   18
            Top             =   630
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            AllowPrompt     =   -1  'True
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin VB.Label Label8 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่ปิดใบแจ้งหนี้"
            Height          =   195
            Left            =   600
            TabIndex        =   20
            Top             =   690
            Width           =   1230
         End
         Begin VB.Label lblEndDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ถึงวันที่"
            Height          =   195
            Left            =   4470
            TabIndex        =   19
            Top             =   690
            Width           =   495
         End
         Begin VB.Label lblYear 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ค่าเช่าประจำปีงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   90
            TabIndex        =   14
            Top             =   330
            Width           =   1740
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ใบแจ้งหนี้ / เพิ่มหนี้เลขที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3210
            TabIndex        =   12
            Top             =   330
            Width           =   1755
         End
         Begin VB.Label lblLocation 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ผู้เช่า"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1470
            TabIndex        =   8
            Top             =   1050
            Width           =   360
         End
      End
      Begin VB.CommandButton cmdSelect 
         Caption         =   "เลือก"
         Height          =   375
         Left            =   120
         TabIndex        =   2
         Top             =   5040
         Width           =   1335
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "ปิด"
         Height          =   375
         Left            =   8160
         TabIndex        =   1
         Top             =   5040
         Width           =   1335
      End
      Begin GridEX20.GridEX grdData 
         Height          =   3450
         Left            =   120
         TabIndex        =   9
         Top             =   1545
         Width           =   9375
         _ExtentX        =   16536
         _ExtentY        =   6085
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         PreviewRowLines =   3
         TabKeyBehavior  =   1
         HeaderStyle     =   2
         MethodHoldFields=   -1  'True
         SelectionStyle  =   1
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         ItemCount       =   1
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmACCS205s.frx":00B0
         FormatStyle(2)  =   "frmACCS205s.frx":020C
         FormatStyle(3)  =   "frmACCS205s.frx":02BC
         FormatStyle(4)  =   "frmACCS205s.frx":0370
         FormatStyle(5)  =   "frmACCS205s.frx":0448
         FormatStyle(6)  =   "frmACCS205s.frx":0500
         FormatStyle(7)  =   "frmACCS205s.frx":05E0
         ImageCount      =   0
         PrinterProperties=   "frmACCS205s.frx":0600
      End
   End
End
Attribute VB_Name = "frmACCS205s"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmACCS205s"
Private Const SCREEN_ID = "ACCS205s"
Private Const TITLE_NAME = " ค้นหาข้อมูลการปิดใบแจ้งหนี้ค่าเช่า (กรณียังชำระไม่ครบ)"

Private Const ORG_CENTER As String = "Y"
Private Const NOT_ORG_CENTER As String = "N"

Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Private mLock As ClsLockUI
Private m_CANCEL As Boolean
Private m_BUDGET_YEAR As String
Private m_DOC_NO As String
Private m_CLOSE_INV_ID As String

Private Enum COL
   C_NO
   C_RENTER_CODE
   C_RENTER_FIRST_NAME
   C_DOC_DATE
   C_DOC_NO
   C_CLOSE_DATE
   C_CLOSE_DOC_NO
   C_CLOSE_DOC_DATE
   C_RECORDER_NAME
   C_CLOSE_INV_ID
   C_RENTER_LAST_NAME
   C_RENTER_TITLE_NAME
   C_COUNT
End Enum

Public Property Let P_IN_BUDGET_YEAR(pValue As String)
   m_BUDGET_YEAR = pValue
End Property

Public Property Get P_SELECT_CANCEL() As Boolean
   P_SELECT_CANCEL = m_CANCEL
End Property

Public Property Get P_BUDGET_YEAR() As String
   P_BUDGET_YEAR = m_BUDGET_YEAR
End Property

Public Property Get P_DOC_NO() As String
   P_DOC_NO = m_DOC_NO
End Property

Public Property Get P_CLOSE_ID() As String
   P_CLOSE_ID = m_CLOSE_INV_ID
End Property

'================================= Sub Program =================================

Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub ClearCondition()
On Error GoTo ErrHandle

   txtYear.Text = gUser.Default_Budget_Year
   txtDocNo.Text = ""
   mskDate(0).Text = gConstMskDate
   mskDate(1).Text = gConstMskDate
   cboRenter.listindex = 4
   txtRenterCode.Text = ""
   txtRenterCode.tag = ""
   txtRenterName.Text = ""
   txtRenterCode.Enabled = False
   txtRenterName.Enabled = False
   cmdRenter.Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearCondition")
   err.Raise gErrhandler.LastErrNo, "ClearCondition", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle

   If grdData.RowCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
   cmdSelect.Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Sub SetProperty()
On Error GoTo ErrHandle

   txtYear.Enabled = True
   txtYear.TabStop = True
   txtYear.alignment = vbCenter
   txtYear.InputStyle = eNumberOnly
   txtYear.MaxLength = 4
   txtYear.MaxValue = 0
   
   txtDocNo.Enabled = True
   txtDocNo.TabStop = True
   txtDocNo.alignment = vbLeftJustify
   txtDocNo.InputStyle = eNormal
   txtDocNo.MaxLength = 40
   txtDocNo.MaxValue = 0
   
   mskDate(0).Enabled = True
   mskDate(0).TabStop = True
   cmdDate(0).TabStop = True
   
   mskDate(1).Enabled = True
   mskDate(1).TabStop = True
   cmdDate(1).TabStop = True
   
   cboRenter.Enabled = True
   cboRenter.TabStop = True
   
   txtRenterCode.Enabled = True
   txtRenterCode.TabStop = True
   txtRenterCode.alignment = vbCenter
   txtRenterCode.InputStyle = eNormal
   txtRenterCode.MaxLength = 5
   txtRenterCode.MaxValue = 0
   
   cmdRenter.TabStop = True
   
   cmdSearch.TabStop = True
   cmdClear.TabStop = True
   cmdSelect.TabStop = True
   cmdExit.TabStop = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetPeoperty")
   err.Raise gErrhandler.LastErrNo, "SetPeoperty", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabindex()
On Error GoTo ErrHandle

   Dim Index As Integer
   
   Index = 0
   txtYear.TabIndex = Index
   Index = Index + 1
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
   cboRenter.TabIndex = Index
   Index = Index + 1
   txtRenterCode.TabIndex = Index
   Index = Index + 1
   cmdRenter.TabIndex = Index
   Index = Index + 1
   cmdSearch.TabIndex = Index
   Index = Index + 1
   cmdClear.TabIndex = Index
   Index = Index + 1
   grdData.TabIndex = Index
   Index = Index + 1
   cmdSelect.TabIndex = Index
   Index = Index + 1
   cmdExit.TabIndex = Index

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabindex")
   err.Raise gErrhandler.LastErrNo, "SetTabindex", gErrhandler.LastErrMsg
End Sub

Private Sub InitData()
On Error GoTo ErrHandle

   Call InitForm_Style(Me, True, True, True)
   
   m_CANCEL = True
   
   If Len(m_BUDGET_YEAR) = 4 Then
      txtYear.Text = m_BUDGET_YEAR
   End If
   
   mskDate(0).Mask = gConstMskDateFormat
   mskDate(1).Mask = gConstMskDateFormat
   
   cmdDate(0).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(1).Picture = LoadResPicture("CALENDAR", 0)
   
   cboRenter.Clear
   cboRenter.AddItem RENTER_TYPE_DESC_A
   cboRenter.AddItem RENTER_TYPE_DESC_B
   cboRenter.AddItem RENTER_TYPE_DESC_C
   cboRenter.AddItem RENTER_TYPE_DESC_D
   cboRenter.AddItem "ทั้งหมด"
   cboRenter.listindex = 4

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitData")
   err.Raise gErrhandler.LastErrNo, "InitData", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสผู้เช่า", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้เช่า", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่แจ้งหนี้", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ใบแจ้งหนี้เลขที่", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่บันทึกปิดใบแจ้งหนี้", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่หนังสืออ้างอิงการปิด", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่หนังสืออ้างอิงการปิด", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อผู้บันทึกปิด", 4, jgexAlignLeft)
   
   m_TotalWidth = 14
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   Call mCArray.Init(COL.C_COUNT)
   
   Call mCGridEX.InitObject(grdData, mCArray, , False)

   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False
   
   Dim eERR As Enum_ErrorType
   Dim cls As clsRenter
   Set cls = New clsRenter
   
   If Not AccValidate_BudgetYear(txtYear.Text, lblYear.Caption, True) Then
      mLock.UnlockUI
      If txtYear.Visible And txtYear.Enabled Then
         txtYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date_FromTo_Ex(mskDate(0), mskDate(1), "วันที่ปิดใบแจ้งหนี้", "วันที่ปิดใบแจ้งหนี้ถึง", False, False, False, eERR) Then
      mLock.UnlockUI
      If eERR = ERR_TYPE_FROM Then
         If mskDate(0).Visible And mskDate(0).Enabled Then
            mskDate(0).SetFocus
         End If
      Else
         If mskDate(1).Visible And mskDate(1).Enabled Then
            mskDate(1).SetFocus
         End If
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Renter_Ex(cboRenter, txtRenterCode, txtRenterName, "ผู้เช่า", cls, , False) Then
      mLock.UnlockUI
      If txtRenterCode.Visible And txtRenterCode.Enabled Then
         txtRenterCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   ValidateData = True

BEFORE_EXIT:
   Set cls = Nothing
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function LoadData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim pData(COL.C_COUNT) As String
   Dim i As Long
   Dim cls As clsPipeData
   
   Dim sBUDGET_YEAR As String
   Dim sDOC_NO As String
   Dim sRENTER_TYPE As String
   Dim sRENTER_ID As String
   Dim sCLOSE_DATE_FROM As String
   Dim sCLOSE_DATE_TO As String
   Dim sORG_CENTER As String
   Dim sORG_ID As String


   LoadData = False
   
   sBUDGET_YEAR = txtYear.Text
   sDOC_NO = txtDocNo.Text
   sRENTER_TYPE = GetCboRenterTypeCode(cboRenter)
   sRENTER_ID = txtRenterCode.tag
   sCLOSE_DATE_FROM = DateDMY2YMD(mskDate(0).Text)
   sCLOSE_DATE_TO = DateDMY2YMD(mskDate(1).Text)
   
   sORG_ID = gUser.ORG_ID
   
   If gUser.IsOrgCenter Then
      sORG_CENTER = ORG_CENTER
   Else
      sORG_CENTER = NOT_ORG_CENTER
   End If
        
   mCArray.Clear
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBUDGET_YEAR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", sORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CENTER", sORG_CENTER) Then GoTo BEFORE_EXIT
   
   If sDOC_NO <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", sDOC_NO) Then GoTo BEFORE_EXIT
   End If
   
   If sRENTER_TYPE <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "RENTER_TYPE", sRENTER_TYPE) Then GoTo BEFORE_EXIT
   End If
   
   If sRENTER_ID <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "RENTER_ID", sRENTER_ID) Then GoTo BEFORE_EXIT
   End If
   
   If sCLOSE_DATE_FROM <> gConstMskDate Then
      If Not SASDAddVar(gSaSc, pSASD, "CLOSE_DATE_FROM", sCLOSE_DATE_FROM) Then GoTo BEFORE_EXIT
   End If
   
   If sCLOSE_DATE_TO <> gConstMskDate Then
      If Not SASDAddVar(gSaSc, pSASD, "CLOSE_DATE_TO", sCLOSE_DATE_TO) Then GoTo BEFORE_EXIT
   End If

   If Not modUtil.CallService(gSaSc, "A2_LstCloseInvoice", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   RowCount = val(SASDGetValue(gSaSc, rcode, row_count))
   
   Set cls = New clsPipeData
   If Not cls.Init(gSaSc, columnpipe, RowCount, COL.C_COUNT, rcode) Then
      GoTo BEFORE_EXIT
   End If
   
   Call cls.SetValue(COL.C_RENTER_CODE, "RENTER_CODE")
   Call cls.SetValue(COL.C_RENTER_FIRST_NAME, "RENTER_FIRST_NAME")
   Call cls.SetValue(COL.C_DOC_DATE, "DOC_DATE")
   Call cls.SetValue(COL.C_DOC_NO, "DOC_NO")
   Call cls.SetValue(COL.C_CLOSE_DATE, "CLOSE_DATE")
   Call cls.SetValue(COL.C_CLOSE_DOC_NO, "CLOSE_DOC_NO")
   Call cls.SetValue(COL.C_CLOSE_DOC_DATE, "CLOSE_DOC_DATE")
   Call cls.SetValue(COL.C_RECORDER_NAME, "RECORDER_NAME")
   Call cls.SetValue(COL.C_CLOSE_INV_ID, "CLOSE_INV_ID")
   Call cls.SetValue(COL.C_RENTER_LAST_NAME, "RENTER_LAST_NAME")
   Call cls.SetValue(COL.C_RENTER_TITLE_NAME, "RENTER_TITLE_NAME")
   
   For i = 0 To RowCount - 1
      pData(COL.C_NO) = i + 1
      pData(COL.C_RENTER_CODE) = cls.GetValue(COL.C_RENTER_CODE)
      pData(COL.C_RENTER_FIRST_NAME) = cls.GetValue(COL.C_RENTER_FIRST_NAME)
      pData(COL.C_DOC_DATE) = ThaiDate(cls.GetValue(COL.C_DOC_DATE))
      pData(COL.C_DOC_NO) = cls.GetValue(COL.C_DOC_NO)
      pData(COL.C_CLOSE_DATE) = ThaiDate(cls.GetValue(COL.C_CLOSE_DATE))
      pData(COL.C_CLOSE_DOC_NO) = cls.GetValue(COL.C_CLOSE_DOC_NO)
      pData(COL.C_CLOSE_DOC_DATE) = ThaiDate(cls.GetValue(COL.C_CLOSE_DOC_DATE))
      pData(COL.C_RECORDER_NAME) = cls.GetValue(COL.C_RECORDER_NAME)
      pData(COL.C_CLOSE_INV_ID) = cls.GetValue(COL.C_CLOSE_INV_ID)
      pData(COL.C_RENTER_LAST_NAME) = cls.GetValue(COL.C_RENTER_LAST_NAME)
      pData(COL.C_RENTER_TITLE_NAME) = cls.GetValue(COL.C_RENTER_TITLE_NAME)
      
      mCArray.Add pData
   Next i
   
   LoadData = True

BEFORE_EXIT:
   mCGridEX.Rebind
   Set cls = Nothing
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub SelectData()
On Error GoTo ErrHandle

   If Not grdData.Row > 0 Then
      GoTo BEFORE_EXIT
   End If
   
   m_BUDGET_YEAR = txtYear.Text
   m_DOC_NO = mCArray(grdData.Row, COL.C_CLOSE_DOC_NO)
   m_CLOSE_INV_ID = mCArray(grdData.Row, COL.C_CLOSE_INV_ID)
   m_CANCEL = False
   
   Call DoExit

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectData")
   err.Raise gErrhandler.LastErrNo, "SelectData", gErrhandler.LastErrMsg
End Sub

Private Sub cboRenter_Click()
On Error GoTo ErrHandle

   Call ClearGrid
   
    If cboRenter.listindex = 4 Then
         txtRenterCode.Enabled = False
         txtRenterName.Enabled = False
         cmdRenter.Enabled = False
   Else
         txtRenterCode.Enabled = True
         txtRenterName.Enabled = True
         cmdRenter.Enabled = True
   End If
   
   txtRenterCode.tag = ""
   txtRenterCode.Text = ""
   txtRenterName.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboRenter_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClear_Click()
On Error GoTo ErrHandle

   Call ClearCondition
   Call ClearGrid
   
   If txtYear.Visible And txtYear.Enabled Then
      txtYear.SetFocus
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

Private Sub cmdRenter_Click()
On Error GoTo ErrHandle

   Dim cls As clsRenter
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set cls = New clsRenter
   
   If Not OnCmdRenterClick(txtRenterCode, txtRenterName, cboRenter, cls) Then
      GoTo BEFORE_EXIT
   End If
   
   txtRenterCode.tag = cls.gRenterID
   
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdRenter_Click")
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
   
   If Not LoadData Then
      GoTo BEFORE_EXIT
   End If
   
   If grdData.RowCount > 0 Then
      cmdSelect.Enabled = True
      mLock.UnlockUI
      If grdData.Visible And grdData.Enabled Then
         grdData.SetFocus
      End If
   Else
      cmdSelect.Enabled = False
      mLock.UnlockUI
      If txtYear.Visible And txtYear.Enabled Then
         txtYear.SetFocus
      End If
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

'==================================== Event ====================================

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New ClsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call initGrid
   Call SetProperty
   Call SetTabindex
   Call InitData

   Call CenterForm(Me)
    
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   cmdSelect.Enabled = False
   If txtYear.Visible And txtYear.Enabled Then
      txtYear.SetFocus
   End If
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'==================================== Button ====================================

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDate(Index))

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

   Call DoExit

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_DblClick()
On Error GoTo ErrHandle
   
   Call SelectData
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_DblClick")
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

Private Sub txtRenterCode_Change()
On Error GoTo ErrHandle

   Call ClearGrid
   txtRenterCode.tag = ""
   txtRenterName.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRenterCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRenterCode_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtRenterCode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRenterCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRenterCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim cls As clsRenter
   Set cls = New clsRenter

   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   If txtRenterCode.Text = "" Then
      GoTo BEFORE_EXIT
   End If
   
   If Not AccGetRenter(cboRenter, txtRenterCode, txtRenterName, cls) Then
      GoTo BEFORE_EXIT
   End If
   
   txtRenterCode.tag = cls.gRenterID
   
BEFORE_EXIT:
   Set cls = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtRenterCode_KeyPress")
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
