VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmACCS408 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7875
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   12075
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7875
   ScaleWidth      =   12075
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin EMS.uEMSPrintSearch ctlPrintSearch 
      Height          =   495
      Left            =   30
      TabIndex        =   29
      Top             =   6540
      Width           =   8745
      _ExtentX        =   15425
      _ExtentY        =   873
   End
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   7080
      Top             =   7290
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4875
      Left            =   30
      TabIndex        =   11
      Top             =   1620
      Width           =   11655
      _ExtentX        =   20558
      _ExtentY        =   8599
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      TabKeyBehavior  =   1
      HideSelection   =   2
      HeaderStyle     =   3
      MethodHoldFields=   -1  'True
      AllowEdit       =   0   'False
      BorderStyle     =   2
      GroupByBoxVisible=   0   'False
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmACCS408.frx":0000
      FormatStyle(2)  =   "frmACCS408.frx":015C
      FormatStyle(3)  =   "frmACCS408.frx":020C
      FormatStyle(4)  =   "frmACCS408.frx":02C0
      FormatStyle(5)  =   "frmACCS408.frx":0398
      FormatStyle(6)  =   "frmACCS408.frx":0450
      FormatStyle(7)  =   "frmACCS408.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmACCS408.frx":0550
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   45
      TabIndex        =   28
      Top             =   7290
      Visible         =   0   'False
      Width           =   1230
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10455
      TabIndex        =   12
      Top             =   6660
      Width           =   1230
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1545
      Left            =   30
      TabIndex        =   0
      Top             =   30
      Width           =   11655
      Begin VB.CommandButton cmdDoh 
         Caption         =   "..."
         Height          =   315
         Left            =   3460
         TabIndex        =   22
         Top             =   1040
         Width           =   375
      End
      Begin MSMask.MaskEdBox mskDohNo 
         Height          =   315
         Left            =   2040
         TabIndex        =   21
         Top             =   1040
         Width           =   1395
         _ExtentX        =   2461
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   12
         Mask            =   "##-####-##-#"
         PromptChar      =   "_"
      End
      Begin VB.CommandButton cmdEqTo 
         Caption         =   "..."
         Height          =   315
         Left            =   7040
         TabIndex        =   18
         Top             =   660
         Width           =   375
      End
      Begin EMS.SmartTextBox txtEqFrom 
         Height          =   315
         Left            =   3195
         TabIndex        =   15
         TabStop         =   0   'False
         Top             =   660
         Width           =   2700
         _ExtentX        =   4763
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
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
      Begin VB.CommandButton cmdEqFrom 
         Caption         =   "..."
         Height          =   315
         Left            =   2790
         TabIndex        =   14
         Top             =   660
         Width           =   375
      End
      Begin MSMask.MaskEdBox mskEqcodeFrom 
         Height          =   315
         Left            =   2040
         TabIndex        =   13
         Top             =   660
         Width           =   720
         _ExtentX        =   1270
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   2
         PromptChar      =   "_"
      End
      Begin VB.CommandButton cmdDatePeriod 
         Height          =   315
         Index           =   1
         Left            =   9450
         Style           =   1  'Graphical
         TabIndex        =   4
         Top             =   285
         Width           =   375
      End
      Begin VB.CommandButton cmdDatePeriod 
         Height          =   315
         Index           =   0
         Left            =   7470
         Style           =   1  'Graphical
         TabIndex        =   3
         Top             =   285
         Width           =   375
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   375
         Left            =   10260
         TabIndex        =   2
         Top             =   225
         Width           =   1230
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   375
         Left            =   10260
         TabIndex        =   1
         Top             =   660
         Width           =   1230
      End
      Begin EMS.SmartTextBox txtYear 
         Height          =   315
         Left            =   2040
         TabIndex        =   5
         Top             =   285
         Width           =   720
         _ExtentX        =   1270
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
         InputStyle      =   1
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
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Index           =   0
         Left            =   6300
         TabIndex        =   6
         Top             =   285
         Width           =   1140
         _ExtentX        =   2011
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Index           =   1
         Left            =   8280
         TabIndex        =   7
         Top             =   285
         Width           =   1140
         _ExtentX        =   2011
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtEqTo 
         Height          =   315
         Left            =   7440
         TabIndex        =   17
         TabStop         =   0   'False
         Top             =   660
         Width           =   2700
         _ExtentX        =   4763
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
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
      Begin MSMask.MaskEdBox mskEqcodeTo 
         Height          =   315
         Left            =   6300
         TabIndex        =   19
         Top             =   660
         Width           =   720
         _ExtentX        =   1270
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   2
         PromptChar      =   "_"
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "หมายเลขเครื่องจักรกล"
         Height          =   195
         Left            =   390
         TabIndex        =   23
         Top             =   1100
         Width           =   1560
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "รหัสประเภทเครื่องจักรกล"
         Height          =   195
         Left            =   195
         TabIndex        =   20
         Top             =   720
         Width           =   1755
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึง"
         Height          =   195
         Left            =   6030
         TabIndex        =   16
         Top             =   720
         Width           =   180
      End
      Begin VB.Label Label113 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   1
         Left            =   8040
         TabIndex        =   10
         Top             =   345
         Width           =   180
      End
      Begin VB.Label Label104 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่จำหน่าย"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   1
         Left            =   5325
         TabIndex        =   9
         Top             =   345
         Width           =   885
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ปีงบประมาณ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1080
         TabIndex        =   8
         Top             =   345
         Width           =   870
      End
   End
   Begin VB.Frame fraToFile 
      BackColor       =   &H00FFFFFF&
      Height          =   525
      Left            =   1440
      TabIndex        =   24
      Top             =   7200
      Visible         =   0   'False
      Width           =   5535
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1170
         TabIndex        =   27
         Top             =   150
         Width           =   3795
         _ExtentX        =   6694
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   14737632
         DisableForeColor=   16777215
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
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Enabled         =   0   'False
         Height          =   315
         Left            =   5040
         TabIndex        =   26
         Top             =   150
         Width           =   375
      End
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลง File"
         Height          =   255
         Left            =   120
         TabIndex        =   25
         Top             =   150
         Width           =   1005
      End
   End
End
Attribute VB_Name = "frmACCS408"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI

Private Const MODULE_NAME = "frmACCS408"
Private Const SCREEN_ID = "ACCS408"
Private Const TITLE_NAME = "ตรวจสอบตัดทะเบียนคุมสินทรัพย์ กลุ่มเครื่องจักรกล"
Private CountAct As Long
Private Const FilterPic = "Text (*.txt)|*.txt"
Private mErrCode As Long

Private SCREEN_NO As String
Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Dim blnEOF As Boolean

Dim tmSum As Double
Private iMode As Enum_ScrMode

Private Enum COL
   SEQ = 0
   C_ORG_NAME
   C_DOH_NO
   C_EQ_TYPE_NAME
   C_EQ_MAKE_NAME
   C_EQ_MODEL_NAME
   C_RECEIPT_DATE
   C_COST
   C_ECO_LIFE_DOH
   C_DEPREC_ACCR
   C_ASSET_NET_VALUE
   C_DOC_NO
   C_DOC_DATE
   C_DISPOSAL_DATE
   C_DISPOSAL_METHOD_NAME
   C_PRICE_SELL
   C_ACC_PAY_DOC_NO
   C_ACC_DIS_PAY_DOC_NO
   C_ACC_DIS_PAY_DATE
   C_ACC_COM_PAY_DOC_NO
   C_ACC_COM_PAY_DATE
   C_COUNT
End Enum

Private Sub Init_Grid()
On Error GoTo ErrHandle

Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เครื่องจักรกล" & vbCrLf & "ต้นสังกัด", 8, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลข" & vbCrLf & "เครื่องจักรกล", 6, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภท" & vbCrLf & "เครื่องจักรกล", 8, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยี่ห้อ" & vbCrLf & "เครื่องจักรกล", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รุ่น" & vbCrLf & "เครื่องจักรกล", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ตรวจรับ", 6, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคา", 6, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "อายุการใช้งาน", 6, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเสื่อมสะสม", 6, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาทรัพย์" & vbCrLf & "สินสุทธิ", 6, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ พ.1-26", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ พ.1-26", 6, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จำหน่าย", 6, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วิธีจำหน่าย", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาขาย", 6, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบเสร็จ", 6, jgexAlignRight)

   m_TotalWidth = 102
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.init(COL.C_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   'grdData.Columns(1).Width = ....
   
   
      grdData.Columns(1).Width = 915
      grdData.Columns(2).Width = 3525
      grdData.Columns(3).Width = 1800
      grdData.Columns(4).Width = 2700
      grdData.Columns(5).Width = 720
      grdData.Columns(6).Width = 1260
      grdData.Columns(7).Width = 1020
      grdData.Columns(8).Width = 750
      grdData.Columns(9).Width = 1140
      grdData.Columns(10).Width = 1035
      grdData.Columns(11).Width = 1395
      grdData.Columns(12).Width = 2010
      grdData.Columns(13).Width = 960
      grdData.Columns(14).Width = 960
      grdData.Columns(15).Width = 1815
      grdData.Columns(16).Width = 960
      


   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Init_Grid")
   Err.Raise gErrhandler.LastErrNo, "Init_Grid", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle

Dim obj As control


   txtYear.Text = ""
   txtToFile.Text = ""
   
   mskDate(0).Text = gConstMskDate
   mskDate(1).Text = gConstMskDate

      mskEqcodeFrom.Text = ""
      mskEqcodeFrom.tag = ""
      mskEqcodeTo.Text = ""
      mskEqcodeTo.tag = ""
      txtEqFrom.Text = ""
      txtEqTo.Text = ""
      
      mskDohNo.Text = "__-____-__-_"
   
   txtYear.SetFocus

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle

   iMode = initial
   If grdData.RowCount > 0 Then
      mCArray.Clear
      mCGridEx.Rebind
   End If

   Call setModePrint(iMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Function Validate() As Boolean
On Error GoTo ErrHandle

Validate = False

   If Len(txtYear.Text) <> 4 Then
      If Len(txtYear.Text) = 0 Then
         Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณ", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      ElseIf Len(txtYear.Text) <> 4 Then
         Call GetResMsg(0, GetMsg(Invalid_Lenght, "ปีงบประมาณ", "4"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      End If
      
      mLock.UnlockUI
      If txtYear.Enabled Then txtYear.SetFocus
      GoTo BEFORE_EXIT
   End If

   If mskDate(1).Text = gConstMskDate Then
      mskDate(1).Text = mskDate(0).Text
   End If
         
   If Not AccValidate_Date_FromTo(mskDate(0).Text, mskDate(1).Text, "วันที่จำหน่าย ", " วันที่ถึง ") Then
      mLock.UnlockUI
      mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Number_FromTo(mskEqcodeFrom.Text, mskEqcodeTo.Text, "รหัสประเภทเครื่องจักรกลจาก", "รหัสประเภทเครื่องจักรกลถึง", False, False) Then
      mLock.UnlockUI
      mskEqcodeFrom.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Trim$(mskEqcodeFrom.Text) = "" Then
      Call LoadTypeMachine(0)
   End If

   If mskEqcodeTo.Text = "" And Not mskEqcodeFrom.Text = "" Then
      mskEqcodeTo.Text = mskEqcodeFrom.Text
      txtEqTo.Text = txtEqFrom.Text
   ElseIf Not Trim$(mskEqcodeTo.Text) = "" Then
      Call LoadTypeMachine(1)
   End If
   
Validate = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate")
   Err.Raise gErrhandler.LastErrNo, "Validate", gErrhandler.LastErrMsg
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
   Dim sDATE_FROM As String
   Dim sDATE_TO As String
   Dim sOption As String

   Dim sOrgFrom As String
   Dim sOrgTo As String
   Dim bFirstDetail As Boolean
   Dim sOldType As String
   Dim sDohno As String


   LoadData = False

   mCArray.Clear

   sDATE_FROM = Trim$(mskDate(0).Text)
   sDATE_TO = Trim$(mskDate(1).Text)
   
   If mskDohNo.Text = "__-____-__-_" Then
   sDohno = ""
   Else: sDohno = mskDohNo.Text
   End If

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   

   If Not SASDAddVar(gSaSc, pSASD, "FROM_EQ_TYPE_CODE", mskEqcodeFrom.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TO_EQ_TYPE_CODE", mskEqcodeTo.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FROM_DISPOSAL_DATE", DateDMY2YMD(sDATE_FROM)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TO_DISPOSAL_DATE", DateDMY2YMD(sDATE_TO)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", txtYear.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOH_NO", Replace$(sDohno, "-", "")) Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSaSc, "A4_SrhEqDisposal", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT


   
   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   RowCount = val(SASDGetValue(gSaSc, rcode, row_count))
   Set cls = New clsPipeData
   Call cls.init(gSaSc, ColumnPipe, RowCount, COL.C_COUNT, rcode)
   Call cls.SetValue(COL.C_ORG_NAME, "ORG_NAME")
   Call cls.SetValue(COL.C_DOH_NO, "DOH_NO")
   Call cls.SetValue(COL.C_EQ_TYPE_NAME, "EQ_TYPE_NAME")
   Call cls.SetValue(COL.C_EQ_MAKE_NAME, "EQ_MAKE_NAME ")
   Call cls.SetValue(COL.C_EQ_MODEL_NAME, "EQ_MODEL_NAME")
   Call cls.SetValue(COL.C_RECEIPT_DATE, "RECEIP_DATE")
   Call cls.SetValue(COL.C_COST, "COST")
   Call cls.SetValue(COL.C_ECO_LIFE_DOH, "ECO_LIFE_DOH")
   Call cls.SetValue(COL.C_DEPREC_ACCR, "DEPREC_ACCR")
   Call cls.SetValue(COL.C_ASSET_NET_VALUE, "ASSET_NET_VALUE")
   Call cls.SetValue(COL.C_DOC_NO, "DOC_NO")
   Call cls.SetValue(COL.C_DOC_DATE, "DOC_DATE")
   Call cls.SetValue(COL.C_DISPOSAL_DATE, "DISPOSAL_DATE")
   Call cls.SetValue(COL.C_DISPOSAL_METHOD_NAME, "DISPOSAL_METHOD_NAME")
   Call cls.SetValue(COL.C_PRICE_SELL, "PRICE_SALES")
   Call cls.SetValue(COL.C_ACC_DIS_PAY_DOC_NO, "ACC_DIS_PAY_DOC_NO")
   Call cls.SetValue(COL.C_ACC_DIS_PAY_DATE, "ACC_DIS_PAY_DATE")
   Call cls.SetValue(COL.C_ACC_COM_PAY_DOC_NO, "ACC_COM_PAY_DOC_NO")
   Call cls.SetValue(COL.C_ACC_COM_PAY_DATE, "ACC_COM_PAY_DATE")



   For i = 0 To RowCount - 1
      pData(COL.SEQ) = i + 1
      pData(COL.C_ORG_NAME) = cls.GetValue(COL.C_ORG_NAME)
      pData(COL.C_DOH_NO) = Format_Machine(cls.GetValue(COL.C_DOH_NO))
      pData(COL.C_EQ_TYPE_NAME) = cls.GetValue(COL.C_EQ_TYPE_NAME)
      pData(COL.C_EQ_MAKE_NAME) = cls.GetValue(COL.C_EQ_MAKE_NAME)
      pData(COL.C_EQ_MODEL_NAME) = cls.GetValue(COL.C_EQ_MODEL_NAME)
      pData(COL.C_RECEIPT_DATE) = ThaiDate(cls.GetValue(COL.C_RECEIPT_DATE))
      pData(COL.C_COST) = Format_Number(cls.GetValue(COL.C_COST))
      pData(COL.C_ECO_LIFE_DOH) = cls.GetValue(COL.C_ECO_LIFE_DOH)
      pData(COL.C_DEPREC_ACCR) = Format_Number(cls.GetValue(COL.C_DEPREC_ACCR))
      pData(COL.C_ASSET_NET_VALUE) = Format_Number(cls.GetValue(COL.C_ASSET_NET_VALUE))
      pData(COL.C_DOC_NO) = cls.GetValue(COL.C_DOC_NO)
      pData(COL.C_DOC_DATE) = ThaiDate(cls.GetValue(COL.C_DOC_DATE))
      pData(COL.C_DISPOSAL_DATE) = ThaiDate(cls.GetValue(COL.C_DISPOSAL_DATE))
      pData(COL.C_DISPOSAL_METHOD_NAME) = cls.GetValue(COL.C_DISPOSAL_METHOD_NAME)
      pData(COL.C_PRICE_SELL) = Format_Number(cls.GetValue(COL.C_PRICE_SELL))
      pData(COL.C_ACC_DIS_PAY_DOC_NO) = cls.GetValue(COL.C_ACC_DIS_PAY_DOC_NO)
      pData(COL.C_ACC_DIS_PAY_DATE) = cls.GetValue(COL.C_ACC_DIS_PAY_DATE)
      pData(COL.C_ACC_COM_PAY_DOC_NO) = cls.GetValue(COL.C_ACC_COM_PAY_DOC_NO)
      pData(COL.C_ACC_COM_PAY_DATE) = cls.GetValue(COL.C_ACC_COM_PAY_DATE)
      pData(COL.C_ACC_PAY_DOC_NO) = IIf(Len(Trim$(pData(COL.C_ACC_DIS_PAY_DOC_NO))) > 0, pData(COL.C_ACC_DIS_PAY_DOC_NO) & ",", "") & pData(COL.C_ACC_COM_PAY_DOC_NO)
     mCArray.Add pData
   Next i

   LoadData = True

BEFORE_EXIT:
   mCGridEx.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub chkToFile_Click()
On Error GoTo ErrHandle
   If chkToFile.value = checked Then
      cmdToFile.Enabled = True
      txtToFile.Locked = False
      txtToFile.Text = gAppPathReport & SCREEN_ID & ".csv"
   Else
      cmdToFile.Enabled = False
      txtToFile.Text = ""
      txtToFile.Locked = True
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkToFile_Click")
   Err.Raise gErrhandler.LastErrNo, "chkToFile_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cmdDatePeriod_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call ClickCalendar(mskDate.Item(Index))
If Not mLock Is Nothing Then mLock.UnlockUI
If mskDate.Item(Index).Enabled Then mskDate.Item(Index).SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDatePeriod_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle

   Call ClearField
   Call ClearGrid


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDoh_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim frm As frmEMSS128
Set frm = New frmEMSS128

   Load frm
   frm.show vbModal
   If Not frm.SelectCancel Then
   mskDohNo.Text = frm.DOH_NO
   
   End If
   Unload frm

   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDoh_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEqFrom_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim frm As frmEMSS814
Set frm = New frmEMSS814
   frm.gCase = gConstCaseTYPE_MACHINE
   frm.gSCREEN_ID = "EMSS814"
   frm.gTITLE_NAME = "ค้นหาประเภทเครื่องจักรกล"
   Load frm
   frm.show vbModal
   If frm.gConfirm Then
      mskEqcodeFrom.Text = frm.gEQ_TYPE_CODE
      txtEqFrom.Text = frm.gEQ_TYPE_NAME
   End If
   Unload frm

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEqFrom_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEqTo_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim frm As frmEMSS814
Set frm = New frmEMSS814
   frm.gCase = gConstCaseTYPE_MACHINE
   frm.gSCREEN_ID = "EMSS814"
   frm.gTITLE_NAME = "ค้นหาประเภทเครื่องจักรกล"
   Load frm
   frm.show vbModal
   If frm.gConfirm Then
      mskEqcodeTo.Text = frm.gEQ_TYPE_CODE
      txtEqTo.Text = frm.gEQ_TYPE_NAME
   End If
   Unload frm

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEqTo_Click")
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


Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   Dim cls As clsPrintGrid
   Set cls = New clsPrintGrid
   Load frmPreview

   Set cls.VSPrinter = frmPreview.mSVSP
   Set cls.InitGrid = mCGridEx
   cls.set_SCREEN_ID = SCREEN_ID
   cls.set_TITLE_NAME = TITLE_NAME
   cls.SET_ORIENTATION = orLandscape

   If chkToFile.value Then
      If Not ValidateFileName(Trim$(txtToFile.Text)) Then Unload frmPreview: GoTo BEFORE_EXIT
      frmPreview.mSVSP.SaveFile = True
      frmPreview.mSVSP.FileName = Trim$(txtToFile.Text)
      Call frmPreview.mSVSP.OpenSaveFile
   Else
      frmPreview.mSVSP.SaveFile = False
   End If

   If Not cls.Previews(mErrCode) Then GoTo BEFORE_EXIT

   Call Openform_Child(frmPreview, frmMain.hwnd, True)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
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

   If Not Validate Then GoTo BEFORE_EXIT
   If Not LoadData Then
      iMode = initial
      mLock.UnlockUI
      If txtYear.Visible And txtYear.Enabled Then txtYear.SetFocus
   Else
      iMode = Ready
      mLock.UnlockUI
      If grdData.Visible And grdData.Enabled Then grdData.SetFocus
   End If

   Call setModePrint(iMode)
   SetLocalMode

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearch_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdSearch_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cmdToFile_Click()
On Error GoTo ErrHandle

   If Not SelectFileDialog(cmdDialog, txtToFile) Then
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdToFile_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ctlPrintSearch_BeforePrint()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim pCondition As String, pSeperateChar As String

   pCondition = ""
   pCondition = pCondition & pSeperateChar & "ปีงบประมาณ" & " " & Trim$(txtYear.Text)
   pSeperateChar = ", "
   
   If Not mskDate(0).Text = gConstMskDate Then
      pCondition = pCondition & pSeperateChar & "วันที่จำหน่าย" & " " & mskDate(0).Text
      pSeperateChar = " "
      If Not mskDate(0).Text = gConstMskDate Then
         pCondition = pCondition & pSeperateChar & "ถึง" & " " & mskDate(1).Text
         pSeperateChar = ", "
      End If
   End If
   
   If Not mskEqcodeFrom.Text = "" Then
      pCondition = pCondition & pSeperateChar & "รหัสประเภทเครื่องจักรกล" & " " & mskEqcodeFrom.Text & " : " & txtEqFrom.Text
      pSeperateChar = " "
      If Not mskEqcodeTo.Text = "" Then
         pCondition = pCondition & pSeperateChar & "ถึง" & " " & mskEqcodeTo.Text & " : " & txtEqTo.Text
         pSeperateChar = ", "
      End If
   End If
   
   If Not mskDohNo.Text = gConstMachineFormat9 Then
      pCondition = pCondition & pSeperateChar & "หมายเลขเครื่องจักรกล" & " " & mskDohNo.Text
      pSeperateChar = " "
   End If
   
   ctlPrintSearch.ReportCondition = pCondition
   
   ctlPrintSearch.UseDefault = False
   
   ctlPrintSearch.AdjustFormat = "|0.90||0.90|0.90|0.90||||||0.90|||||"
   ctlPrintSearch.HeaderFormat = "^3|^9|^7|^8|^6|^6|^6|^6|^3|^6|^6|^6|^6|^6|^6|^6|^6;"
   ctlPrintSearch.DataFormat = "  ^3|<9|<7|<8|<6|<6|^6|>6|>3|>6|>6|<6|^6|^6|<6|>6|<6;"

   ctlPrintSearch.FontSize = 10
   ctlPrintSearch.MarginLeft = 700
   ctlPrintSearch.MarginRight = 700
   ctlPrintSearch.GridData = grdData
   ctlPrintSearch.DGrd = mCGridEx
   ctlPrintSearch.GridArr = mCArray
   ctlPrintSearch.ReportName = TITLE_NAME
   ctlPrintSearch.SCREEN_NO = SCREEN_ID
   ctlPrintSearch.PrintColumn = COL.C_COUNT
   Call ctlPrintSearch.ReadyPrint

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "ctlPrintSearch_BeforePrint")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If

   SCREEN_NO = "ACCS408"
   Me.tag = SCREEN_NO
   cmdSearch.tag = "SEARCH"
   Call InitForm_Style(Me, True, True)
   Call Init_Grid
   Call SetTabIndex
   cmdDatePeriod(0).Picture = LoadResPicture("CALENDAR", 0)
   cmdDatePeriod(1).Picture = LoadResPicture("CALENDAR", 0)

   iMode = initial
   
   Call setModePrint(iMode)
   Call SetMode(Me, iMode)
   Call SetLocalMode
   
   ctlPrintSearch.ReportName = TITLE_NAME
   ctlPrintSearch.SCREEN_NO = SCREEN_ID
   
   cmdPrint.Visible = True
   cmdCancel.Visible = True
   cmdCancel.Enabled = True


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

Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub SetLocalMode()
On Error GoTo ErrHandle

   Select Case iMode
      Case initial
         ctlPrintSearch.Enabled = False
      Case Ready
         ctlPrintSearch.Enabled = True
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Sub setModePrint(Mode As Enum_ScrMode)
On Error GoTo ErrHandle

   Select Case Mode
      Case initial
         cmdPrint.Visible = True
         cmdPrint.Enabled = False
         chkToFile.Enabled = False
         txtToFile.Locked = True
         cmdToFile.Enabled = False
      Case Ready
         cmdPrint.Visible = True
         cmdPrint.Enabled = True
         chkToFile.Enabled = True
         txtToFile.Locked = False
         cmdToFile.Enabled = False
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "setModePrint")
   Err.Raise gErrhandler.LastErrNo, "setModePrint", gErrhandler.LastErrMsg
End Sub

Private Sub mskDate_Change(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
  
   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEx.Rebind
   End If
   
   iMode = initial: SetLocalMode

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

Private Sub txtYear_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
  
   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEx.Rebind
   End If
   
   iMode = initial
   SetLocalMode

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle

   Dim Index As Integer

   Index = 0

   txtYear.tabIndex = Index
   Index = Index + 1
   mskDate(0).tabIndex = Index
   Index = Index + 1
   cmdDatePeriod(0).tabIndex = Index
   Index = Index + 1
   mskDate(1).tabIndex = Index
   Index = Index + 1
   cmdDatePeriod(1).tabIndex = Index
   Index = Index + 1
   mskEqcodeFrom.tabIndex = Index
   Index = Index + 1
   cmdEqFrom.tabIndex = Index
   Index = Index + 1
   mskEqcodeTo.tabIndex = Index
   Index = Index + 1
   cmdEqTo.tabIndex = Index
   Index = Index + 1
   mskDohNo.tabIndex = Index
   Index = Index + 1
   cmdDoh.tabIndex = Index
   Index = Index + 1

   cmdSearch.tabIndex = Index
   Index = Index + 1
   cmdCancel.tabIndex = Index
   Index = Index + 1
   grdData.tabIndex = Index
   Index = Index + 1
   cmdPrint.tabIndex = Index
   Index = Index + 1
   chkToFile.tabIndex = Index
   Index = Index + 1
   cmdToFile.tabIndex = Index
   Index = Index + 1
   cmdExit.tabIndex = Index

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   Err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = SCREEN_ID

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

Private Sub mskEqcodeFrom_Change()
On Error GoTo ErrHandle

   txtEqFrom.Text = ""
   Call ClearGrid
   iMode = initial: SetLocalMode
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskEqcodeFrom_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskEqcodeFrom_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If KeyAscii <> "13" Then GoTo BEFORE_EXIT
   If Len(mskEqcodeFrom.Text) < 2 Then
      Call GetResMsg(0, "กรุณาระบุข้อมูลรหัสประเภทเครื่องจักรกล", , vbExclamation, MSG_TITLE_INFORMATION)
      mskEqcodeFrom.Text = ""
      GoTo BEFORE_EXIT
   End If
   If Not LoadTypeMachine(0) Then
      mskEqcodeFrom.Text = ""
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskEqcodeFrom_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskEqcodeTo_Change()
On Error GoTo ErrHandle
   txtEqTo.Text = ""
   Call ClearGrid
   iMode = initial: SetLocalMode
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskEqcodeTo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub mskEqcodeTo_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If KeyAscii <> "13" Then GoTo BEFORE_EXIT
   If Len(mskEqcodeTo.Text) < 2 Then
      Call GetResMsg(0, "กรุณาระบุข้อมูลรหัสประเภทเครื่องจักรกล", , vbExclamation, MSG_TITLE_INFORMATION)
      mskEqcodeTo.Text = ""
      GoTo BEFORE_EXIT
   End If
   If Not LoadTypeMachine(1) Then
      mskEqcodeTo.Text = ""
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskEqcodeTo_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function LoadTypeMachine(ByVal Index As Integer) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim pData() As String
Dim i As Long
LoadTypeMachine = False


pSASD = gSaSc.SASDAlloc
If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Index = 0 Then
If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE", mskEqcodeFrom.Text) Then GoTo BEFORE_EXIT
Else: If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE", mskEqcodeTo.Text) Then GoTo BEFORE_EXIT
End If
If Not CallService(gSaSc, "E1_GetEquipType", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DATA_NOT_FOUND Then
   LoadTypeMachine = True
   Call GetResMsg(0, GetMsg(No_Data_Found), "รหัสประเภทเครื่องจักรกล", vbInformation, MSG_TITLE_INFORMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, "รหัสประเภทเครื่องจักรกล", sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

   If Index = 0 Then
   txtEqFrom.Text = SASDGetValue(gSaSc, rcode, "EQ_TYPE_NAME")
   Else: txtEqTo.Text = SASDGetValue(gSaSc, rcode, "EQ_TYPE_NAME")
   End If

mCGridEx.Rebind
LoadTypeMachine = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadTypeMachine")
   Err.Raise gErrhandler.LastErrNo, "LoadTypeMachine", gErrhandler.LastErrMsg
End Function

Private Sub mskDohNo_Change()
On Error GoTo ErrHandle

   Call ClearGrid
   iMode = initial: SetLocalMode
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDohNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
