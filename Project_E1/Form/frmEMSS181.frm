VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmEMSS181 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7350
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11850
   LinkTopic       =   "Form1"
   ScaleHeight     =   7350
   ScaleWidth      =   11850
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   -60
      TabIndex        =   9
      Top             =   6600
      Width           =   1335
   End
   Begin VB.Frame Frame4 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1515
      Left            =   0
      TabIndex        =   16
      Top             =   0
      Width           =   11715
      Begin VB.ComboBox cboInsurType 
         Height          =   315
         Left            =   2100
         Style           =   2  'Dropdown List
         TabIndex        =   0
         Top             =   270
         Width           =   1815
      End
      Begin VB.ComboBox cboMeterType 
         Height          =   315
         Left            =   2100
         Style           =   2  'Dropdown List
         TabIndex        =   5
         Top             =   1050
         Width           =   1815
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   0
         Left            =   3330
         Style           =   1  'Graphical
         TabIndex        =   2
         Top             =   660
         Width           =   315
      End
      Begin EMS.SmartTextBox txtMeterNum 
         Height          =   315
         Left            =   5805
         TabIndex        =   6
         Top             =   1065
         Width           =   1185
         _ExtentX        =   2090
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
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
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   10350
         TabIndex        =   8
         Top             =   660
         Width           =   1215
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   10350
         TabIndex        =   7
         Top             =   300
         Width           =   1215
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   1
         Left            =   5355
         Style           =   1  'Graphical
         TabIndex        =   4
         Top             =   660
         Width           =   315
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   0
         Left            =   2115
         TabIndex        =   1
         Top             =   660
         Width           =   1185
         _ExtentX        =   2090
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
         Left            =   4155
         TabIndex        =   3
         Top             =   660
         Width           =   1185
         _ExtentX        =   2090
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label lblMeterType 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ประเภทมิเตอร์"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   990
         TabIndex        =   21
         Top             =   1080
         Width           =   1020
      End
      Begin VB.Label lblInsurType 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ประเภทประกัน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   960
         TabIndex        =   20
         Top             =   270
         Width           =   1050
      End
      Begin VB.Label lblMeterNum 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ก่อนครบประกันมิเตอร์"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   4125
         TabIndex        =   19
         Top             =   1065
         Width           =   1575
      End
      Begin VB.Label Label11 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   3735
         TabIndex        =   18
         Top             =   660
         Width           =   315
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "วันที่หมดประกัน"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   855
         TabIndex        =   17
         Top             =   660
         Width           =   1155
      End
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00FF0000&
      Height          =   585
      Left            =   1320
      TabIndex        =   15
      Top             =   6510
      Width           =   6045
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลง File :"
         Height          =   285
         Left            =   120
         TabIndex        =   10
         Top             =   210
         Width           =   1095
      End
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Height          =   375
         Left            =   5400
         TabIndex        =   12
         Top             =   150
         Width           =   375
      End
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1230
         TabIndex        =   11
         Top             =   180
         Width           =   4095
         _ExtentX        =   7223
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
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10320
      TabIndex        =   13
      Top             =   6600
      Width           =   1335
   End
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   7500
      Top             =   6660
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      Filter          =   "*.txt"
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4920
      Left            =   0
      TabIndex        =   14
      Top             =   1560
      Width           =   11715
      _ExtentX        =   20664
      _ExtentY        =   8678
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      PreviewRowLines =   3
      HeaderStyle     =   2
      UseEvenOddColor =   -1  'True
      MethodHoldFields=   -1  'True
      GroupByBoxVisible=   0   'False
      DataMode        =   99
      BackColorBkg    =   16777215
      ColumnHeaderHeight=   285
      IntProp1        =   0
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmEMSS181.frx":0000
      FormatStyle(2)  =   "frmEMSS181.frx":00E0
      FormatStyle(3)  =   "frmEMSS181.frx":023C
      FormatStyle(4)  =   "frmEMSS181.frx":02EC
      FormatStyle(5)  =   "frmEMSS181.frx":03A0
      FormatStyle(6)  =   "frmEMSS181.frx":0478
      FormatStyle(7)  =   "frmEMSS181.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmEMSS181.frx":0550
   End
End
Attribute VB_Name = "frmEMSS181"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmEMSS181"
Private Const SCREEN_ID = "EMSS181"
Private Const TITLE_NAME = "สืบค้นเครื่องจักรกลที่ใกล้หมดประกัน"
Private Const FilterPic = "CSV (*.csv)|*.csv|Text (*.txt)|*.txt"

Private Const INSUR_TYPE_EQUIP_CODE = "1"
Private Const INSUR_TYPE_EQUIP_NAME = "ประกันเครื่องจักรกล"
Private Const INSUR_TYPE_LUBRICATE_CODE = "2"
Private Const INSUR_TYPE_LUBRICATE_NAME = "ประกันหล่อลื่น"

Private Const METER_HOUR_CODE = "1"
Private Const METER_HOUR_NAME = "มิเตอร์เป็น ชม."
Private Const METER_NONE_CODE = "2"
Private Const METER_NONE_NAME = "ไม่มีมิเตอร์"
Private Const METER_KILO_CODE = "3"
Private Const METER_KILO_NAME = "มิเตอร์เป็น กม."

Private mClsReport As clsReport
Private mErrCode As Long
Private mLock As clsLockUI
Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Private DOHID As String

Private Const CONST_COL_COUNT = 17

Private Enum COL
   ORDER_NO = 0
   ORG_FULLCODE
   Org_Name
   DOH_NO
   CHASSIS_NUM
   ENGINE_CUR_NUM
   EQ_MAKE_NAME
   EQ_MODEL_NAME
   EQ_IND_DESC
   RECEIPT_DATE
   RENT_GROUP_CODE
   RENT_GROUP_NAME
   EQ_STATUS_NAME
   
   'Hide
   EQ_MAKE_CODE
   EQ_MODEL_CODE
   EQ_IND_ID
   EQ_STATUS
End Enum

'==================================== SUB PROGRAM ==============================

Private Function InitGrid() As Boolean
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสศูนย์ฯ ต้นสังกัด", 5, jgexAlignCenter)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เครื่องจักรกลต้นสังกัด", 8, jgexAlignLeft)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 7, jgexAlignCenter)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขตัวรถ", 7, jgexAlignLeft)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องยนต์ที่อยู่ปัจจุบัน", 9, jgexAlignLeft)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยี่ห้อเครื่องจักรกล", 7, jgexAlignLeft)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รุ่นเครื่องจักรกล", 7, jgexAlignLeft)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ดัชนีสภาพเครื่องจักรกล", 7, jgexAlignLeft)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ได้รับเครื่องจักรกล", 7, jgexAlignCenter)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสกลุ่มเครื่องจักรกล", 7, jgexAlignCenter)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อกลุ่มเครื่องจักรกล", 7, jgexAlignLeft)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะเครื่องจักรกล", 7, jgexAlignLeft)

   m_TotalWidth = 43

   Call modUtil.CrateGrid(grdData, m_GXColumns, m_TotalWidth, 350)
   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   grdData.AllowEdit = False

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "initGrid")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub ClearField()
On Error GoTo ErrHandle

   Dim obj As control
   For Each obj In Me
       If TypeOf obj Is ComboBox Then
         obj.listindex = -1
      End If
   Next obj
   
   txtMeterNum.Text = ""

   mskDate(0).Text = gConstMskDate
   mskDate(1).Text = gConstMskDate

   mCArray.Clear
   mCGridEx.Rebind

   cmdPrint.enabled = False
   cmdToFile.enabled = False
   chkToFile.value = False
   txtToFile.Text = ""
   txtToFile.Locked = True
   Frame3.enabled = False

   mLock.UnlockUI
   cboInsurType.SetFocus

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False
   
   If cboInsurType.listindex = -1 Then
      Call GetResMsg(0, GetMsg(Require_Condition), lblInsurType.Caption, vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      cboInsurType.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(0).Text, True, , lblDate.Caption, , False) Then
      mLock.UnlockUI
      If mskDate(0).enabled Then mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(1).Text, True, , Label11.Caption, , False) Then
      mLock.UnlockUI
      If mskDate(1).enabled Then mskDate(1).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateDateFromTo(mskDate(0).Text, mskDate(1).Text, lblDate.Caption, Label11.Caption, False) Then
      mLock.UnlockUI
      If mskDate(0).enabled Then mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If chkToFile.value Then
      If Trim$(txtToFile.Text) <> "" Then
         If Not Check_PathFile(Trim$(txtToFile.Text)) Then GoTo BEFORE_EXIT
      End If
   End If

   ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function LoadDataInsurType() As Boolean
On Error GoTo ErrHandle

   LoadDataInsurType = False

   cboInsurType.AddItem INSUR_TYPE_EQUIP_NAME
   cboInsurType.AddItem INSUR_TYPE_LUBRICATE_NAME
   
   LoadDataInsurType = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataInsurType")
   Err.Raise gErrhandler.LastErrNo, "LoadEquip_Indicator", gErrhandler.LastErrMsg
End Function

Private Function LoadDataMeterType() As Boolean
On Error GoTo ErrHandle

   LoadDataMeterType = False

   cboMeterType.AddItem METER_NONE_NAME
   cboMeterType.AddItem METER_HOUR_NAME
   cboMeterType.AddItem METER_KILO_NAME
   
   LoadDataMeterType = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataMeterType")
   Err.Raise gErrhandler.LastErrNo, "LoadEquip_Indicator", gErrhandler.LastErrMsg
End Function

Private Function LoadData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim sData As String
   Dim pData(CONST_COL_COUNT) As String
   Dim i As Long

   Dim InsurType As String
   Dim MeterType As String
   Dim StartDate As String
   Dim EndDate As String
   Dim MeterNum As String

   'ข้อมูลสำหรับเก็บลง pipe
   Dim out_ORG_FULLCODE As String
   Dim out_ORG_NAME As String
   Dim out_DOH_NO As String
   Dim out_CHASSIS_NUM As String
   Dim out_ENGINE_CUR_NUM As String
   Dim out_EQ_MAKE_CODE As String
   Dim out_EQ_MAKE_NAME As String
   Dim out_EQ_MODEL_CODE As String
   Dim out_EQ_MODEL_NAME As String
   Dim out_EQ_IND_ID As String
   Dim out_EQ_IND_DESC As String
   Dim out_RECEIPT_DATE As String
   Dim out_RENT_GROUP_CODE As String
   Dim out_RENT_GROUP_NAME As String
   Dim out_EQ_STATUS As String
   Dim out_EQ_STATUS_NAME As String
   
   'ตัวเลขบอกลำดับข้อมูลบน pipe
   Dim lng_ORG_FULLCODE As Long
   Dim lng_ORG_NAME As Long
   Dim lng_DOH_NO As Long
   Dim lng_CHASSIS_NUM As Long
   Dim lng_ENGINE_CUR_NUM As Long
   Dim lng_EQ_MAKE_CODE As Long
   Dim lng_EQ_MAKE_NAME As Long
   Dim lng_EQ_MODEL_CODE As Long
   Dim lng_EQ_MODEL_NAME As Long
   Dim lng_EQ_IND_ID As Long
   Dim lng_EQ_IND_DESC As Long
   Dim lng_RECEIPT_DATE As Long
   Dim lng_RENT_GROUP_CODE As Long
   Dim lng_RENT_GROUP_NAME As Long
   Dim lng_EQ_STATUS As Long
   Dim lng_EQ_STATUS_NAME As Long
   Dim blnEOF As Boolean

   LoadData = False

   mCArray.Clear
   mCGridEx.Rebind

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then
      GoTo BEFORE_EXIT
   End If

   If cboInsurType.listindex <> -1 Then
   
      If cboInsurType.listindex = 0 Then
         InsurType = INSUR_TYPE_EQUIP_CODE
      Else
         InsurType = INSUR_TYPE_LUBRICATE_CODE
      End If
      
   End If

   If cboMeterType.listindex <> -1 Then
      
      Select Case cboMeterType.listindex
         Case 0: MeterType = METER_NONE_CODE
         Case 1: MeterType = METER_HOUR_CODE
         Case 2: MeterType = METER_KILO_CODE
      End Select
      
   End If

   If Trim$(mskDate(0).Text) <> gConstMskDate Then
      StartDate = DateDMY2YMD(mskDate(0).Text)
   End If

   If Trim$(mskDate(1).Text) <> gConstMskDate Then
      EndDate = DateDMY2YMD(mskDate(1).Text)
   End If
   
   MeterNum = Trim$(txtMeterNum.Text)
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SRH_OPTION", InsurType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FROM_EXP_DATE", StartDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TO_EXP_DATE", EndDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SP_ID", MeterType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "METER_NUM", MeterNum) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "E1_SrhEquipExpire", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   out_ORG_FULLCODE = SASDGetValue(gSaSc, rcode, "ORG_FULLCODE")
   out_ORG_NAME = SASDGetValue(gSaSc, rcode, "ORG_NAME")
   out_DOH_NO = SASDGetValue(gSaSc, rcode, "DOH_NO")
   out_CHASSIS_NUM = SASDGetValue(gSaSc, rcode, "CHASSIS_NUM")
   out_ENGINE_CUR_NUM = SASDGetValue(gSaSc, rcode, "ENGINE_CUR_NUM")
   out_EQ_MAKE_CODE = SASDGetValue(gSaSc, rcode, "EQ_MAKE_CODE")
   out_EQ_MAKE_NAME = SASDGetValue(gSaSc, rcode, "EQ_MAKE_NAME")
   out_EQ_MODEL_CODE = SASDGetValue(gSaSc, rcode, "EQ_MODEL_CODE")
   out_EQ_MODEL_NAME = SASDGetValue(gSaSc, rcode, "EQ_MODEL_NAME")
   out_EQ_IND_ID = SASDGetValue(gSaSc, rcode, "EQ_IND_ID")
   out_EQ_IND_DESC = SASDGetValue(gSaSc, rcode, "EQ_IND_DESC")
   out_RECEIPT_DATE = SASDGetValue(gSaSc, rcode, "RECEIPT_DATE")
   out_RENT_GROUP_CODE = SASDGetValue(gSaSc, rcode, "RENT_GROUP_CODE")
   out_RENT_GROUP_NAME = SASDGetValue(gSaSc, rcode, "RENT_GROUP_NAME")
   out_EQ_STATUS = SASDGetValue(gSaSc, rcode, "EQ_STATUS")
   out_EQ_STATUS_NAME = SASDGetValue(gSaSc, rcode, "EQ_STATUS_NAME")
   Rowcount = val(SASDGetValue(gSaSc, rcode, row_count))
   
   lng_ORG_FULLCODE = 1
   lng_ORG_NAME = 1
   lng_DOH_NO = 1
   lng_CHASSIS_NUM = 1
   lng_ENGINE_CUR_NUM = 1
   lng_EQ_MAKE_CODE = 1
   lng_EQ_MAKE_NAME = 1
   lng_EQ_MODEL_CODE = 1
   lng_EQ_MODEL_NAME = 1
   lng_EQ_IND_ID = 1
   lng_EQ_IND_DESC = 1
   lng_RECEIPT_DATE = 1
   lng_RENT_GROUP_CODE = 1
   lng_RENT_GROUP_NAME = 1
   lng_EQ_STATUS = 1
   lng_EQ_STATUS_NAME = 1
   
   For i = 0 To Rowcount - 1
      pData(COL.ORDER_NO) = i + 1
      pData(COL.ORG_FULLCODE) = Format_Org(Trim$(GetParam(out_ORG_FULLCODE, lng_ORG_FULLCODE, blnEOF)))
      pData(COL.Org_Name) = Trim$(GetParam(out_ORG_NAME, lng_ORG_NAME, blnEOF))
      pData(COL.DOH_NO) = Format_Machine(GetParam(out_DOH_NO, lng_DOH_NO, blnEOF))
      pData(COL.CHASSIS_NUM) = Trim$(GetParam(out_CHASSIS_NUM, lng_CHASSIS_NUM, blnEOF))
      pData(COL.ENGINE_CUR_NUM) = Trim$(GetParam(out_ENGINE_CUR_NUM, lng_ENGINE_CUR_NUM, blnEOF))
      pData(COL.EQ_MAKE_CODE) = Trim$(GetParam(out_EQ_MAKE_CODE, lng_EQ_MAKE_CODE, blnEOF))
      pData(COL.EQ_MAKE_NAME) = Trim$(GetParam(out_EQ_MAKE_NAME, lng_EQ_MAKE_NAME, blnEOF))
      pData(COL.EQ_MODEL_CODE) = Trim$(GetParam(out_EQ_MODEL_CODE, lng_EQ_MODEL_CODE, blnEOF))
      pData(COL.EQ_MODEL_NAME) = Trim$(GetParam(out_EQ_MODEL_NAME, lng_EQ_MODEL_NAME, blnEOF))
      pData(COL.EQ_IND_ID) = Trim$(GetParam(out_EQ_IND_ID, lng_EQ_IND_ID, blnEOF))
      pData(COL.EQ_IND_DESC) = Trim$(GetParam(out_EQ_IND_DESC, lng_EQ_IND_DESC, blnEOF))
      pData(COL.RECEIPT_DATE) = modDate.ThaiDate(Trim$(GetParam(out_RECEIPT_DATE, lng_RECEIPT_DATE, blnEOF)))
      pData(COL.RENT_GROUP_CODE) = Trim$(GetParam(out_RENT_GROUP_CODE, lng_RENT_GROUP_CODE, blnEOF))
      pData(COL.RENT_GROUP_NAME) = Trim$(GetParam(out_RENT_GROUP_NAME, lng_RENT_GROUP_NAME, blnEOF))
      pData(COL.EQ_STATUS) = Trim$(GetParam(out_EQ_STATUS, lng_EQ_STATUS, blnEOF))
      pData(COL.EQ_STATUS_NAME) = Trim$(GetParam(out_EQ_STATUS_NAME, lng_EQ_STATUS_NAME, blnEOF))
      
      mCArray.Add pData
   Next i

   mCGridEx.Rebind
   LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub SelectFile()
On Error GoTo ErrHandle

   Dim PathName As String

   cmdDialog.FileName = ""
   cmdDialog.DialogTitle = "ระบุชื่อ File"
   cmdDialog.InitDir = gAppPathReport
   cmdDialog.DefaultExt = "csv"
   cmdDialog.Flags = cdlOFNOverwritePrompt
   cmdDialog.Filter = FilterPic
   cmdDialog.FilterIndex = 1
   cmdDialog.ShowSave
   PathName = cmdDialog.FileName

   If PathName = "" Then
      txtToFile.Text = ""
      chkToFile.value = Unchecked
      cmdToFile.enabled = False
      GoTo BEFORE_EXIT
   Else
      txtToFile.Text = PathName
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectFile")
   Err.Raise gErrhandler.LastErrNo, "SelectFile", gErrhandler.LastErrMsg
End Sub

'================================== EVENT ======================================

Private Sub Form_Load()
On Error GoTo ErrHandle

   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray

   Call InitForm_Style(Me, True, True)
   Call InitGrid
   Call LoadDataInsurType
   Call LoadDataMeterType
   
   cmdPrint.enabled = False
   Frame3.enabled = False

   Dim i As Integer
   For i = 0 To cmdDate.count - 1
      cmdDate(i).Picture = LoadResPicture("CALENDAR", 0)
   Next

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

   If Not mLock.LockUI Then
      Exit Sub
   End If

   frmMain.cStatusBar1.FormNo = SCREEN_ID
   frmMain.lblScreenName.Caption = TITLE_NAME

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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCGridEx = Nothing
   Set mCArray = Nothing
   Set frmEMSS181 = Nothing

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

Private Sub cboInsurType_Click()
On Error GoTo ErrHandle

   mCArray.Clear
   mCGridEx.Rebind
   cmdPrint.enabled = False
   chkToFile.value = False
   txtToFile.Text = ""
   txtToFile.Locked = True
   Frame3.enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboInsurType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMeterNum_Change()
On Error GoTo ErrHandle

   mCArray.Clear
   mCGridEx.Rebind
   cmdPrint.enabled = False
   chkToFile.value = False
   txtToFile.Text = ""
   txtToFile.Locked = True
   Frame3.enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMeterNum_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboMeterType_Click()
On Error GoTo ErrHandle

   mCArray.Clear
   mCGridEx.Rebind
   cmdPrint.enabled = False
   chkToFile.value = False
   txtToFile.Text = ""
   txtToFile.Locked = True
   Frame3.enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboMeterType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'======================================= BUTTON ================================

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

Private Sub cmdClear_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearField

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

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Screen.MousePointer = vbHourglass

   If Not ValidateData Then
      mCArray.Clear
      mCGridEx.Rebind
      GoTo BEFORE_EXIT:
   End If

   If Not LoadData Then
      mCArray.Clear
      mCGridEx.Rebind
      cmdPrint.enabled = True 'just for print
      cmdToFile.enabled = False
      chkToFile.value = False
      txtToFile.Text = ""
      txtToFile.Locked = True
      Frame3.enabled = False
   Else
      cmdPrint.enabled = True
      cmdToFile.enabled = False
      chkToFile.value = False
      txtToFile.Text = ""
      txtToFile.Locked = True
      Frame3.enabled = True
      mLock.UnlockUI
      grdData.SetFocus
   End If

BEFORE_EXIT:
   Screen.MousePointer = vbDefault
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

'======================================= LOOKUP ================================

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDate(Index))
   
   mCArray.Clear
   mCGridEx.Rebind
   cmdPrint.enabled = False
   chkToFile.value = False
   txtToFile.Text = ""
   txtToFile.Locked = True
   Frame3.enabled = False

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

Private Sub mskDate_Change(Index As Integer)
On Error GoTo ErrHandle

   mCArray.Clear
   mCGridEx.Rebind
   cmdPrint.enabled = False
   chkToFile.value = False
   txtToFile.Text = ""
   txtToFile.Locked = True
   Frame3.enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'======================================= FILE ================================

Private Sub cmdToFile_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not SelectFileDialog(cmdDialog, txtToFile) Then
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdToFile_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkToFile_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   If chkToFile.value = Checked Then
      cmdToFile.enabled = True
      txtToFile.Locked = False
      txtToFile.Text = gAppPathReport & SCREEN_ID & ".csv"
   Else
      cmdToFile.enabled = False
      txtToFile.Text = ""
      txtToFile.Locked = True
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkToFile_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim tmpArray As CgrdArray
   Dim Errcode As Long

'#############  Load Form Preview ################
   Load frmPreview
   Set tmpArray = New CgrdArray
   Set mClsReport = New clsRptEMSS181

   Set mClsReport.VSPrinter = frmPreview.mSVSP
   Call CloneCGridArray(mCArray, tmpArray)
   Set mClsReport.CGridArray = tmpArray
   If chkToFile.value Then
      If Not ValidateFileName(Trim$(txtToFile.Text)) Then
         GoTo BEFORE_EXIT
      End If
      frmPreview.mSVSP.SaveFile = True
      frmPreview.mSVSP.FileName = Trim$(txtToFile.Text)
      Call frmPreview.mSVSP.OpenSaveFile
   Else
      frmPreview.mSVSP.SaveFile = False
   End If

'############# Preview Report ################
   If Not mClsReport.Previews(mErrCode) Then GoTo BEFORE_EXIT
'############# Show Report ################
   Call Openform_Child(frmPreview, frmMain.hwnd, True)

BEFORE_EXIT:
   If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   If Not mClsReport Is Nothing Then Set mClsReport = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   If Not mClsReport Is Nothing Then Set mClsReport = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrint_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
