VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmEMSS188 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7230
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11805
   LinkTopic       =   "Form1"
   ScaleHeight     =   7230
   ScaleWidth      =   11805
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1245
      Left            =   45
      TabIndex        =   13
      Top             =   -15
      Width           =   11625
      Begin VB.CommandButton cmdOrgId_From 
         Caption         =   "..."
         Height          =   300
         Left            =   3000
         Style           =   1  'Graphical
         TabIndex        =   1
         TabStop         =   0   'False
         Top             =   405
         Width           =   315
      End
      Begin VB.CommandButton cmdOrgid_To 
         Caption         =   "..."
         Height          =   300
         Left            =   7110
         Style           =   1  'Graphical
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   405
         Width           =   315
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   10140
         TabIndex        =   5
         Top             =   630
         Width           =   1335
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   10140
         TabIndex        =   4
         Top             =   270
         Width           =   1335
      End
      Begin EMS.SmartTextBox txtOrgName_From 
         Height          =   315
         Left            =   3360
         TabIndex        =   14
         TabStop         =   0   'False
         Top             =   405
         Width           =   2385
         _ExtentX        =   4207
         _ExtentY        =   556
         BackColor       =   14737632
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         Locked          =   -1  'True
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
      Begin EMS.SmartTextBox txtOrgName_To 
         Height          =   315
         Left            =   7470
         TabIndex        =   15
         TabStop         =   0   'False
         Top             =   405
         Width           =   2385
         _ExtentX        =   4207
         _ExtentY        =   556
         BackColor       =   14737632
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         Locked          =   -1  'True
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
      Begin MSMask.MaskEdBox mskOrgid_from 
         Height          =   300
         Left            =   2100
         TabIndex        =   0
         Top             =   405
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskOrgid_To 
         Height          =   300
         Left            =   6210
         TabIndex        =   2
         Top             =   405
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin VB.Label lblYear 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "-"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   3120
         TabIndex        =   21
         Top             =   900
         Width           =   60
      End
      Begin VB.Label lblNum 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "-"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   4260
         TabIndex        =   20
         Top             =   900
         Width           =   60
      End
      Begin VB.Label lblOrderNO 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ครั้งที่"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   3720
         TabIndex        =   19
         Top             =   900
         Width           =   435
      End
      Begin VB.Label lblMSG 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "กรอบอัตรากำลังล่าสุด : ปีงบประมาณ"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   210
         TabIndex        =   18
         Top             =   900
         Width           =   2805
      End
      Begin VB.Label lblOrgId 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ศูนย์เครื่องจักรกลต้นสังกัด"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   180
         TabIndex        =   17
         Top             =   405
         Width           =   1860
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   5850
         TabIndex        =   16
         Top             =   405
         Width           =   255
      End
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00FF0000&
      Height          =   585
      Left            =   1380
      TabIndex        =   12
      Top             =   6510
      Width           =   6045
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Height          =   375
         Left            =   5400
         TabIndex        =   9
         Top             =   150
         Width           =   375
      End
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลง File :"
         Height          =   285
         Left            =   120
         TabIndex        =   7
         Top             =   210
         Width           =   1095
      End
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1290
         TabIndex        =   8
         Top             =   180
         Width           =   4020
         _ExtentX        =   7091
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   14737632
         DisableForeColor=   16777215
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
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10290
      TabIndex        =   10
      Top             =   6600
      Width           =   1335
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   0
      TabIndex        =   6
      Top             =   6600
      Width           =   1335
   End
   Begin GridEX20.GridEX grdData 
      Height          =   5235
      Left            =   45
      TabIndex        =   11
      Top             =   1230
      Width           =   11625
      _ExtentX        =   20505
      _ExtentY        =   9234
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      PreviewRowLines =   3
      HeaderStyle     =   2
      MethodHoldFields=   -1  'True
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      DataMode        =   99
      BackColorBkg    =   16777215
      ColumnHeaderHeight=   285
      IntProp1        =   0
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmEMSS188.frx":0000
      FormatStyle(2)  =   "frmEMSS188.frx":00E0
      FormatStyle(3)  =   "frmEMSS188.frx":023C
      FormatStyle(4)  =   "frmEMSS188.frx":02EC
      FormatStyle(5)  =   "frmEMSS188.frx":03A0
      FormatStyle(6)  =   "frmEMSS188.frx":0478
      FormatStyle(7)  =   "frmEMSS188.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmEMSS188.frx":0550
   End
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   7485
      Top             =   6585
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      Filter          =   "*.txt"
   End
End
Attribute VB_Name = "frmEMSS188"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmEMSS188"
Private Const SCREEN_ID = "EMSS188"
Private Const TITLE_NAME = "สืบค้นอัตรากำลังเครื่องจักรกล"
Private Const FilterPic = "CSV (*.csv)|*.csv|Text (*.txt)|*.txt"

Private mClsReport As clsReport
Private mErrCode As Long
Private mLock As clsLockUI
Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Private mCArray_EQ_Set_Type As CgrdArray
Private Year As String
Private num As String

Dim TmpCol(13) As String



Private Const CONST_COL_COUNT = 13
Private Const CONST_COL_COUNT_EQ_SET_TYPE = 3

Private Enum col
   ORDER_NO = 0
   EQ_FRAME_GRP_NAME
   TMP_CODE
   RENT_GROUP_NAME
   RECORD_TYPE
   EQ_FRAME_GRP_ID
   EQ_FRAME_GRP_DESC
   EQ_TYPE_CODE
   EQ_TYPE_NAME
   RENT_GROUP_CODE
   EQ_SET_TYPE_CODE
   Quantity
   count
End Enum

Private Enum COL_EQ_SET_TYPE
   EQ_SET_TYPE_CODE = 0
   EQ_SET_TYPE_NAME
End Enum

'==================================== SUB PROGRAM ==============================

Private Function InitGrid() As Boolean
On Error GoTo ErrHandle

Dim fmtCon As JSFmtCondition
Dim fmtCon2 As JSFmtCondition
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   Dim i As Long

   Call Grid_Init_Default(grdData, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสกลุ่มกรอบ", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัส-กลุ่มเครื่องจักรกล", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "กลุ่มเครื่องจักรกล", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "RECORD_TYPE", 5, jgexAlignLeft, , , False)

   
   If mCArray_EQ_Set_Type.ItemCount > 0 Then
      For i = 1 To mCArray_EQ_Set_Type.ItemCount
         Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "อัตรากำลัง" & mCArray_EQ_Set_Type(i, COL_EQ_SET_TYPE.EQ_SET_TYPE_NAME), 5, jgexAlignRight)
      Next i
   End If

   m_TotalWidth = 30

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEX.InitObject(grdData, mCArray, , False)
   
   grdData.Columns(col.ORDER_NO + 1).Width = 690
   grdData.Columns(col.EQ_FRAME_GRP_NAME + 1).Width = 1395
   grdData.Columns(col.TMP_CODE + 1).Width = 1395
   grdData.Columns(col.RENT_GROUP_NAME + 1).Width = 3195
 
   If mCArray_EQ_Set_Type.ItemCount > 0 Then
      For i = 1 To mCArray_EQ_Set_Type.ItemCount
          grdData.Columns(col.RENT_GROUP_NAME + i + 1).Width = 1500
      Next i
   End If

   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True
   grdData.AllowEdit = False


   Set fmtCon = grdData.FmtConditions.Add(col.RECORD_TYPE + 1, jgexEqual, "2")
   fmtCon.FormatStyle.BackColor = &HC0FFFF
   fmtCon.FormatStyle.FontBold = True
   
   Set fmtCon = grdData.FmtConditions.Add(2, jgexEqual, "ผลรวมทั้งหมด")
   fmtCon.FormatStyle.BackColor = &HC0FFFF
   fmtCon.FormatStyle.ForeColor = vbRed
   fmtCon.FormatStyle.FontBold = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "initGrid")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub ClearField()
On Error GoTo ErrHandle

   mskOrgid_from.Text = gConstOrgFormat
   mskOrgid_To.Text = gConstOrgFormat

   mCArray.Clear
   mCGridEX.Rebind

   cmdPrint.enabled = False
   cmdToFile.enabled = False
   chkToFile.value = False
   txtToFile.Text = ""
   txtToFile.Locked = True
   Frame3.enabled = False

   mLock.UnlockUI
   mskOrgid_from.SetFocus

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False
   
   Dim isFromSetFocus As Boolean
   Dim ORG_ID_FROM As String
   Dim ORG_ID_TO As String

   ORG_ID_FROM = Trim$(mskOrgid_from.Text)
   ORG_ID_TO = Trim$(mskOrgid_To.Text)

   '******************ORG_ID***************'
   If Not Global_Validate_OrgCode_FromTo(mskOrgid_from, mskOrgid_To, txtOrgName_From, txtOrgName_To, False, isFromSetFocus) Then
      mLock.UnlockUI
      If isFromSetFocus Then
         If mskOrgid_from.enabled Then mskOrgid_from.SetFocus
      Else
         If mskOrgid_To.enabled Then mskOrgid_To.SetFocus
      End If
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

Private Sub MycmdOrg_idClick(ByRef txt As control, ByRef txtName As control)
On Error GoTo ErrHandle

   Dim frm As frmEMSS138
   Dim sData As String

   Set frm = New frmEMSS138
   frm.gService_Type = gOrgLevel.Department
   frm.gAmphur_Level = "Y"
   Load frm
   frm.Show vbModal

   If Not frm.SelectCancel Then
      sData = frm.gORG_CODE & frm.gORG_SUBCODE
      txt.Text = Format_Org(sData)
      txtName.Text = frm.gORG_NAME
   End If
   mLock.UnlockUI
   txt.SetFocus
   Unload frm

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MycmdOrg_idClick")
   Err.Raise gErrhandler.LastErrNo, "MycmdOrg_idClick", gErrhandler.LastErrMsg
End Sub

Private Function LoadDataOrg(ByRef txt As control, ByRef txtName As control, ByRef txtMsgDetail As String) As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim sData As String
   Dim sDataOrg As String
   Dim aData(1) As String

   LoadDataOrg = False

   sDataOrg = Format_Org(txt.Text, False)
   aData(0) = Mid(sDataOrg, 1, 3)
   aData(1) = Mid(sDataOrg, 4, 2)

   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "ORG_INT_TYPE", gOrgIntType.Internal) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE", aData(0)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_SUBCODE", aData(1)) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "E1_GetOrg", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode, , , , txtMsgDetail) Then GoTo BEFORE_EXIT 'mNew_Org_id = "":

   txtName.Text = gSaSc.SASDGetValue(rcode, "ORG_NAME")

   LoadDataOrg = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataOrg")
   Err.Raise gErrhandler.LastErrNo, "LoadDataOrg", gErrhandler.LastErrMsg
End Function

Private Function LoadDataYear() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim sData As String
   Dim i As Long

   'ข้อมูลสำหรับเก็บลง pipe
   Dim out_YEAR As String
   Dim out_ORDER_NO As String

   'ตัวเลขบอกลำดับข้อมูลบน pipe
   Dim lng_YEAR As Long
   Dim lng_ORDER_NO As Long
   Dim blnEOF As Boolean

   LoadDataYear = False

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then
      GoTo BEFORE_EXIT
   End If

   If Not modUtil.CallService(gSaSc, "E1_GetCurrentYearFromEquipFrame", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   out_YEAR = SASDGetValue(gSaSc, rcode, "BUDGET_YEAR")
   out_ORDER_NO = SASDGetValue(gSaSc, rcode, "ORDER_NO")

   lng_YEAR = 1
   lng_ORDER_NO = 1

   Year = Trim$(GetParam(out_YEAR, lng_YEAR, blnEOF))
   num = Trim$(GetParam(out_ORDER_NO, lng_ORDER_NO, blnEOF))
   
   LoadDataYear = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataYear")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function LoadData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim EQ_Set_Type_RowCount As Long
   Dim Data_RowCount As Long
   Dim sData As String
   Dim i As Long
   Dim j As Long
   Dim EQ_Set_Type_Data(CONST_COL_COUNT_EQ_SET_TYPE) As String
   Dim data() As String
   'ข้อมูลสำหรับเก็บลง pipe
   Dim out_EQ_SET_TYPE_CODE As String
   Dim out_EQ_SET_TYPE_NAME As String
   'ตัวเลขบอกลำดับข้อมูลบน pipe
   Dim lng_EQ_SET_TYPE_CODE As Long
   Dim lng_EQ_SET_TYPE_NAME As Long
   Dim oldRentCode As String
   Dim cls As clsPipeData
   Dim blnEOF As Boolean
   Dim ORG_From As String
   Dim ORG_To As String
   Dim lDataSummary() As Long
   Dim Qty As String
   Dim EQ_Type As String
   Dim EQ_Name As String
   Dim recordType As String
   Dim k As Long
   Dim count As Long
   Dim sOldEqGrpname As String
   Dim sOldRecordType As String
   Dim sGrpName As String
   LoadData = False

   Call mCArray_EQ_Set_Type.init(CONST_COL_COUNT_EQ_SET_TYPE)
   mCArray.Clear
   mCArray_EQ_Set_Type.Clear
   mCGridEX.Rebind

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then
      GoTo BEFORE_EXIT
   End If

   If Trim$(mskOrgid_from.Text) <> gConstOrgFormat Then
      ORG_From = Format_Org(Trim$(mskOrgid_from.Text), False)
   End If
   
   If Trim$(mskOrgid_To.Text) <> gConstOrgFormat Then
      ORG_To = Format_Org(Trim$(mskOrgid_To.Text), False)
   End If

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", Year) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORDER_NO", num) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FROM_ORG_CODE", ORG_From) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TO_ORG_CODE", ORG_To) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "E1_SrhRecentEquipFrame", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   out_EQ_SET_TYPE_CODE = SASDGetValue(gSaSc, rcode, "EQ_SET_TYPE_CODE")
   out_EQ_SET_TYPE_NAME = SASDGetValue(gSaSc, rcode, "EQ_SET_TYPE_NAME")
   lng_EQ_SET_TYPE_CODE = 1
   lng_EQ_SET_TYPE_NAME = 1
   Data_RowCount = val(SASDGetValue(gSaSc, rcode, ROW_COUNT_2))
   EQ_Set_Type_RowCount = val(SASDGetValue(gSaSc, rcode, ROW_COUNT))
   
   ReDim lDataSummary(EQ_Set_Type_RowCount) As Long
   Set cls = New clsPipeData
   Call cls.init(gSaSc, ColumnPipe, Data_RowCount, col.count, rcode)
   Call cls.SetValue(col.EQ_FRAME_GRP_DESC, "EQ_FRAME_GRP_DESC")
   Call cls.SetValue(col.EQ_FRAME_GRP_NAME, "EQ_FRAME_GRP_NAME")
   Call cls.SetValue(col.EQ_TYPE_CODE, "EQ_TYPE_CODE")
   Call cls.SetValue(col.EQ_SET_TYPE_CODE, "EQ_SET_TYPE_CODE")
   Call cls.SetValue(col.EQ_TYPE_NAME, "EQ_TYPE_NAME")
   Call cls.SetValue(col.Quantity, "QUANTITY")
   Call cls.SetValue(col.RECORD_TYPE, "RECORD_TYPE")
   Call cls.SetValue(col.RENT_GROUP_CODE, "RENT_GROUP_CODE")
   Call cls.SetValue(col.RENT_GROUP_NAME, "RENT_GROUP_NAME")
   
               
    For i = 0 To EQ_Set_Type_RowCount - 1
      EQ_Set_Type_Data(COL_EQ_SET_TYPE.EQ_SET_TYPE_CODE) = Trim$(GetParam(out_EQ_SET_TYPE_CODE, lng_EQ_SET_TYPE_CODE, blnEOF))
      EQ_Set_Type_Data(COL_EQ_SET_TYPE.EQ_SET_TYPE_NAME) = Trim$(GetParam(out_EQ_SET_TYPE_NAME, lng_EQ_SET_TYPE_NAME, blnEOF))
      
      mCArray_EQ_Set_Type.Add EQ_Set_Type_Data
    Next i

   Call InitGrid
   count = 1
   ReDim data(col.count + EQ_Set_Type_RowCount) As String
   For j = 0 To Data_RowCount - 1
      
      sGrpName = cls.GetValue(col.EQ_FRAME_GRP_NAME)
      recordType = cls.GetValue(col.RECORD_TYPE)
      
      
      If recordType = "1" And sOldRecordType = "2" And k <> mCArray_EQ_Set_Type.ItemCount Then
         data(EQ_FRAME_GRP_NAME) = sOldEqGrpname & " ผลรวม"
         data(col.RECORD_TYPE) = sOldRecordType
         data(col.TMP_CODE) = ""
         data(col.RENT_GROUP_NAME) = ""
         mCArray.Add data
         ReDim data(col.count + EQ_Set_Type_RowCount) As String
      End If
      
      data(col.ORDER_NO) = count
      data(col.EQ_FRAME_GRP_NAME) = sGrpName
      
      data(col.TMP_CODE) = cls.GetValue(col.EQ_TYPE_CODE) & "-" & cls.GetValue(col.RENT_GROUP_CODE)
      data(col.RECORD_TYPE) = recordType
      sOldRecordType = recordType
      data(col.RENT_GROUP_NAME) = cls.GetValue(col.RENT_GROUP_NAME)
      Qty = cls.GetValue(col.Quantity)
      EQ_Type = cls.GetValue(col.EQ_SET_TYPE_CODE)
      
         
      If data(col.EQ_FRAME_GRP_NAME) = sOldEqGrpname Then
         data(col.EQ_FRAME_GRP_NAME) = ""
         data(col.ORDER_NO) = ""
      Else
         sOldEqGrpname = data(col.EQ_FRAME_GRP_NAME)
         data(col.ORDER_NO) = count
         count = count + 1
      End If
      
      
      If recordType = "2" Then
         For k = 1 To mCArray_EQ_Set_Type.ItemCount
            If EQ_Type = mCArray_EQ_Set_Type(k, COL_EQ_SET_TYPE.EQ_SET_TYPE_CODE) Then
               EQ_Name = mCArray_EQ_Set_Type(k, COL_EQ_SET_TYPE.EQ_SET_TYPE_NAME)
               EQ_Name = "อัตรากำลัง" & EQ_Name
               data((k) + CONST_COL_COUNT_EQ_SET_TYPE + 1) = Format_Number(Qty, 0)
               
               lDataSummary(k - 1) = lDataSummary(k - 1) + Qty
               
               Exit For
            End If
         Next k
      Else
         k = 0
      End If
      If k = mCArray_EQ_Set_Type.ItemCount Or j = Data_RowCount - 1 Then
         data(col.EQ_FRAME_GRP_NAME) = sOldEqGrpname & " ผลรวม"
         
         data(col.TMP_CODE) = ""
         data(col.RENT_GROUP_NAME) = ""
      End If

 
      If (j = Data_RowCount - 1 Or k = 0 Or k = mCArray_EQ_Set_Type.ItemCount) And (oldRentCode <> data(col.TMP_CODE)) Then
         
         mCArray.Add data
         oldRentCode = data(col.TMP_CODE)
         ReDim data(col.count + EQ_Set_Type_RowCount) As String
      End If
      
      If j = Data_RowCount - 1 Then
         ReDim data(col.count + EQ_Set_Type_RowCount) As String
         data(col.EQ_FRAME_GRP_NAME) = "ผลรวมทั้งหมด"
         For k = 1 To mCArray_EQ_Set_Type.ItemCount
            data(CONST_COL_COUNT_EQ_SET_TYPE + (k) + 1) = lDataSummary(k - 1)
         Next k
         
         mCArray.Add data
      End If
      
      
      
   Next j

   mCGridEX.Rebind
   LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataInsurPurchase")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function


Private Function FillNullColumn(ByRef data() As String)
On Error GoTo ErrHandle
Dim i As Long
 
   For i = 1 To mCArray_EQ_Set_Type.ItemCount
      If data(col.RENT_GROUP_NAME + i) = "" Then data(col.RENT_GROUP_NAME + i) = "0"
   Next i
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillNullColumn")
   Err.Raise gErrhandler.LastErrNo, "FillNullColumn", gErrhandler.LastErrMsg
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

   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   Set mCArray_EQ_Set_Type = New CgrdArray

   Call InitForm_Style(Me, True, True)
   Call InitGrid
   Call LoadDataYear

   lblyear.Caption = Year
   lblNum.Caption = num
   
   mskOrgid_from.Text = Format_OrgAddress(gUser.ORG_FULLCODE)
   txtOrgName_From.Text = gUser.Org_Name
'   txtYear.Text = gUser.Default_Budget_Year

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
   Set mCGridEX = Nothing
   Set mCArray = Nothing
   Set mCArray_EQ_Set_Type = Nothing
   Set frmEMSS188 = Nothing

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
      mCGridEX.Rebind
      GoTo BEFORE_EXIT:
   End If

   If Not LoadData Then
      mCArray.Clear
      mCGridEX.Rebind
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
      
      Dim data(CONST_COL_COUNT) As String
      Dim ColIndex As Long
   
      For ColIndex = 1 To grdData.Columns.count
         data(ColIndex - 1) = grdData.Columns(ColIndex).Caption
      Next ColIndex
      mCArray.Add data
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

Private Sub MskOrgid_from_Change()
On Error GoTo ErrHandle

   txtOrgName_From.Text = ""
   mCArray.Clear
   mCGridEX.Rebind
   cmdPrint.enabled = False
   chkToFile.value = False
   txtToFile.Text = ""
   txtToFile.Locked = True
   Frame3.enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskOrgid_from_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgid_from_GotFocus()
On Error GoTo ErrHandle

   If Trim$(mskOrgid_from.Text) <> gConstOrgFormat Then Call SetHighLightMaskEdBox(mskOrgid_from)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgId_From_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskOrgid_from_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode = 13 Then
      If mskOrgid_from = gConstOrgFormat Then
         GoTo BEFORE_EXIT
      End If
      If Not Validate_Org(mskOrgid_from, , "ศูนย์เครื่องจักรกลต้นสังกัดเริ่มต้น") Then mLock.UnlockUI: mskOrgid_from.SetFocus: GoTo BEFORE_EXIT
      If Not LoadDataOrg(mskOrgid_from, txtOrgName_From, "ศูนย์เครื่องจักรกลต้นสังกัดเริ่มต้น") Then mLock.UnlockUI: mskOrgid_from.SetFocus: GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskOrgid_from_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrgid_From_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call MycmdOrg_idClick(mskOrgid_from, txtOrgName_From)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrgid_From_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskOrgid_To_Change()
On Error GoTo ErrHandle

   txtOrgName_To.Text = ""
   mCArray.Clear
   mCGridEX.Rebind
   cmdPrint.enabled = False
   chkToFile.value = False
   txtToFile.Text = ""
   txtToFile.Locked = True
   Frame3.enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskOrgid_To_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskOrgid_To_GotFocus()
On Error GoTo ErrHandle

   If Trim$(mskOrgid_To.Text) <> gConstOrgFormat Then Call SetHighLightMaskEdBox(mskOrgid_To)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgId_To_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskOrgid_To_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode = 13 Then
      If mskOrgid_To = gConstOrgFormat Then
         GoTo BEFORE_EXIT
      End If
      If Not Validate_Org(mskOrgid_To, , "ศูนย์เครื่องจักรกลต้นสังกัดสิ้นสุด") Then mLock.UnlockUI: mskOrgid_To.SetFocus: GoTo BEFORE_EXIT
      If Not LoadDataOrg(mskOrgid_To, txtOrgName_To, "ศูนย์เครื่องจักรกลต้นสังกัดสิ้นสุด") Then mLock.UnlockUI: mskOrgid_To.SetFocus: GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskOrgid_To_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrgid_To_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call MycmdOrg_idClick(mskOrgid_To, txtOrgName_To)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrgid_To_Click")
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

   Dim errCode As Long
   
'#############  Load Form Preview ################
   Load frmPreview
   
   Set mClsReport = New clsRptEMSS188

   Set mClsReport.VSPrinter = frmPreview.mSVSP
   Set mClsReport.CGridArray = mCArray
   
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
