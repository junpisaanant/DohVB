VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmEMSS161 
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
   Begin VB.Frame Frame3 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00FF0000&
      Height          =   585
      Left            =   1380
      TabIndex        =   28
      Top             =   6510
      Width           =   6045
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลง File :"
         Height          =   285
         Left            =   120
         TabIndex        =   16
         Top             =   210
         Width           =   1095
      End
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Height          =   375
         Left            =   5400
         TabIndex        =   18
         Top             =   150
         Width           =   375
      End
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1230
         TabIndex        =   17
         Top             =   180
         Width           =   4095
         _extentx        =   7223
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   14737632
         disableforecolor=   16777215
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS161.frx":0000
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10335
      TabIndex        =   19
      Top             =   6600
      Width           =   1335
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   0
      TabIndex        =   15
      Top             =   6600
      Width           =   1335
   End
   Begin VB.Frame Frame4 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   2235
      Left            =   0
      TabIndex        =   20
      Top             =   -30
      Width           =   11715
      Begin VB.ComboBox cboAuditType 
         Height          =   315
         Left            =   4590
         Style           =   2  'Dropdown List
         TabIndex        =   37
         Top             =   300
         Width           =   1365
      End
      Begin VB.ComboBox cboComment 
         Height          =   315
         Left            =   2040
         Style           =   2  'Dropdown List
         TabIndex        =   11
         Top             =   1800
         Width           =   3285
      End
      Begin VB.ComboBox cboSort 
         Height          =   315
         Left            =   7155
         TabIndex        =   12
         Top             =   1800
         Width           =   3045
      End
      Begin VB.ComboBox cboEquipStatus 
         Height          =   315
         Left            =   2040
         Style           =   2  'Dropdown List
         TabIndex        =   9
         Top             =   1440
         Width           =   3285
      End
      Begin VB.ComboBox cboEquipIndicator 
         Height          =   315
         Left            =   7155
         Style           =   2  'Dropdown List
         TabIndex        =   10
         Top             =   1440
         Width           =   3045
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   10350
         TabIndex        =   13
         Top             =   300
         Width           =   1215
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   10350
         TabIndex        =   14
         Top             =   660
         Width           =   1215
      End
      Begin VB.CommandButton cmdOrgId_From 
         Caption         =   "..."
         Height          =   300
         Left            =   2920
         Style           =   1  'Graphical
         TabIndex        =   6
         TabStop         =   0   'False
         Top             =   1060
         Width           =   315
      End
      Begin VB.CommandButton cmdIn_id 
         Caption         =   "..."
         Height          =   300
         Left            =   2920
         Style           =   1  'Graphical
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   690
         Width           =   315
      End
      Begin VB.CommandButton cmdIn_id_to 
         Caption         =   "..."
         Height          =   300
         Left            =   7155
         Style           =   1  'Graphical
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   690
         Width           =   315
      End
      Begin VB.CommandButton cmdOrgid_To 
         Caption         =   "..."
         Height          =   300
         Left            =   7155
         Style           =   1  'Graphical
         TabIndex        =   8
         TabStop         =   0   'False
         Top             =   1060
         Width           =   315
      End
      Begin EMS.SmartTextBox txtEngId_From 
         Height          =   315
         Left            =   2040
         TabIndex        =   1
         Top             =   690
         Width           =   855
         _extentx        =   1508
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         inputstyle      =   1
         maxvalue        =   0
         maxlength       =   2
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS161.frx":002C
      End
      Begin EMS.SmartTextBox txtEngName_from 
         Height          =   315
         Left            =   3300
         TabIndex        =   21
         TabStop         =   0   'False
         Top             =   690
         Width           =   2655
         _extentx        =   4683
         _extenty        =   556
         backcolor       =   14737632
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         enabled         =   0   'False
         locked          =   -1  'True
         maxvalue        =   0
         maxlength       =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS161.frx":0058
      End
      Begin EMS.SmartTextBox txtOrgName_From 
         Height          =   315
         Left            =   3300
         TabIndex        =   22
         TabStop         =   0   'False
         Top             =   1060
         Width           =   2655
         _extentx        =   4683
         _extenty        =   556
         backcolor       =   14737632
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         enabled         =   0   'False
         locked          =   -1  'True
         maxvalue        =   0
         maxlength       =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS161.frx":0084
      End
      Begin EMS.SmartTextBox txtOrgName_To 
         Height          =   315
         Left            =   7515
         TabIndex        =   23
         TabStop         =   0   'False
         Top             =   1065
         Width           =   2655
         _extentx        =   4683
         _extenty        =   556
         backcolor       =   14737632
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         enabled         =   0   'False
         locked          =   -1  'True
         maxvalue        =   0
         maxlength       =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS161.frx":00B0
      End
      Begin EMS.SmartTextBox txtEngId_To 
         Height          =   315
         Left            =   6255
         TabIndex        =   3
         Top             =   690
         Width           =   855
         _extentx        =   1508
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         inputstyle      =   1
         maxvalue        =   0
         maxlength       =   2
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS161.frx":00DC
      End
      Begin EMS.SmartTextBox txtEngName_to 
         Height          =   315
         Left            =   7515
         TabIndex        =   24
         TabStop         =   0   'False
         Top             =   690
         Width           =   2655
         _extentx        =   4683
         _extenty        =   556
         backcolor       =   14737632
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         enabled         =   0   'False
         locked          =   -1  'True
         maxvalue        =   0
         maxlength       =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS161.frx":0108
      End
      Begin MSMask.MaskEdBox mskOrgid_from 
         Height          =   300
         Left            =   2040
         TabIndex        =   5
         Top             =   1060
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
         Left            =   6255
         TabIndex        =   7
         Top             =   1065
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtYear 
         Height          =   315
         Left            =   2040
         TabIndex        =   0
         Top             =   330
         Width           =   855
         _extentx        =   1508
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         inputstyle      =   1
         maxvalue        =   0
         maxlength       =   4
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS161.frx":0134
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ประจำปี/ระหว่างปี"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3270
         TabIndex        =   36
         Top             =   360
         Width           =   1230
      End
      Begin VB.Label lblComment 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ความเห็นกรรมการ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   645
         TabIndex        =   35
         Top             =   1800
         Width           =   1335
      End
      Begin VB.Label lblSort 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการเรียง"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   5955
         TabIndex        =   34
         Top             =   1800
         Width           =   1155
      End
      Begin VB.Label lblYear 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ปีงบประมาณ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1050
         TabIndex        =   33
         Top             =   330
         Width           =   870
      End
      Begin VB.Label lblEquipIndicator 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ดัชนีสภาพเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   5475
         TabIndex        =   32
         Top             =   1440
         Width           =   1635
      End
      Begin VB.Label lblEquipStatus 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "สถานะเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   585
         TabIndex        =   31
         Top             =   1440
         Width           =   1380
      End
      Begin VB.Label lblEngId 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "รหัสเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   795
         TabIndex        =   30
         Top             =   690
         Width           =   1200
      End
      Begin VB.Label lblOrgId 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ศูนย์เครื่องจักรกลต้นสังกัด"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   120
         TabIndex        =   29
         Top             =   1060
         Width           =   1875
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   5880
         TabIndex        =   26
         Top             =   690
         Width           =   315
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   5880
         TabIndex        =   25
         Top             =   1060
         Width           =   315
      End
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
      Height          =   4305
      Left            =   0
      TabIndex        =   27
      Top             =   2190
      Width           =   11715
      _ExtentX        =   20664
      _ExtentY        =   7594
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
      FormatStyle(1)  =   "frmEMSS161.frx":0160
      FormatStyle(2)  =   "frmEMSS161.frx":02BC
      FormatStyle(3)  =   "frmEMSS161.frx":036C
      FormatStyle(4)  =   "frmEMSS161.frx":0420
      FormatStyle(5)  =   "frmEMSS161.frx":04F8
      FormatStyle(6)  =   "frmEMSS161.frx":05B0
      FormatStyle(7)  =   "frmEMSS161.frx":0690
      ImageCount      =   0
      PrinterProperties=   "frmEMSS161.frx":06B0
   End
End
Attribute VB_Name = "frmEMSS161"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmEMSS161"
Private Const SCREEN_ID = "EMSS161"
Private Const TITLE_NAME = "สืบค้นการตรวจสอบครุภัณฑ์ประจำปี/ตรวจสอบสภาพระหว่างปี"
Private Const FilterPic = "CSV (*.csv)|*.csv|Text (*.txt)|*.txt"

Private Const COMMENT_INV_CODE = "1"
Private Const COMMENT_INV_NAME = "ควรเก็บไว้ใช้งาน"
Private Const COMMENT_SALE_CODE = "2"
Private Const COMMENT_SALE_NAME = "ควรจำหน่าย"
Private Const COMMENT_TRANSFER_CODE = "3"
Private Const COMMENT_TRANSFER_NAME = "ควรโอน"

Private mClsReport As clsReport
Private mErrCode As Long
Private mLock As clsLockUI
Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Private mCArray_EquipStatus As CgrdArray
Private mCArray_EquipIndicator As CgrdArray

Private Const CONST_COL_COUNT = 6
Private Const CONST_COL_COUNT_EQUIP_STATUS = 2
Private Const CONST_COL_COUNT_EQUIP_INDICATOR = 2

Private Enum COL
   ORDER_NO = 0
   DOH_NO
   AUDIT_TYPE_NAME
   AUDIT_NO
   ORG_FULLCODE
   Org_Name
   EQ_IND_DESC
   FLAG_OPINION

  'Hide

   EQ_IND_ID
   count
End Enum

Private Enum COL_EQUIP_STATUS
   EQUIP_STATUS = 0
   EQUIP_STATUS_NAME
End Enum

Private Enum COL_EQUIP_INDICATOR
   EQ_IND_ID = 0
   EQ_IND_DESC
End Enum

'==================================== SUB PROGRAM ==============================

Private Function initGrid() As Boolean
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 2, jgexAlignCenter)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 4, jgexAlignCenter)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประจำปี/ระหว่างปี", 3, jgexAlignCenter)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ระหว่างปี ครั้งที่", 2, jgexAlignCenter)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสศูนย์เครื่องจักรกลต้นสังกัด", 6, jgexAlignCenter)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อศูนย์เครื่องจักรกลต้นสังกัด", 6, jgexAlignLeft)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สภาพดัชนี", 4, jgexAlignLeft)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ความเห็นกรรมการ", 4, jgexAlignLeft)

   m_TotalWidth = 32

   Call modUtil.CrateGrid(grdData, m_GXColumns, m_TotalWidth, 400)
   Call mCArray.init(COL.count)
   Call mCGridEX.InitObject(grdData, mCArray, , False)

   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True
   grdData.AllowEdit = False

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "initGrid")
   Err.Raise gErrhandler.LastErrNo, "initGrid", gErrhandler.LastErrMsg
End Function

Private Sub ClearField()
On Error GoTo ErrHandle

   Dim obj As control
   For Each obj In Me
       If (TypeOf obj Is SmartTextBox) Then
           obj.Text = ""
       End If
       
      If TypeOf obj Is ComboBox Then
         obj.listindex = -1
      End If
      
      If TypeOf obj Is MaskEdBox Then
         obj.Text = ClearMskEd(obj)
      End If
      
   Next obj
   

   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   cmdPrint.enabled = False
   cmdToFile.enabled = False
   chkToFile.value = False
   txtToFile.Text = ""
   txtToFile.Locked = True
   Frame3.enabled = False

   mLock.UnlockUI
   txtEngId_From.SetFocus

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Function ValidateEng_id(ByRef txt As control, ByRef txtName As control, ByRef sDetail As String) As Boolean
On Error GoTo ErrHandle
Dim sName As String

   ValidateEng_id = False

   If Trim$(txt.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, sDetail, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txt.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not IsNumeric(txt.Text) Or Len(Trim$(txt.Text)) < 2 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, sDetail, , "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txt.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If txtName.Text = "" Then
      If Not LoadDataEng_id(txt.Text, sName) Then
         mLock.UnlockUI
         txt.SetFocus
         GoTo BEFORE_EXIT
      Else
         txtName.Text = sName
      End If
   End If

   ValidateEng_id = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateEng_id")
   Err.Raise gErrhandler.LastErrNo, "ValidateEng_id", gErrhandler.LastErrMsg
End Function

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False
   
   Dim ENG_ID_FROM As String
   Dim ENG_ID_TO As String
   Dim ORG_ID_FROM As String
   Dim ORG_ID_TO As String
   Dim isFromSetFocus As Boolean
   
   ENG_ID_FROM = Trim$(txtEngId_From.Text)
   ENG_ID_TO = Trim$(txtEngId_To.Text)
   ORG_ID_FROM = Trim$(mskOrgid_from.Text)
   ORG_ID_TO = Trim$(mskOrgid_To.Text)

   If Trim$(txtYear.Text) = "" Then
      Call GetResMsg(0, GetMsg(Require_Condition), lblYear.Caption, vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If cboSort.listindex = -1 Then
      Call GetResMsg(0, GetMsg(Missing_Data, "เงื่อนไขการเรียง "), lblSort.Caption, vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      cboSort.SetFocus
      GoTo BEFORE_EXIT
   End If

   '******************ENG_ID***************'
   If ENG_ID_FROM <> "" Then
      If Not ValidateEng_id(txtEngId_From, txtEngName_from, lblEngId.Caption & "เริ่มต้น") Then GoTo BEFORE_EXIT
      If ENG_ID_TO = "" Then
         txtEngId_To.Text = txtEngId_From.Text
         If Not ValidateEng_id(txtEngId_To, txtEngName_to, lblEngId.Caption & "สิ้นสุด") Then GoTo BEFORE_EXIT
      End If
   End If
   If ENG_ID_TO <> "" Then
      If Not ValidateEng_id(txtEngId_To, txtEngName_to, lblEngId.Caption & "สิ้นสุด") Then GoTo BEFORE_EXIT
      If ENG_ID_FROM = "" Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblEngId.Caption, vbNewLine & "กรุณาใส่รหัสเริ่มต้นก่อนรหัสสิ้นสุด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtEngId_From.SetFocus
         GoTo BEFORE_EXIT
      End If
      If val(ENG_ID_FROM) > val(ENG_ID_TO) Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblEngId.Caption, vbNewLine & "กรุณาใส่รหัสเริ่มต้นน้อยกว่าหรือเท่ากับรหัสสิ้นสุด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtEngId_To.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If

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

Private Function LoadDataEng_id(ByRef sEng_id As String, sName As String) As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim sData As String
   Dim sChek As String
   Dim sID As String
   Dim sType As String

   LoadDataEng_id = False

   sID = Trim$(sEng_id)

   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE", sID) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "E1_GetEquipType", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode, , , , lblEngId.Caption) Then GoTo BEFORE_EXIT

   'Output Data
   sName = gSaSc.SASDGetValue(rcode, "EQ_TYPE_NAME")

   LoadDataEng_id = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataEng_id")
   Err.Raise gErrhandler.LastErrNo, "LoadDataEng_id", gErrhandler.LastErrMsg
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

Private Function LoadDataComment() As Boolean
On Error GoTo ErrHandle
   
   LoadDataComment = False
   cboComment.AddItem "ทั้งหมด"
   cboComment.AddItem COMMENT_INV_NAME
   cboComment.AddItem COMMENT_SALE_NAME
   cboComment.AddItem COMMENT_TRANSFER_NAME

   LoadDataComment = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataComment")
   Err.Raise gErrhandler.LastErrNo, "LoadEquip_Indicator", gErrhandler.LastErrMsg
End Function

Private Function LoadDataSort() As Boolean
On Error GoTo ErrHandle

   cboSort.AddItem "ศูนย์เครื่องจักรกลต้นสังกัด"
   cboSort.AddItem "หมายเลขเครื่องจักรกล"

   cboAuditType.AddItem "ประจำปี"
   cboAuditType.AddItem "ระหว่างปี"
   cboAuditType.AddItem "ทั้งหมด"
   cboAuditType.listindex = 2
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataSort")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function LoadDataEquipIndicator() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim pdata(CONST_COL_COUNT_EQUIP_STATUS) As String
   Dim i As Long

   LoadDataEquipIndicator = False

   Call mCArray_EquipIndicator.init(CONST_COL_COUNT_EQUIP_INDICATOR)
   mCArray_EquipIndicator.Clear

   cboEquipIndicator.Clear

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then
      GoTo BEFORE_EXIT
   End If

   If Not modUtil.CallService(gSaSc, "E8_LstEquipIndicator", pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   RowCount = val(SASDGetValue(gSaSc, rcode, ROW_COUNT))
   cboEquipIndicator.AddItem "ทั้งหมด"
   For i = 0 To RowCount - 1
      pdata(COL_EQUIP_INDICATOR.EQ_IND_ID) = SASDGetValue_Array(gSaSc, rcode, "EQ_IND_ID", i)
      pdata(COL_EQUIP_INDICATOR.EQ_IND_DESC) = SASDGetValue_Array(gSaSc, rcode, "EQ_IND_DESC", i)

      mCArray_EquipIndicator.Add pdata
      Call cboEquipIndicator.AddItem(pdata(COL_EQUIP_INDICATOR.EQ_IND_DESC), i + 1)
   Next

   LoadDataEquipIndicator = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataEquipIndicator")
   Err.Raise gErrhandler.LastErrNo, "LoadEquip_Indicator", gErrhandler.LastErrMsg
End Function

Private Function LoadDataEquipStatus() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim sData As String
   Dim pdata(CONST_COL_COUNT_EQUIP_STATUS) As String
   Dim i As Long

   'ข้อมูลสำหรับเก็บลง pipe
   Dim out_EQ_STATUS As String
   Dim out_EQ_STATUS_NAME As String

   'ตัวเลขบอกลำดับข้อมูลบน pipe
   Dim lng_EQ_STATUS As Long
   Dim lng_EQ_STATUS_NAME As Long
   Dim blnEOF As Boolean

   LoadDataEquipStatus = False

   Call mCArray_EquipStatus.init(CONST_COL_COUNT_EQUIP_STATUS)
   mCArray_EquipStatus.Clear

   cboEquipStatus.Clear

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then
      GoTo BEFORE_EXIT
   End If

   If Not modUtil.CallService(gSaSc, "E1_LstEquipStatus", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   out_EQ_STATUS = SASDGetValue(gSaSc, rcode, "EQ_STATUS")
   out_EQ_STATUS_NAME = SASDGetValue(gSaSc, rcode, "EQ_STATUS_NAME")
   RowCount = val(SASDGetValue(gSaSc, rcode, ROW_COUNT))

   lng_EQ_STATUS = 1
   lng_EQ_STATUS_NAME = 1
   cboEquipStatus.AddItem "ทั้งหมด"
   pdata(COL_EQUIP_STATUS.EQUIP_STATUS) = ""
   pdata(COL_EQUIP_STATUS.EQUIP_STATUS_NAME) = "ทั้งหมด"
   mCArray_EquipStatus.Add pdata
   For i = 0 To RowCount - 1
      pdata(COL_EQUIP_STATUS.EQUIP_STATUS) = Trim$(GetParam(out_EQ_STATUS, lng_EQ_STATUS, blnEOF))
      pdata(COL_EQUIP_STATUS.EQUIP_STATUS_NAME) = Trim$(GetParam(out_EQ_STATUS_NAME, lng_EQ_STATUS_NAME, blnEOF))

      mCArray_EquipStatus.Add pdata
      Call cboEquipStatus.AddItem(pdata(COL_EQUIP_STATUS.EQUIP_STATUS_NAME))
   Next i

   LoadDataEquipStatus = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataEquipStatus")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function LoadData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim sData As String
   Dim pdata(COL.count) As String
   Dim i As Long
   Dim cls As clsPipeData
   Dim Year As String
   Dim EQ_Type_From As String
   Dim EQ_Type_To As String
   Dim ORG_From As String
   Dim ORG_To As String
   Dim EquipIndicator As String
   Dim EquipStatus As String
   Dim Sort As String
   Dim Comment As String

   Dim blnEOF As Boolean

   LoadData = False

   mCArray.Clear
   mCGridEX.Rebind

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then
      GoTo BEFORE_EXIT
   End If

   Year = Trim$(txtYear.Text)
   EQ_Type_From = Trim$(txtEngId_From.Text)
   EQ_Type_To = Trim$(txtEngId_To.Text)

   If Trim$(mskOrgid_from.Text) <> gConstOrgFormat Then
      ORG_From = Format_Org(Trim$(mskOrgid_from.Text), False)
   End If
   If Trim$(mskOrgid_To.Text) <> gConstOrgFormat Then
      ORG_To = Format_Org(Trim$(mskOrgid_To.Text), False)
   End If

   If cboEquipIndicator.listindex > 0 Then
      EquipIndicator = mCArray_EquipIndicator(cboEquipIndicator.listindex, COL_EQUIP_INDICATOR.EQ_IND_ID)
   End If

   If cboEquipStatus.listindex > 0 Then
      EquipStatus = mCArray_EquipStatus(cboEquipStatus.listindex, COL_EQUIP_STATUS.EQUIP_STATUS)
   End If
   
   If cboSort.listindex <> -1 Then
      Sort = cboSort.listindex + 1
   End If
   
   If cboComment.listindex > 0 Then
      Comment = cboComment.listindex
   End If
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", Year) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FROM_EQ_TYPE_CODE", EQ_Type_From) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TO_EQ_TYPE_CODE", EQ_Type_To) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FROM_ORG_CODE", ORG_From) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TO_ORG_CODE", ORG_To) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_IND_ID", EquipIndicator) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_STATUS", EquipStatus) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FLAG_OPINION", Comment) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORDER_BY", Sort) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", cboAuditType.listindex + 1) Then GoTo BEFORE_EXIT
   

   If Not modUtil.CallService(gSaSc, "E1_SrhEquipAuditDetail", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   RowCount = val(SASDGetValue(gSaSc, rcode, ROW_COUNT))
   Set cls = New clsPipeData
   If Not cls.init(gSaSc, ColumnPipe, RowCount, COL.count, rcode) Then GoTo BEFORE_EXIT
   Call cls.SetValue(COL.ORG_FULLCODE, "ORG_FULLCODE")
   Call cls.SetValue(COL.Org_Name, "ORG_NAME")
   Call cls.SetValue(COL.DOH_NO, "DOH_NO")
   Call cls.SetValue(COL.EQ_IND_ID, "EQ_IND_ID")
   Call cls.SetValue(COL.EQ_IND_DESC, "EQ_IND_DESC")
   Call cls.SetValue(COL.FLAG_OPINION, "FLAG_OPINION")
   Call cls.SetValue(COL.AUDIT_TYPE_NAME, "AUDIT_TYPE_NAME")
   Call cls.SetValue(COL.AUDIT_NO, "AUDIT_NO")


   For i = 0 To RowCount - 1
      pdata(COL.ORDER_NO) = i + 1
      pdata(COL.ORG_FULLCODE) = Format_Org(cls.GetValue(COL.ORG_FULLCODE))
      pdata(COL.Org_Name) = cls.GetValue(COL.Org_Name)
      pdata(COL.DOH_NO) = Format_Machine(cls.GetValue(COL.DOH_NO))
      pdata(COL.EQ_IND_ID) = cls.GetValue(COL.EQ_IND_ID)
      pdata(COL.EQ_IND_DESC) = cls.GetValue(COL.EQ_IND_DESC)
      
      pdata(COL.AUDIT_TYPE_NAME) = cls.GetValue(COL.AUDIT_TYPE_NAME)
      pdata(COL.AUDIT_NO) = cls.GetValue(COL.AUDIT_NO)
      
      pdata(COL.FLAG_OPINION) = cls.GetValue(COL.FLAG_OPINION)
      Select Case pdata(COL.FLAG_OPINION)
         Case COMMENT_INV_CODE:  pdata(COL.FLAG_OPINION) = COMMENT_INV_NAME
         Case COMMENT_SALE_CODE:  pdata(COL.FLAG_OPINION) = COMMENT_SALE_NAME
         Case COMMENT_TRANSFER_CODE:  pdata(COL.FLAG_OPINION) = COMMENT_TRANSFER_NAME
      End Select
      
      mCArray.Add pdata
   Next i

   mCGridEX.Rebind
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

   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   Set mCArray_EquipStatus = New CgrdArray
   Set mCArray_EquipIndicator = New CgrdArray

   Call InitForm_Style(Me, True, True)
   Call initGrid
   Call LoadDataEquipStatus
   Call LoadDataEquipIndicator
   Call LoadDataComment
   Call LoadDataSort
   
   mskOrgid_from.Text = Format_OrgAddress(gUser.ORG_FULLCODE)
   txtOrgName_From.Text = gUser.Org_Name
   txtYear.Text = gUser.Default_Budget_Year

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
   Set mCArray_EquipStatus = Nothing
   Set mCArray_EquipIndicator = Nothing
   Set frmEMSS161 = Nothing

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

Private Sub txtEngid_From_Change()
On Error GoTo ErrHandle

   txtEngName_from.Text = ""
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
   Call gErrhandler.LogError(MODULE_NAME, "txtEngId_From_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEngid_From_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtEngId_From)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEngId_From_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEngid_From_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode = "13" Then
      If Trim$(txtEngId_From.Text) = "" Then
         GoTo BEFORE_EXIT
      End If
      If Not ValidateEng_id(txtEngId_From, txtEngName_from, "รหัสเครื่องจักรเริ่มต้น") Then GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEngid_From_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdIn_id_Click()
On Error GoTo ErrHandle
Dim frm As frmEMSS129
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Screen.MousePointer = vbHourglass
   Set frm = New frmEMSS129
   Load frm
   If Not frm.LoadFormCancel Then
      frm.Show vbModal
      If Not frm.SelectCancel Then
         txtEngId_From.Text = frm.gId
         txtEngName_from.Text = frm.gDesc
      End If
      Unload frm
   Else
      Unload frm
   End If

BEFORE_EXIT:
   Screen.MousePointer = vbDefault
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdIn_id_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEngid_To_Change()
On Error GoTo ErrHandle

   txtEngName_to.Text = ""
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
   Call gErrhandler.LogError(MODULE_NAME, "txtEngId_To_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEngid_To_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtEngId_To)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEngId_To_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEngid_To_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode = "13" Then
      If Trim$(txtEngId_To.Text) = "" Then
         GoTo BEFORE_EXIT
      End If
      If Not ValidateEng_id(txtEngId_To, txtEngName_to, "รหัสเครื่องจักรสิ้นสุด") Then GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEngid_To_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdIn_id_to_Click()
On Error GoTo ErrHandle
Dim frm As frmEMSS129
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Screen.MousePointer = vbHourglass
   Set frm = New frmEMSS129
   Load frm
   If Not frm.LoadFormCancel Then
      frm.Show vbModal
      If Not frm.SelectCancel Then
         txtEngId_To.Text = frm.gId
         txtEngName_to.Text = frm.gDesc
      End If
      Unload frm
   Else
      Unload frm
   End If

BEFORE_EXIT:
   Screen.MousePointer = vbDefault
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdIn_id_to_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_Change()
On Error GoTo ErrHandle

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
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboEquipStatus_Click()
On Error GoTo ErrHandle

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
   Call gErrhandler.LogError(MODULE_NAME, "cboEquipStatus_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboComment_Click()
On Error GoTo ErrHandle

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
   Call gErrhandler.LogError(MODULE_NAME, "cboComment_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboEquipIndicator_Click()
On Error GoTo ErrHandle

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
   Call gErrhandler.LogError(MODULE_NAME, "cboEquipIndicator_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboSort_Click()
On Error GoTo ErrHandle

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
   Call gErrhandler.LogError(MODULE_NAME, "cboSort_Click")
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
   Dim tmpArr As CgrdArray
   Dim errCode As Long

'#############  Load Form Preview ################
   Load frmPreview
   Set tmpArr = New CgrdArray
   Set mClsReport = New clsRptEMSS161
   Call CloneCGridArray(mCArray, tmpArr)
   
   Set mClsReport.VSPrinter = frmPreview.mSVSP
   Set mClsReport.CGridArray = tmpArr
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
   Set tmpArr = Nothing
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
