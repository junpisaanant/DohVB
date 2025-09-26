VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmEMSS166 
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
   Begin VB.Frame Frame3 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00FF0000&
      Height          =   585
      Left            =   1380
      TabIndex        =   32
      Top             =   6510
      Width           =   6045
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Height          =   375
         Left            =   5400
         TabIndex        =   22
         Top             =   150
         Width           =   375
      End
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลง File :"
         Height          =   285
         Left            =   120
         TabIndex        =   20
         Top             =   210
         Width           =   1095
      End
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1290
         TabIndex        =   21
         Top             =   180
         Width           =   4020
         _extentx        =   7091
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   14737632
         disableforecolor=   16777215
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         fixlength       =   0
         textfont        =   "frmEMSS166.frx":0000
         textfont        =   "frmEMSS166.frx":002C
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10290
      TabIndex        =   23
      Top             =   6600
      Width           =   1335
   End
   Begin VB.CommandButton cmdPrintDetail 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   0
      TabIndex        =   19
      Top             =   6600
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   2145
      Left            =   45
      TabIndex        =   24
      Top             =   30
      Width           =   11625
      Begin EMS.SmartTextBox txtToRentGroupName 
         Height          =   315
         Left            =   7560
         TabIndex        =   40
         Top             =   990
         Width           =   2475
         _extentx        =   4366
         _extenty        =   556
         backcolor       =   14737632
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         maxlength       =   0
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         fixlength       =   0
         textfont        =   "frmEMSS166.frx":0058
         textfont        =   "frmEMSS166.frx":0084
      End
      Begin EMS.SmartTextBox txtToRentGroupCode 
         Height          =   315
         Left            =   6300
         TabIndex        =   8
         Top             =   960
         Width           =   855
         _extentx        =   1508
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         maxlength       =   2
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         fixlength       =   0
         textfont        =   "frmEMSS166.frx":00B0
         textfont        =   "frmEMSS166.frx":00DC
         alignment       =   2
         alignment       =   2
      End
      Begin EMS.SmartTextBox txtFromRentGroupName 
         Height          =   315
         Left            =   3405
         TabIndex        =   39
         Top             =   990
         Width           =   2475
         _extentx        =   4366
         _extenty        =   556
         backcolor       =   14737632
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         maxlength       =   0
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         fixlength       =   0
         textfont        =   "frmEMSS166.frx":0108
         textfont        =   "frmEMSS166.frx":0134
      End
      Begin EMS.SmartTextBox txtFromRentGroupCode 
         Height          =   315
         Left            =   2160
         TabIndex        =   6
         Top             =   990
         Width           =   855
         _extentx        =   1508
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         maxlength       =   2
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         fixlength       =   0
         textfont        =   "frmEMSS166.frx":0160
         textfont        =   "frmEMSS166.frx":018C
         alignment       =   2
         alignment       =   2
      End
      Begin VB.CommandButton cmdToRentGroupCode 
         Caption         =   "..."
         Height          =   300
         Left            =   7200
         TabIndex        =   9
         Top             =   990
         Width           =   315
      End
      Begin VB.CommandButton cmdFromRentGroupCode 
         Caption         =   "..."
         Height          =   300
         Left            =   3050
         TabIndex        =   7
         Top             =   990
         Width           =   315
      End
      Begin VB.ComboBox cboOrderBy 
         Height          =   315
         ItemData        =   "frmEMSS166.frx":01B8
         Left            =   6300
         List            =   "frmEMSS166.frx":01BA
         TabIndex        =   15
         Text            =   "ศูนย์เครื่องจักรกล"
         Top             =   1710
         Width           =   2445
      End
      Begin VB.ComboBox cboReqPriority 
         Height          =   315
         ItemData        =   "frmEMSS166.frx":01BC
         Left            =   2160
         List            =   "frmEMSS166.frx":01BE
         TabIndex        =   14
         Top             =   1680
         Width           =   2445
      End
      Begin VB.CheckBox chkFlagShowDohNo 
         BackColor       =   &H00FFFFFF&
         Caption         =   "แสดงหมายเลขเครื่องจักรกลที่ถูกทดแทน"
         Height          =   255
         Left            =   3405
         TabIndex        =   1
         Top             =   240
         Width           =   3135
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   10140
         TabIndex        =   16
         Top             =   240
         Width           =   1335
      End
      Begin VB.CommandButton cmdCancelCondition 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   10140
         TabIndex        =   17
         Top             =   630
         Width           =   1335
      End
      Begin VB.CommandButton cmdToOrgCode 
         Caption         =   "..."
         Height          =   300
         Left            =   7200
         Style           =   1  'Graphical
         TabIndex        =   13
         TabStop         =   0   'False
         Top             =   1345
         Width           =   315
      End
      Begin VB.CommandButton cmdToEqTypeCode 
         Caption         =   "..."
         Height          =   300
         Left            =   7200
         Style           =   1  'Graphical
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   630
         Width           =   315
      End
      Begin VB.CommandButton cmdFromEqTypeCode 
         Caption         =   "..."
         Height          =   300
         Left            =   3050
         Style           =   1  'Graphical
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   630
         Width           =   315
      End
      Begin VB.CommandButton cmdFromOrgCode 
         Caption         =   "..."
         Height          =   300
         Left            =   3050
         Style           =   1  'Graphical
         TabIndex        =   11
         TabStop         =   0   'False
         Top             =   1345
         Width           =   315
      End
      Begin EMS.SmartTextBox txtFromEqTypeCode 
         Height          =   315
         Left            =   2160
         TabIndex        =   2
         Top             =   630
         Width           =   855
         _extentx        =   1508
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         inputstyle      =   1
         maxlength       =   2
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         fixlength       =   0
         textfont        =   "frmEMSS166.frx":01C0
         textfont        =   "frmEMSS166.frx":01EC
         alignment       =   2
         alignment       =   2
      End
      Begin EMS.SmartTextBox txtFromEqTypeName 
         Height          =   315
         Left            =   3405
         TabIndex        =   25
         TabStop         =   0   'False
         Top             =   630
         Width           =   2475
         _extentx        =   4366
         _extenty        =   556
         backcolor       =   14737632
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         enabled         =   0
         locked          =   -1
         maxlength       =   0
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         fixlength       =   0
         textfont        =   "frmEMSS166.frx":0218
         textfont        =   "frmEMSS166.frx":0244
      End
      Begin EMS.SmartTextBox txtFromOrgName 
         Height          =   315
         Left            =   3405
         TabIndex        =   26
         TabStop         =   0   'False
         Top             =   1345
         Width           =   2475
         _extentx        =   4366
         _extenty        =   556
         backcolor       =   14737632
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         enabled         =   0
         locked          =   -1
         maxlength       =   0
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         fixlength       =   0
         textfont        =   "frmEMSS166.frx":0270
         textfont        =   "frmEMSS166.frx":029C
      End
      Begin EMS.SmartTextBox txtToEqTypeCode 
         Height          =   315
         Left            =   6300
         TabIndex        =   4
         Top             =   630
         Width           =   855
         _extentx        =   1508
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         inputstyle      =   1
         maxlength       =   2
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         fixlength       =   0
         textfont        =   "frmEMSS166.frx":02C8
         textfont        =   "frmEMSS166.frx":02F4
         alignment       =   2
         alignment       =   2
      End
      Begin EMS.SmartTextBox txtToEqTypeName 
         Height          =   315
         Left            =   7560
         TabIndex        =   27
         TabStop         =   0   'False
         Top             =   630
         Width           =   2475
         _extentx        =   4366
         _extenty        =   556
         backcolor       =   14737632
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         enabled         =   0
         locked          =   -1
         maxlength       =   0
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         fixlength       =   0
         textfont        =   "frmEMSS166.frx":0320
         textfont        =   "frmEMSS166.frx":034C
      End
      Begin EMS.SmartTextBox txtToOrgName 
         Height          =   315
         Left            =   7560
         TabIndex        =   28
         TabStop         =   0   'False
         Top             =   1345
         Width           =   2475
         _extentx        =   4366
         _extenty        =   556
         backcolor       =   14737632
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         enabled         =   0
         locked          =   -1
         maxlength       =   0
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         fixlength       =   0
         textfont        =   "frmEMSS166.frx":0378
         textfont        =   "frmEMSS166.frx":03A4
      End
      Begin MSMask.MaskEdBox mskFromOrgCode 
         Height          =   300
         Left            =   2160
         TabIndex        =   10
         Top             =   1345
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskToOrgCode 
         Height          =   300
         Left            =   6300
         TabIndex        =   12
         Top             =   1350
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtBudgetYear 
         Height          =   315
         Left            =   2160
         TabIndex        =   0
         Top             =   240
         Width           =   855
         _extentx        =   1508
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         inputstyle      =   1
         maxlength       =   4
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         fixlength       =   0
         textfont        =   "frmEMSS166.frx":03D0
         textfont        =   "frmEMSS166.frx":03FC
         alignment       =   2
         alignment       =   2
      End
      Begin VB.Label lblToOrg 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึง"
         Height          =   255
         Left            =   6000
         TabIndex        =   38
         Top             =   1320
         Width           =   255
      End
      Begin VB.Label lblToRentGroup 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึง"
         Height          =   255
         Left            =   6000
         TabIndex        =   37
         Top             =   960
         Width           =   375
      End
      Begin VB.Label lblOrderBy 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "แสดงตาม"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   5055
         TabIndex        =   36
         Top             =   1710
         Width           =   1200
      End
      Begin VB.Label lblReqPriority 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ความสำคัญ"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   840
         TabIndex        =   35
         Top             =   1710
         Width           =   1200
      End
      Begin VB.Label lblFromRentGroup 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "กลุ่มเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   645
         TabIndex        =   34
         Top             =   990
         Width           =   1395
      End
      Begin VB.Label lblBudgetYear 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ปีงบประมาณ"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   840
         TabIndex        =   33
         Top             =   240
         Width           =   1200
      End
      Begin VB.Label lblToEqType 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   6000
         TabIndex        =   31
         Top             =   600
         Width           =   315
      End
      Begin VB.Label lblFromEqType 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "รหัสเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   795
         TabIndex        =   30
         Top             =   600
         Width           =   1245
      End
      Begin VB.Label lblFromOrg 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ศูนย์เครื่องจักรกลต้นสังกัด"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   120
         TabIndex        =   29
         Top             =   1345
         Width           =   1920
      End
   End
   Begin GridEX20.GridEX GridDetail 
      Height          =   4305
      Left            =   45
      TabIndex        =   18
      Top             =   2220
      Width           =   11625
      _ExtentX        =   20505
      _ExtentY        =   7594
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
      FormatStyle(1)  =   "frmEMSS166.frx":0428
      FormatStyle(2)  =   "frmEMSS166.frx":0508
      FormatStyle(3)  =   "frmEMSS166.frx":0664
      FormatStyle(4)  =   "frmEMSS166.frx":0714
      FormatStyle(5)  =   "frmEMSS166.frx":07C8
      FormatStyle(6)  =   "frmEMSS166.frx":08A0
      FormatStyle(7)  =   "frmEMSS166.frx":0958
      ImageCount      =   0
      PrinterProperties=   "frmEMSS166.frx":0978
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
Attribute VB_Name = "frmEMSS166"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'(Bug) 20/01/2005 Nung ORG_CODE_TO ผิด
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS166"
Private Const SCREEN_ID = "EMSS166"
Private Const TITLE_NAME = "สืบค้นความต้องการประจำปี"
Private mGridEX As CGridEX
Private mArray As CgrdArray
Private mClsReport As clsReport
Private mErrCode As Long
Private Const FilterPic = "CSV(*.csv)|*.csv|Text (*.txt)|*.txt"

Private Type TypeMode
   Mode As Enum_ScrMode
End Type
Private iMode As TypeMode

Private mFromLoad As Boolean
Private mArrReqPriority() As String
Private mArrOrderBy() As String
Private mReqPriorityCount As Long
Private mOrderByCount As Long


Private BUDGET_EQUIP_TYPE As String
Private mBudgetYear As String
Private mFlagShowDohNo As String
Private mFromEqTypeCode As String
Private mToEqTypeCode As String
Private mFromRentGroupCode As String
Private mToRentGroupCode As String
Private mFromOrgCode As String
Private mToOrgCode As String
Private mReqPriorityCode As String
Private mOrderByCode As String

Private Const CONST_COL_COUNT = 15
'Private Const CONST_DOH_NO = 0
'Private Const CONST_ORG_NAME = 1
'Private Const CONST_LICENSE_NUM = 2
'Private Const CONST_LICENSE_DATE = 3
'Private Const CONST_EQ_MAKE_NAME1 = 4
'Private Const CONST_EQ_MODEL_NAME1 = 5
'Private Const CONST_CHASSIS_NUM = 6
'Private Const CONST_EQ_MAKE_NAME2 = 7
'Private Const CONST_EQ_MODEL_NAME2 = 8
'Private Const CONST_ENGINE_CUR_NUM = 9
'Private Const CONST_COST = 10


Private Const CONST_SEQ_NUMBER = 0
Private Const CONST_BUDGET_YEAR = 1
Private Const CONST_ORG_CODE = 2
Private Const CONST_Org_Name = 3
Private Const CONST_EQ_TYPE_CODE = 4
Private Const CONST_EQ_TYPE_NAME = 5
Private Const CONST_RENT_GROUP_CODE = 6
Private Const CONST_RENT_GROUP_NAME = 7
Private Const CONST_EQ_DESCRIPTION = 8
Private Const CONST_SUM_ADD_REPLACE = 9
Private Const CONST_ADD_QTY = 10
Private Const CONST_REPLACE_QTY = 11
Private Const CONST_DOH_NO = 12
Private Const CONST_REQ_PRIORITY_DESC = 13
Private Const CONST_POINT = 14


Private Const CONST_MODE_EQ_TYPE_CODE_1 = "1"
Private Const CONST_MODE_EQ_TYPE_CODE_2 = "2"
Private Const CONST_MODE_RENT_GROUP_CODE_1 = "1"
Private Const CONST_MODE_RENT_GROUP_CODE_2 = "2"

Private Const CONST_ORDER_BY_1 = "1"
Private Const CONST_ORDER_BY_2 = "2"
Private Const CONST_ORDER_BY_DESC_1 = "ศูนย์เครื่องจักรกล"
Private Const CONST_ORDER_BY_DESC_2 = "รหัสเครื่องจักรกล"


Private Sub cboOrderBy_Change()
On Error GoTo ErrHandle

   Call ClearGrid
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboOrderBy_Change")
   Err.Raise gErrhandler.LastErrNo, "cboOrderBy_Change", gErrhandler.LastErrMsg
End Sub

Private Sub cboReqPriority_Change()
On Error GoTo ErrHandle

   Call ClearGrid
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboReqPriority_Change")
   Err.Raise gErrhandler.LastErrNo, "cboReqPriority_Change", gErrhandler.LastErrMsg
End Sub

'Private Sub chkToFile_Click()
'On Error GoTo ErrHandle
'   If Not mLock.LockUI Then
'      Exit Sub
'   End If
'
'   If chkToFile.value = Checked Then
'      cmdToFile.enabled = True
'      txtToFile.Locked = False
'      txtToFile.Text = gAppPathReport & SCREEN_ID & ".txt"
'   Else
'      cmdToFile.enabled = False
'      txtToFile.Text = ""
'      txtToFile.Locked = True
'   End If
'
'BEFORE_EXIT:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Exit Sub
'ErrHandle:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Call gErrhandler.LogError(MODULE_NAME, "chkToFile_Click")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub

Private Sub cmdCancelCondition_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearField
   cmdPrintDetail.enabled = False
   chkToFile.value = False
   txtToFile.Text = ""
   txtToFile.Locked = True
   Frame3.enabled = False
'   If txtEngId_From.enabled Then
'      mLock.UnlockUI
'      txtEngId_From.SetFocus
'   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelCondition_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'Private Sub cmdEngid_From_Click()
'On Error GoTo ErrHandle
'Dim frm As frmEMSS129
'   If Not mLock.LockUI Then
'      Exit Sub
'   End If
'
'   Set frm = New frmEMSS129
'   Load frm
'   If Not frm.LoadFormCancel Then
'      frm.Show vbModal
'      If Not frm.SelectCancel Then
'         txtEngId_From.Text = frm.gId
'         txtEngName_from.Text = frm.gDesc
'      End If
'   End If
'   Unload frm
'
'BEFORE_EXIT:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Exit Sub
'ErrHandle:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Call gErrhandler.LogError(MODULE_NAME, "cmdEngid_From_Click")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub

'Private Sub cmdEngid_To_Click()
'On Error GoTo ErrHandle
'Dim frm As frmEMSS129
'   If Not mLock.LockUI Then
'      Exit Sub
'   End If
'
'   Set frm = New frmEMSS129
'   Load frm
'   If Not frm.LoadFormCancel Then
'      frm.Show vbModal
'      If Not frm.SelectCancel Then
'         txtEngId_To.Text = frm.gId
'         txtEngName_to.Text = frm.gDesc
'      End If
'   End If
'   Unload frm
'
'BEFORE_EXIT:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Exit Sub
'ErrHandle:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Call gErrhandler.LogError(MODULE_NAME, "cmdEngid_To_Click")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub



Private Sub cmdMake_id_Click()
On Error GoTo ErrHandle
Dim frm As frmEMSS130
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frm = New frmEMSS130
   Load frm
   frm.Show vbModal

   Unload frm
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdMake_id_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'Private Sub cmdOrgid_From_Click()
'On Error GoTo ErrHandle
'   If Not mLock.LockUI Then
'      Exit Sub
'   End If
'
'   Call MycmdOrg_idClick(mskOrgid_from, txtOrgName_From)
'
'BEFORE_EXIT:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Exit Sub
'ErrHandle:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Call gErrhandler.LogError(MODULE_NAME, "cmdOrgid_From_Click")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub

'Private Sub cmdOrgid_To_Click()
'On Error GoTo ErrHandle
'   If Not mLock.LockUI Then
'      Exit Sub
'   End If
'
'   Call MycmdOrg_idClick(mskOrgid_To, txtOrgName_To)
'
'BEFORE_EXIT:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Exit Sub
'ErrHandle:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Call gErrhandler.LogError(MODULE_NAME, "cmdOrgid_To_Click")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub


Private Sub cmdFromEqTypeCode_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim frm As frmEMSS129
   Set frm = New frmEMSS129
   Load frm
   If Not frm.LoadFormCancel Then
      frm.Show vbModal
      If Not frm.SelectCancel Then
         txtFromEqTypeCode.Text = frm.gId
         txtFromEqTypeName.Text = frm.gDesc
         txtFromRentGroupCode.Text = ""
         txtFromRentGroupName.Text = ""
      End If
   End If
   mLock.UnlockUI: If txtFromEqTypeCode.enabled Then txtFromEqTypeCode.SetFocus
   
   Unload frm

BEFORE_EXIT:
   If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   If Not mClsReport Is Nothing Then Set mClsReport = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   If Not mClsReport Is Nothing Then Set mClsReport = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFromEqTypeCode_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdToEqTypeCode_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim frm As frmEMSS129
   Set frm = New frmEMSS129
   Load frm
   If Not frm.LoadFormCancel Then
      frm.Show vbModal
      If Not frm.SelectCancel Then
         txtToEqTypeCode.Text = frm.gId
         txtToEqTypeName.Text = frm.gDesc
         txtToRentGroupCode.Text = ""
         txtToRentGroupName.Text = ""
      End If
   End If
   mLock.UnlockUI: If txtToEqTypeCode.enabled Then txtToEqTypeCode.SetFocus
   
   Unload frm

BEFORE_EXIT:
   If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   If Not mClsReport Is Nothing Then Set mClsReport = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   If Not mClsReport Is Nothing Then Set mClsReport = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdToEqTypeCode_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub









Private Sub mskFromOrgCode_Change()
On Error GoTo ErrHandle

   txtFromOrgName.Text = ""
   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskFromOrgCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskToOrgCode_Change()
On Error GoTo ErrHandle

   txtToOrgName.Text = ""
   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskToOrgCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub mskFromOrgCode_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If KeyCode = 13 Then
      If Trim$(mskFromOrgCode.Text) = "" Then GoTo BEFORE_EXIT
      
      If Not Validate_Org(mskFromOrgCode, , lblFromOrg.Caption) Then mLock.UnlockUI: mskFromOrgCode.SetFocus: GoTo BEFORE_EXIT
      If Not LoadDataOrg(mskFromOrgCode, txtFromOrgName, lblFromOrg.Caption) Then mLock.UnlockUI: mskFromOrgCode.SetFocus: GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskFromOrgCode_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskToOrgCode_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If KeyCode = 13 Then
      If Trim$(mskToOrgCode.Text) = "" Then GoTo BEFORE_EXIT
      
      If Not Validate_Org(mskToOrgCode, , lblToOrg.Caption) Then mLock.UnlockUI: mskToOrgCode.SetFocus: GoTo BEFORE_EXIT
      If Not LoadDataOrg(mskToOrgCode, txtToOrgName, lblFromOrg.Caption & "(" & lblToOrg.Caption & ")") Then mLock.UnlockUI: mskToOrgCode.SetFocus: GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskToOrgCode_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtBudgetYear_Change()
On Error GoTo ErrHandle
   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBudgetYear_Change")
   Err.Raise gErrhandler.LastErrNo, "txtBudgetYear_Change", gErrhandler.LastErrMsg
End Sub

Private Sub txtFromEqTypeCode_Change()
On Error GoTo ErrHandle

'   If iMode.Mode = Add Or iMode.Mode = Edit Then
'      txtFromEqTypeName.Text = ""
'   Else
'      'Call ClearField_NonClear_EqTypeCode(CONST_MODE_EQ_TYPE_CODE_1)
'      iMode.Mode = Initial
'      'Call SetButton(iMode.Mode)
'      Call SetMode(Me, iMode.Mode)
'   End If

   txtFromEqTypeName.Text = ""
   txtFromRentGroupCode.Text = ""
   txtFromRentGroupName.Text = ""
   Call ClearGrid

   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtFromEqTypeCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtFromRentGroupCode_Change()
On Error GoTo ErrHandle

   txtFromRentGroupName.Text = ""
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtFromRentGroupCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtToEqTypeCode_Change()
On Error GoTo ErrHandle

'   If iMode.Mode = Add Or iMode.Mode = Edit Then
'      txtToEqTypeName.Text = ""
'   Else
'      'Call ClearField_NonClear_EqTypeCode(CONST_MODE_EQ_TYPE_CODE_2)
'      iMode.Mode = Initial
'      'Call SetButton(iMode.Mode)
'      Call SetMode(Me, iMode.Mode)
'   End If
   
   txtToEqTypeName.Text = ""
   txtToRentGroupCode.Text = ""
   txtToRentGroupName.Text = ""
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtToEqTypeCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtFromEqTypeCode_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtFromEqTypeCode)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtFromEqTypeCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtToEqTypeCode_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtToEqTypeCode)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtToEqTypeCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateEqTypeCode(ByVal pMode As String) As Boolean
On Error GoTo ErrHandle

   ValidateEqTypeCode = False

   If pMode = CONST_MODE_EQ_TYPE_CODE_1 Then

      If txtFromEqTypeCode.Locked = True Then ValidateEqTypeCode = True: GoTo BEFORE_EXIT
   
      If Trim$(txtFromEqTypeCode.Text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblFromEqType.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtFromEqTypeCode.enabled Then txtFromEqTypeCode.SetFocus
         GoTo BEFORE_EXIT
      End If

      If Not IsNumeric(txtFromEqTypeCode.Text) Or Len(Trim$(txtFromEqTypeCode.Text)) < 2 Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblFromEqType.Caption, , "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtFromEqTypeCode.enabled Then txtFromEqTypeCode.SetFocus
         GoTo BEFORE_EXIT
      End If

      If Not LoadDataEqTypeCode(CONST_MODE_EQ_TYPE_CODE_1) Then
         mLock.UnlockUI
         If txtFromEqTypeCode.enabled Then txtFromEqTypeCode.SetFocus
         GoTo BEFORE_EXIT
      End If
   
   ElseIf pMode = CONST_MODE_EQ_TYPE_CODE_2 Then
      If txtToEqTypeCode.Locked = True Then ValidateEqTypeCode = True: GoTo BEFORE_EXIT
   
      If Trim$(txtToEqTypeCode.Text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblToEqType.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtToEqTypeCode.enabled Then txtToEqTypeCode.SetFocus
         GoTo BEFORE_EXIT
      End If

      If Not IsNumeric(txtToEqTypeCode.Text) Or Len(Trim$(txtToEqTypeCode.Text)) < 2 Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblToEqType.Caption, , "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtToEqTypeCode.enabled Then txtToEqTypeCode.SetFocus
         GoTo BEFORE_EXIT
      End If

      If Not LoadDataEqTypeCode(CONST_MODE_EQ_TYPE_CODE_2) Then
         mLock.UnlockUI
         If txtToEqTypeCode.enabled Then txtToEqTypeCode.SetFocus
         GoTo BEFORE_EXIT
      End If
   
   End If
   
   ValidateEqTypeCode = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateEqTypeCode")
   Err.Raise gErrhandler.LastErrNo, "ValidateEqTypeCode", gErrhandler.LastErrMsg
End Function

Private Function LoadDataEqTypeCode(ByVal pMode As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim sChek As String
Dim sID As String
Dim sType As String

   LoadDataEqTypeCode = False
   
   If pMode = CONST_MODE_EQ_TYPE_CODE_1 Then
      sID = Trim$(txtFromEqTypeCode.Text)
   ElseIf pMode = CONST_MODE_EQ_TYPE_CODE_2 Then
      sID = Trim$(txtToEqTypeCode.Text)
   End If
   
   pSASD = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE", sID) Then GoTo BEFORE_EXIT
   'If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "E1_GetEquipType", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode, , , , lblFromEqType.Caption) Then GoTo BEFORE_EXIT
   
   'Output Data
   If pMode = CONST_MODE_EQ_TYPE_CODE_1 Then
      txtFromEqTypeName.Text = gSaSc.SASDGetValue(rcode, "EQ_TYPE_NAME")
   ElseIf pMode = CONST_MODE_EQ_TYPE_CODE_2 Then
      txtToEqTypeName.Text = gSaSc.SASDGetValue(rcode, "EQ_TYPE_NAME")
   End If
   
   LoadDataEqTypeCode = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataEqTypeCode")
   Err.Raise gErrhandler.LastErrNo, "LoadDataEqTypeCode", gErrhandler.LastErrMsg
End Function

Private Sub txtFromEqTypeCode_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If KeyCode = 13 Then
      If Trim$(txtFromEqTypeCode.Text) = "" Then GoTo BEFORE_EXIT
      If Not ValidateEqTypeCode(CONST_MODE_EQ_TYPE_CODE_1) Then GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtFromEqTypeCode_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtToEqTypeCode_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If KeyCode = 13 Then
      If Trim$(txtToEqTypeCode.Text) = "" Then GoTo BEFORE_EXIT
      If Not ValidateEqTypeCode(CONST_MODE_EQ_TYPE_CODE_2) Then GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtToEqTypeCode_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearField_NonClear_EqTypeCode(ByVal pMode As String)
On Error GoTo ErrHandle
Dim obj As control

'   If pMode = CONST_MODE_EQ_TYPE_CODE_1 Then
'
'      For Each obj In Me
'         If (TypeOf obj Is SmartTextBox) Then
'            If obj.Name <> txtFromEqTypeCode.Name Then
'               obj.Text = ""
'            End If
'         End If
'         If (TypeOf obj Is ComboBox) Then
'            obj.listindex = -1
'            obj.Text = ""
'         End If
'         If (TypeOf obj Is CheckBox) Then
'            obj.value = False
'         End If
'      Next obj
'      If Not mFromLoad Then mLock.UnlockUI: If txtFromEqTypeCode.enabled Then txtFromEqTypeCode.SetFocus
'
'   ElseIf pMode = CONST_MODE_EQ_TYPE_CODE_2 Then
'      For Each obj In Me
'         If (TypeOf obj Is SmartTextBox) Then
'            If obj.Name <> txtToEqTypeCode.Name Then
'               obj.Text = ""
'            End If
'         End If
'         If (TypeOf obj Is ComboBox) Then
'            obj.listindex = -1
'            obj.Text = ""
'         End If
'         If (TypeOf obj Is CheckBox) Then
'            obj.value = False
'         End If
'      Next obj
'      If Not mFromLoad Then mLock.UnlockUI: If txtToEqTypeCode.enabled Then txtToEqTypeCode.SetFocus
'
'   End If


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField_NonClear_EqTypeCode")
   Err.Raise gErrhandler.LastErrNo, "ClearField_NonClear_EqTypeCode", gErrhandler.LastErrMsg
End Sub




Private Sub cmdFromRentGroupCode_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call RentGroupSearch(CONST_MODE_RENT_GROUP_CODE_1)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFromRentGroupCode_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdToRentGroupCode_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call RentGroupSearch(CONST_MODE_RENT_GROUP_CODE_2)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdToRentGroupCode_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub RentGroupSearch(ByVal pMode As String)
On Error GoTo ErrHandle
Dim frm As frmEMSS228
Dim sData As String
   
   If pMode = CONST_MODE_RENT_GROUP_CODE_1 Then
   
      If Not ValidateEqTypeCode(CONST_MODE_EQ_TYPE_CODE_1) Then GoTo BEFORE_EXIT
      
      Set frm = New frmEMSS228
      frm.EQ_TYPE_CODE = Trim$(txtFromEqTypeCode.Text)
      Load frm
      If Not frm.LoadFormCancel Then
         frm.Show vbModal
         If Not frm.SelectCancel Then
            txtFromRentGroupCode.Text = frm.RENT_GROUP_CODE
            txtFromRentGroupName.Text = frm.RENT_GROUP_NAME
           'If Not ValidateRentGroup(CONST_MODE_EQ_TYPE_CODE_1) Then Call ClearField_NonClear_RentGroup(CONST_MODE_EQ_TYPE_CODE_1): GoTo BEFORE_EXIT
            iMode.Mode = Ready
            'Call SetButton(iMode.Mode)
            Call SetMode(Me, iMode.Mode)
         End If
      End If
      mLock.UnlockUI: If txtFromRentGroupCode.enabled Then txtFromRentGroupCode.SetFocus
   
   ElseIf pMode = CONST_MODE_RENT_GROUP_CODE_2 Then
   
      If Not ValidateEqTypeCode(CONST_MODE_EQ_TYPE_CODE_2) Then GoTo BEFORE_EXIT
      
      Set frm = New frmEMSS228
      frm.EQ_TYPE_CODE = Trim$(txtToEqTypeCode.Text)
      Load frm
      If Not frm.LoadFormCancel Then
         frm.Show vbModal
         If Not frm.SelectCancel Then
            txtToRentGroupCode.Text = frm.RENT_GROUP_CODE
            txtToRentGroupName.Text = frm.RENT_GROUP_NAME
            If Not ValidateRentGroup(CONST_MODE_EQ_TYPE_CODE_2) Then Call ClearField_NonClear_RentGroup(CONST_MODE_EQ_TYPE_CODE_2): GoTo BEFORE_EXIT
            iMode.Mode = Ready
            'Call SetButton(iMode.Mode)
            Call SetMode(Me, iMode.Mode)
         End If
      End If
      mLock.UnlockUI: If txtToRentGroupCode.enabled Then txtToRentGroupCode.SetFocus
   
   End If
   
   Unload frm
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RentGroupSearch")
   Err.Raise gErrhandler.LastErrNo, "RentGroupSearch", gErrhandler.LastErrMsg
End Sub

Private Function ValidateRentGroup(ByVal pMode As String) As Boolean
On Error GoTo ErrHandle

   ValidateRentGroup = False
   
   If pMode = CONST_MODE_RENT_GROUP_CODE_1 Then
   
   If Trim$(txtFromRentGroupCode.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblFromRentGroup.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtFromRentGroupCode.enabled Then txtFromRentGroupCode.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not IsNumeric(txtFromRentGroupCode.Text) Or Len(Trim$(txtFromRentGroupCode.Text)) < 2 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblFromRentGroup.Caption, , "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtFromRentGroupCode.enabled Then txtFromRentGroupCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   

   ElseIf pMode = CONST_MODE_RENT_GROUP_CODE_2 Then
   
      If Trim$(txtToRentGroupCode.Text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblToRentGroup.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtToRentGroupCode.enabled Then txtToRentGroupCode.SetFocus
         GoTo BEFORE_EXIT
      End If

      If Not IsNumeric(txtToRentGroupCode.Text) Or Len(Trim$(txtToRentGroupCode.Text)) < 2 Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblToRentGroup.Caption, , "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtToRentGroupCode.enabled Then txtToRentGroupCode.SetFocus
         GoTo BEFORE_EXIT
      End If

   End If

   If Not LoadDataRentGroup(pMode) Then GoTo BEFORE_EXIT

   ValidateRentGroup = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateRentGroup")
   Err.Raise gErrhandler.LastErrNo, "ValidateRentGroup", gErrhandler.LastErrMsg
End Function

Private Function LoadDataRentGroup(ByVal pMode As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim sEqTypeCode As String
Dim sRentGroupCode As String
Dim sStatus As String
Dim sOk As String
Dim lngRowCount As Long, lngColCount As Long

Dim i As Long

   LoadDataRentGroup = False

   If pMode = CONST_MODE_RENT_GROUP_CODE_1 Then
      sEqTypeCode = Trim$(txtFromEqTypeCode.Text)
      sRentGroupCode = Trim$(txtFromRentGroupCode.Text)
   ElseIf pMode = CONST_MODE_RENT_GROUP_CODE_2 Then
      sEqTypeCode = Trim$(txtToEqTypeCode.Text)
      sRentGroupCode = Trim$(txtToRentGroupCode.Text)
   End If

   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE", sEqTypeCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENT_GROUP_CODE", sRentGroupCode) Then GoTo BEFORE_EXIT
   
   'Call Service
   If Not CallService(gSaSc, "E2_GetRentGroup", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

'  Check data
   If Not SASDShow_Return_Get(gSaSc, rcode, , , , lblFromRentGroup.Caption) Then GoTo BEFORE_EXIT

   'Output Data

   If pMode = CONST_MODE_RENT_GROUP_CODE_1 Then
      'txtFromRentGroupCode.Text = gSaSc.SASDGetValue(rcode, "RENT_GROUP_CODE")
      txtFromRentGroupName.Text = gSaSc.SASDGetValue(rcode, "RENT_GROUP_NAME")
   ElseIf pMode = CONST_MODE_RENT_GROUP_CODE_2 Then
      'txtToRentGroupCode.Text = gSaSc.SASDGetValue(rcode, "RENT_GROUP_CODE")
      txtToRentGroupName.Text = gSaSc.SASDGetValue(rcode, "RENT_GROUP_NAME")
   End If
   
   '*********************************************************************************************
   
'    'Check data
'    If Not SASDShow_Return_Get(gSaSc, rcode) Then
'        mArray.Clear
'        mGridEX.Rebind
'       GoTo BEFORE_EXIT
'    End If
'
'   'Output Data
'   lngRowCount = SASDGetValue(gSaSc, rcode, ROW_COUNT)
'   lngColCount = SASDGetValue(gSaSc, rcode, COL_COUNT)
'   ReDim pDataReturn(lngColCount - 1) As String
'   ReDim pData(CONST_COL_COUNT - 1) As String
'
'   mArray.Clear
'   mGridEX.Rebind
'
'   For i = 1 To lngRowCount - 1
'      Call GetData_Record_Array(gSaSc, rcode, pDataReturn, i)
'
'      pData(CONST_DRV_POS_CODE) = pDataReturn(0)
'      pData(CONST_DRV_POS_NAME) = pDataReturn(1)
'
'      mArray.Add pData
'   Next i
'
'   mGridEX.Rebind
   
   '**********************************************************************************************
   
   LoadDataRentGroup = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataRentGroup")
   Err.Raise gErrhandler.LastErrNo, "LoadDataRentGroup", gErrhandler.LastErrMsg
End Function

Private Sub ClearField_NonClear_RentGroup(ByVal pMode As String)
On Error GoTo ErrHandle
Dim obj As control

   If pMode = CONST_MODE_RENT_GROUP_CODE_1 Then
      For Each obj In Me
         If (TypeOf obj Is SmartTextBox) Then
            If obj.Name <> txtFromEqTypeCode.Name Then
               If obj.Name <> txtFromEqTypeName.Name Then
                  If obj.Name <> txtFromRentGroupCode.Name Then
                     obj.Text = ""
                  End If
               End If
            End If
         End If
         If (TypeOf obj Is ComboBox) Then
            obj.listindex = -1
            obj.Text = ""
         End If
         If (TypeOf obj Is CheckBox) Then
            obj.value = False
         End If
      Next obj
      If Not mFromLoad Then mLock.UnlockUI: If txtFromRentGroupCode.enabled Then txtFromRentGroupCode(0).SetFocus

   ElseIf pMode = CONST_MODE_RENT_GROUP_CODE_2 Then
      For Each obj In Me
         If (TypeOf obj Is SmartTextBox) Then
            If obj.Name <> txtToEqTypeCode.Name Then
               If obj.Name <> txtToEqTypeName.Name Then
                  If obj.Name <> txtToRentGroupCode.Name Then
                     obj.Text = ""
                  End If
               End If
            End If
         End If
         If (TypeOf obj Is ComboBox) Then
            obj.listindex = -1
            obj.Text = ""
         End If
         If (TypeOf obj Is CheckBox) Then
            obj.value = False
         End If
      Next obj
      If Not mFromLoad Then mLock.UnlockUI: If txtToRentGroupCode.enabled Then txtToRentGroupCode(1).SetFocus
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField_NonClear_Rentgroup")
   Err.Raise gErrhandler.LastErrNo, "ClearField_NonClear_Rentgroup", gErrhandler.LastErrMsg
End Sub

Private Sub txtFromRentGroupCode_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtFromRentGroupCode)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtFromRentGroupCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtToRentGroupCode_Change()
On Error GoTo ErrHandle

   txtToRentGroupName.Text = ""
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtToRentGroupCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtToRentGroupCode_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtToRentGroupCode)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtToRentGroupCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtFromRentGroupCode_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Trim$(txtFromRentGroupCode.Text) = "" Then GoTo BEFORE_EXIT
   If iMode.Mode = Add Or iMode.Mode = edit Then GoTo BEFORE_EXIT
   If KeyCode = 13 Then
      If Not ValidateEqTypeCode(CONST_MODE_EQ_TYPE_CODE_1) Then Call ClearField_NonClear_EqTypeCode(CONST_MODE_EQ_TYPE_CODE_1):   GoTo BEFORE_EXIT
      If Not CheckKeyDown_Permission(cmdFromRentGroupCode.tag, KeyCode) Then GoTo BEFORE_EXIT
      If Not ValidateRentGroup(CONST_MODE_RENT_GROUP_CODE_1) Then Call ClearField_NonClear_RentGroup(CONST_MODE_RENT_GROUP_CODE_1):    GoTo BEFORE_EXIT
      iMode.Mode = Ready
      'Call SetButton(iMode.Mode)
      Call SetMode(Me, iMode.Mode)
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtFromRentGroupCode_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtToRentGroupCode_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Trim$(txtToRentGroupCode.Text) = "" Then GoTo BEFORE_EXIT
   If iMode.Mode = Add Or iMode.Mode = edit Then GoTo BEFORE_EXIT
   If KeyCode = 13 Then
      If Not ValidateEqTypeCode(CONST_MODE_EQ_TYPE_CODE_2) Then GoTo BEFORE_EXIT
      If Not ValidateEqTypeCode(CONST_MODE_EQ_TYPE_CODE_2) Then GoTo BEFORE_EXIT
      If Not ValidateRentGroup(CONST_MODE_RENT_GROUP_CODE_2) Then GoTo BEFORE_EXIT
'      If Not ValidateEqTypeCode(CONST_MODE_EQ_TYPE_CODE_2) Then Call ClearField_NonClear_EqTypeCode(CONST_MODE_EQ_TYPE_CODE_2):   GoTo BEFORE_EXIT
'      If Not CheckKeyDown_Permission(cmdFromRentGroupCode.tag, KeyCode) Then GoTo BEFORE_EXIT
'      If Not ValidateRentGroup(CONST_MODE_RENT_GROUP_CODE_2) Then Call ClearField_NonClear_RentGroup(CONST_MODE_RENT_GROUP_CODE_2):    GoTo BEFORE_EXIT
      iMode.Mode = Ready
      'Call SetButton(iMode.Mode)
      Call SetMode(Me, iMode.Mode)
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtFromRentGroupCode_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub




Private Sub cmdFromOrgCode_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call LoadDataOrgList(mskFromOrgCode, txtFromOrgName)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFromOrgCode_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdToOrgCode_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call LoadDataOrgList(mskToOrgCode, txtToOrgName)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdToOrgCode_Click")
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

Private Sub LoadDataOrgList(ByRef txt As control, ByRef txtName As control)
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
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataOrgList")
   Err.Raise gErrhandler.LastErrNo, "LoadDataOrgList", gErrhandler.LastErrMsg
End Sub


Private Sub cmdPrintDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim errcode As Long

'#############  Load Form Preview ################
   Load frmPreview
      
   Set mClsReport = New clsRptEMSS166

   Set mClsReport.VSPrinter = frmPreview.mSVSP
   Set mClsReport.CGridArray = mArray
   If chkToFile.value Then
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
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrintDetail_Click")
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
      mArray.Clear
      mGridEX.Rebind
      GoTo BEFORE_EXIT:
   End If

   If Not LoadData Then
      Call GetResMsg(0, GetMsg(No_Data_Found, TITLE_NAME), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtBudgetYear.SetFocus
      cmdPrintDetail.enabled = False
      GoTo BEFORE_EXIT
   Else
      cmdPrintDetail.enabled = True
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

Private Sub cmdToFile_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call SelectFile
   DoEvents
   frmMain.cStatusBar1.FormNo = SCREEN_ID
   frmMain.lblScreenName.Caption = TITLE_NAME
   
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

'Private Sub SelectFile()
'On Error GoTo ErrHandle
'Dim PathName As String
'
'   cmdDialog.FileName = ""
'   cmdDialog.DialogTitle = "ระบุชื่อ File"
'   cmdDialog.InitDir = gAppPathReport
'   cmdDialog.DefaultExt = "txt"
'   cmdDialog.Flags = cdlOFNOverwritePrompt
'   cmdDialog.Filter = FilterPic
'   cmdDialog.FilterIndex = 1
'   cmdDialog.ShowSave
'   PathName = cmdDialog.FileName
'
'   If PathName = "" Then
'      txtToFile.Text = ""
'      chkToFile.value = Unchecked
'      cmdToFile.enabled = False
'      GoTo BEFORE_EXIT
'   Else
'      txtToFile.Text = PathName
'   End If
'
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "SelectFile")
'   Err.Raise gErrhandler.LastErrNo, "SelectFile", gErrhandler.LastErrMsg
'End Sub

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

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set mLock = Nothing
   Set mGridEX = Nothing
   Set mArray = Nothing
   Set frmEMSS122 = Nothing
   Dim w As String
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
Private Sub ClearGrid()
On Error GoTo ErrHandle
   
   If mArray.ItemCount <= 0 Then GoTo BEFORE_EXIT
   
   mArray.Clear
   mGridEX.Rebind
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub
Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control
            
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      End If
      If TypeOf obj Is MaskEdBox Then
         obj.Text = gConstOrgFormat
      End If
   Next
   If Not cboReqPriority Is Nothing Then
      cboReqPriority.listindex = 0
   End If
   
   cboOrderBy.listindex = 0
   chkFlagShowDohNo.value = Unchecked
   
   mArray.Clear
   mGridEX.Rebind
'   cmdPrintDetail.Enabled = False
'   chkToFile.Value = False
'   txtToFile.Text = ""
'   txtToFile.Locked = True
'   Frame3.Enabled = False
   mLock.UnlockUI
  ' txtEngId_From.SetFocus

Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call InitForm_Style(Me, True, True, True)

   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
   Set mGridEX = New CGridEX
   Set mArray = New CgrdArray
   Call initGrid
   Call InitCombo
   cboOrderBy.listindex = 0
   mFromLoad = True
   cboReqPriority.listindex = 0
   
   BUDGET_EQUIP_TYPE = gCurrBudgetEquipType 'gSelectBudget
   mskFromOrgCode.Mask = gConstOrg
   mskToOrgCode.Mask = gConstOrg

   cmdCancelCondition.Visible = True
   
   

   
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
   Set mGridEX = Nothing
   Set mArray = Nothing
   Set frmEMSS122 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub InitCombo()
On Error GoTo ErrHandle

   mReqPriorityCount = 0

   If Not LoadDataCboReqPriority(cboReqPriority, mArrReqPriority(), mReqPriorityCount, True, True) Then GoTo BEFORE_EXIT
   
   Call LoadCboOrderBy(cboOrderBy, mArrOrderBy(), mOrderByCount)
   
   'If Not modCombo.LoadDataCboReqPriority(cboReqPriority, mArrReqPriority, mReqPriorityCount) Then GoTo BEFORE_EXIT
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "initCombo")
   Err.Raise gErrhandler.LastErrNo, "initCombo", gErrhandler.LastErrMsg
End Sub

Private Sub LoadCboOrderBy(ByRef cboName As ComboBox, ByRef pData() As String, _
                                                                              Optional pCount As Long = 0)
On Error GoTo ErrHandle
   Dim i As Long

   ReDim pData(2, 2) As String

   i = 0
   pData(i, 0) = CONST_ORDER_BY_1
   pData(i, 1) = CONST_ORDER_BY_DESC_1
   Call cboName.AddItem(pData(i, 1), i)
    i = i + 1

   pData(i, 0) = CONST_ORDER_BY_2
   pData(i, 1) = CONST_ORDER_BY_DESC_2
   Call cboName.AddItem(pData(i, 1), i)
   
   pCount = i + 1

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadCboOrderBy")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



'Private Sub MskOrgid_from_Change()
'On Error GoTo ErrHandle
'
'   'txtOrgName_From.Text = ""
''   txtEngName_From.Text = ""
'   mArray.Clear
'   mGridEX.Rebind
'   cmdPrintDetail.enabled = False
'   chkToFile.value = False
'   txtToFile.Text = ""
'   txtToFile.Locked = True
'   Frame3.enabled = False
'
'
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "MskOrgid_from_Change")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub

'Private Sub MskOrgid_from_KeyDown(KeyCode As Integer, Shift As Integer)
'On Error GoTo ErrHandle
'   If Not mLock.LockUI Then
'      Exit Sub
'   End If
'
'   If KeyCode = 13 Then
'      If mskOrgid_from = gConstOrgFormat Then
'         GoTo BEFORE_EXIT
'      End If
'      If Not Validate_Org(mskOrgid_from, , "หน่วยงานต้นสังกัดเริ่มต้น") Then mLock.UnlockUI: mskOrgid_from.SetFocus: GoTo BEFORE_EXIT
'      If Not LoadDataOrg(mskOrgid_from, txtOrgName_From, "หน่วยงานต้นสังกัดเริ่มต้น") Then mLock.UnlockUI: mskOrgid_from.SetFocus: GoTo BEFORE_EXIT
'   End If
'
'BEFORE_EXIT:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Exit Sub
'ErrHandle:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Call gErrhandler.LogError(MODULE_NAME, "MskOrgid_from_KeyDown")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub

'Private Sub MskOrgid_To_Change()
'On Error GoTo ErrHandle
'
'   txtOrgName_To.Text = ""
''   txtEngName_From.Text = ""
'   mArray.Clear
'   mGridEX.Rebind
'   cmdPrintDetail.enabled = False
'   chkToFile.value = False
'   txtToFile.Text = ""
'   txtToFile.Locked = True
'   Frame3.enabled = False
'
'
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "MskOrgid_To_Change")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub

'Private Sub MskOrgid_To_KeyDown(KeyCode As Integer, Shift As Integer)
'On Error GoTo ErrHandle
'   If Not mLock.LockUI Then
'      Exit Sub
'   End If
'
'   If KeyCode = 13 Then
'      If mskOrgid_To = gConstOrgFormat Then
'         GoTo BEFORE_EXIT
'      End If
'      If Not Validate_Org(mskOrgid_To, , "หน่วยงานต้นสังกัดสิ้นสุด") Then mLock.UnlockUI: mskOrgid_To.SetFocus: GoTo BEFORE_EXIT
'      If Not LoadDataOrg(mskOrgid_To, txtOrgName_To, "หน่วยงานต้นสังกัดสิ้นสุด") Then mLock.UnlockUI: mskOrgid_To.SetFocus: GoTo BEFORE_EXIT
'   End If
'
'BEFORE_EXIT:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Exit Sub
'ErrHandle:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Call gErrhandler.LogError(MODULE_NAME, "MskOrgid_To_KeyDown")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub


'Private Sub txtEngid_From_Change()
'On Error GoTo ErrHandle
'
'   txtEngName_from.Text = ""
'   mArray.Clear
'   mGridEX.Rebind
'   cmdPrintDetail.enabled = False
'   chkToFile.value = False
'   txtToFile.Text = ""
'   txtToFile.Locked = True
'   Frame3.enabled = False
'
'
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "txtEngid_From_Change")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub

'Private Sub txtEngid_From_GotFocus()
'On Error GoTo ErrHandle
'
'   Call SetHighLightTextBox(txtEngId_From)
'
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "txtEngid_From_GotFocus")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub

'Private Sub txtEngid_From_KeyDown(KeyCode As Integer, Shift As Integer)
'On Error GoTo ErrHandle
'   If Not mLock.LockUI Then
'      Exit Sub
'   End If
'
'   If KeyCode = "13" Then
'      If Trim$(txtEngId_From.Text) = "" Then
'         GoTo BEFORE_EXIT
'      End If
'      If Not ValidateEng_id(txtEngId_From, txtEngName_from, "รหัสเครื่องจักรเริ่มต้น") Then GoTo BEFORE_EXIT
'   End If
'
'BEFORE_EXIT:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Exit Sub
'ErrHandle:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Call gErrhandler.LogError(MODULE_NAME, "txtEngid_From_KeyDown")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub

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

   If Not LoadDataEng_id(txt.Text, sName) Then
      mLock.UnlockUI
      txt.SetFocus
      GoTo BEFORE_EXIT
   Else
      txtName.Text = sName
   End If

   ValidateEng_id = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData_id")
   Err.Raise gErrhandler.LastErrNo, "ValidateData_id", gErrhandler.LastErrMsg
End Function

Private Function LoadDataEng_id(ByRef sEng_id As String, sName As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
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
   
   'Call Service
   If Not CallService(gSaSc, "E1_GetEquipType", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode, , , , lblFromEqType.Caption) Then GoTo BEFORE_EXIT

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

'Private Sub txtEngid_To_Change()
'On Error GoTo ErrHandle
'
'   txtEngName_to.Text = ""
'   mArray.Clear
'   mGridEX.Rebind
'   cmdPrintDetail.enabled = False
'   chkToFile.value = False
'   txtToFile.Text = ""
'   txtToFile.Locked = True
'   Frame3.enabled = False
'
'
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "txtEngid_To_Change")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub

'Private Sub txtEngid_To_GotFocus()
'On Error GoTo ErrHandle
'
'   Call SetHighLightTextBox(txtEngId_To)
'
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "txtEngid_To_GotFocus")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub

'Private Sub txtEngid_To_KeyDown(KeyCode As Integer, Shift As Integer)
'On Error GoTo ErrHandle
'   If Not mLock.LockUI Then
'      Exit Sub
'   End If
'
'   If KeyCode = "13" Then
'      If Trim$(txtEngId_To.Text) = "" Then
'         GoTo BEFORE_EXIT
'      End If
'      If Not ValidateEng_id(txtEngId_To, txtEngName_to, "รหัสเครื่องจักรสิ้นสุด") Then GoTo BEFORE_EXIT
'   End If
'
'BEFORE_EXIT:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Exit Sub
'ErrHandle:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Call gErrhandler.LogError(MODULE_NAME, "txtEngid_To_KeyDown")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub



Private Sub txtModel_Change()
On Error GoTo ErrHandle

   mArray.Clear
   mGridEX.Rebind
   cmdPrintDetail.enabled = False
   chkToFile.value = False
   txtToFile.Text = ""
   txtToFile.Locked = True
   Frame3.enabled = False
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtModel_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtOrgName_To_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   'txtOrgName_To.Text = ""
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtOrgName_To_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRunning_Num_Change()
On Error GoTo ErrHandle

   mArray.Clear
   mGridEX.Rebind
   cmdPrintDetail.enabled = False
   chkToFile.value = False
   txtToFile.Text = ""
   txtToFile.Locked = True
   Frame3.enabled = False
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRunning_Num_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtYear_Produce_Change()
On Error GoTo ErrHandle

   mArray.Clear
   mGridEX.Rebind
   cmdPrintDetail.enabled = False
   chkToFile.value = False
   txtToFile.Text = ""
   txtToFile.Locked = True
   Frame3.enabled = False
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_Produce_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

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
Dim Rowcount As Long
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
   
   'Call Service
   If Not CallService(gSaSc, "E1_GetOrg", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
    If Not SASDShow_Return_Get(gSaSc, rcode, , , , txtMsgDetail) Then GoTo BEFORE_EXIT 'mNew_Org_id = "":

   'Output Data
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


Private Function ValidateData()
On Error GoTo ErrHandle
   Dim pCboIndexReqPriority As Integer
   Dim pCboOrderBy As Integer
   Dim mTmp1 As String
   Dim i As Long

   ValidateData = False
   
   ' *** Get Data ***
   mBudgetYear = Trim$(txtBudgetYear.Text)
   If mBudgetYear = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblBudgetYear.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtBudgetYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   
   mFromEqTypeCode = Trim$(txtFromEqTypeCode.Text)
   mToEqTypeCode = Trim$(txtToEqTypeCode.Text)
   mFromRentGroupCode = Trim$(txtFromRentGroupCode.Text)
   mToRentGroupCode = Trim$(txtToRentGroupCode.Text)
   mFromOrgCode = Trim$(mskFromOrgCode.Text)
   mToOrgCode = Trim$(mskToOrgCode.Text)

   pCboIndexReqPriority = cboReqPriority.listindex
   For i = 0 To mReqPriorityCount - 1
      mTmp1 = mArrReqPriority(i, 0)
      If pCboIndexReqPriority = val(mTmp1) Then
         mReqPriorityCode = mTmp1
         Exit For
      End If
   Next i

   pCboOrderBy = cboOrderBy.listindex
   If CStr(pCboOrderBy + 1) = CONST_ORDER_BY_1 Then
      mOrderByCode = CONST_ORDER_BY_1
   ElseIf CStr(pCboOrderBy + 1) = CONST_ORDER_BY_2 Then
      mOrderByCode = CONST_ORDER_BY_2
   End If


'   If mFromEqTypeCode = "" And mToEqTypeCode = "" _
'      And mFromOrgCode = gConstOrgFormat And mToOrgCode = gConstOrgFormat Then
'      Call GetResMsg(0, GetMsg(Require_Condition), , vbExclamation, MSG_TITLE_EXCLAMATION)
'      mLock.UnlockUI
'      txtFromEqTypeCode.SetFocus
'      GoTo BEFORE_EXIT
'   End If
   
   '******************EQ_TYPE_CODE***************'
   If mFromEqTypeCode <> "" Then
      If Not ValidateEng_id(txtFromEqTypeCode, txtFromEqTypeName, lblFromEqType.Caption & "เริ่มต้น") Then GoTo BEFORE_EXIT
   End If
   If mToEqTypeCode <> "" Then
      If Not ValidateEng_id(txtToEqTypeCode, txtToEqTypeName, lblToEqType.Caption & "สิ้นสุด") Then GoTo BEFORE_EXIT
      If mFromEqTypeCode = "" Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblFromEqType.Caption, vbNewLine & "กรุณาใส่รหัสเริ่มต้นก่อนรหัสสิ้นสุด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtFromEqTypeCode.SetFocus
         GoTo BEFORE_EXIT
      End If
      If val(mFromEqTypeCode) > val(mToEqTypeCode) Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblFromEqType.Caption, vbNewLine & "กรุณาใส่รหัสเริ่มต้นน้อยกว่าหรือเท่ากับรหัสสิ้นสุด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtToEqTypeCode.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   '******************ORG_ID***************'
   If mFromOrgCode <> gConstOrgFormat Then
      If Right$(mskFromOrgCode.Text, 2) = "__" Then mskFromOrgCode.Text = Mid$(mskFromOrgCode.Text, 1, 3) & "-00"
      If Not Validate_Org(mskFromOrgCode, , lblFromOrg.Caption & "เริ่มต้น") Then mLock.UnlockUI: mskFromOrgCode.SetFocus: GoTo BEFORE_EXIT
      If Not LoadDataOrg(mskFromOrgCode, txtFromOrgName, lblFromOrg.Caption & "เริ่มต้น") Then mLock.UnlockUI: mskFromOrgCode.SetFocus: GoTo BEFORE_EXIT
   End If
   If mToOrgCode <> gConstOrgFormat Then
      If Right$(mskToOrgCode.Text, 2) = "__" Then mskToOrgCode.Text = Mid$(mskToOrgCode.Text, 1, 3) & "-00"
      If Not Validate_Org(mskToOrgCode, , lblFromOrg.Caption & "สิ้นสุด") Then mLock.UnlockUI: mskToOrgCode.SetFocus: GoTo BEFORE_EXIT
      If Not LoadDataOrg(mskToOrgCode, txtToOrgName, lblFromOrg.Caption & "สิ้นสุด") Then mLock.UnlockUI: mskToOrgCode.SetFocus: GoTo BEFORE_EXIT
      If mFromOrgCode = gConstOrgFormat Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblFromOrg.Caption, vbNewLine & "กรุณาใส่รหัสเริ่มต้นก่อนรหัสสิ้นสุด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         mskFromOrgCode.SetFocus
         GoTo BEFORE_EXIT
      End If
      If val(Replace$(mFromOrgCode, "-", "")) > val(Replace$(mToOrgCode, "-", "")) Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblFromOrg.Caption, vbNewLine & "กรุณาใส่รหัสเริ่มต้นน้อยกว่าหรือเท่ากับรหัสสิ้นสุด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         mskToOrgCode.SetFocus
         GoTo BEFORE_EXIT
      End If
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
   Call gErrhandler.LogError(MODULE_NAME, "Validatedata")
   Err.Raise gErrhandler.LastErrNo, "Validatedata", gErrhandler.LastErrMsg
End Function

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

   Call Grid_Init_Default(GridDetail, False, True, True)
    Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบประมาณ", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสศูนย์เครื่องจักรกล", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อศูนย์เครื่องจักรกล", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสเครื่องจักรกล", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อเครื่องจักรกล", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสกลุ่มเครื่องจักรกล", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อกลุ่มเครื่องจักรกล", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายละเอียดเครื่องจักรกล", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนที่ต้องการ", 3, jgexAlignRight)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนที่เพิ่มเติม", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนที่ทดแทน", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกลที่ทดแทน", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ความสำคัญ", 2, jgexAlignLeft)

   m_TotalWidth = 30
      
   Call CrateGrid(GridDetail, m_GXColumns, m_TotalWidth)
   
   Call mArray.init(CONST_COL_COUNT)
   Call mGridEX.InitObject(GridDetail, mArray, , False)
   
   GridDetail.Columns(1).Width = 1005
   GridDetail.Columns(2).Width = 1680
   GridDetail.Columns(3).Width = 1680
   GridDetail.Columns(4).Width = 3030
   GridDetail.Columns(5).Width = 1335
   GridDetail.Columns(6).Width = 3180
   GridDetail.Columns(7).Width = 1155
   GridDetail.Columns(8).Width = 3405
   GridDetail.Columns(9).Width = 2460
   GridDetail.Columns(10).Width = 1275
   
   GridDetail.Columns(11).Width = 1300
   GridDetail.Columns(12).Width = 1300
   GridDetail.Columns(13).Width = 2355
   GridDetail.Columns(14).Width = 2500
   
   mGridEX.AutoSortColumn = False
   mGridEX.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim sData As String
   Dim pData() As String
   Dim i As Long, lRows As Long, lCols As Long: Dim j As Long: Dim count As Long
   Dim blnFlagOverLimitRows As Boolean, bEOF As Boolean
   Dim pFlagStatus As String
   Dim pCode As Long
   Dim cls As clsPipeData
   Dim sDataOrg As String
   Dim aData(1) As String
   
   Dim pTmpAddQty As Long
   Dim pTmpReplaceQty As Long
   Dim pTmpDohNo  As String
   Dim sBudgetYear As String: Dim sEqTypeCode As String: Dim sRentGroupCode As String
   Dim sOrgCode As String: Dim sReqPiority As String
   LoadData = False

   mArray.Clear

   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If chkFlagShowDohNo.value = Checked Then
      mFlagShowDohNo = ACTIVE_CODE
   Else
      mFlagShowDohNo = CANCEL_CODE
   End If

   ' *** input Data ***
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FLAG_SHOW_DOH_NO", mFlagShowDohNo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FROM_EQ_TYPE_CODE", mFromEqTypeCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TO_EQ_TYPE_CODE", mToEqTypeCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FROM_RENT_GROUP_CODE", mFromRentGroupCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TO_RENT_GROUP_CODE", mToRentGroupCode) Then GoTo BEFORE_EXIT
   If mFromOrgCode <> gConstOrgFormat Then
      If Not SASDAddVar(gSaSc, pSASD, "FROM_ORG_CODE", Replace(mFromOrgCode, "-", "")) Then GoTo BEFORE_EXIT
   End If
   If mToOrgCode <> gConstOrgFormat Then
      If Not SASDAddVar(gSaSc, pSASD, "TO_ORG_CODE", Replace(mToOrgCode, "-", "")) Then GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, pSASD, "REQ_PRIORITY_NO", mReqPriorityCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORDER_BY", mOrderByCode) Then GoTo BEFORE_EXIT

   ' *** Call Service ***
   If Not CallService(gSaSc, "E1_SrhEquipRequest", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION + 100, Load_Data_Fail) Then GoTo BEFORE_EXIT

   pCode = SASDGetValue(gSaSc, rcode, "RET_CODE")

   If Not SASDShow_Return_Get(gSaSc, rcode, , , , "ข้อมูลความต้องการเครื่องจักรกล") Then GoTo BEFORE_EXIT
   

   sData = SASDGetValue(gSaSc, rcode, "ROW_COUNT")
   
   Rowcount = val(sData)
   
   If Rowcount < 1 Then GoTo BEFORE_EXIT
   
   Set cls = New clsPipeData
   If Not cls.init(gSaSc, ColumnPipe, Rowcount, CONST_COL_COUNT, rcode) Then GoTo BEFORE_EXIT
   
   Call cls.SetValue(CONST_BUDGET_YEAR, "BUDGET_YEAR")
   Call cls.SetValue(CONST_ORG_CODE, "ORG_FULLCODE")
   Call cls.SetValue(CONST_Org_Name, "ORG_NAME")
   Call cls.SetValue(CONST_EQ_TYPE_CODE, "EQ_TYPE_CODE")
   
   Call cls.SetValue(CONST_EQ_TYPE_NAME, "EQ_TYPE_NAME")
   Call cls.SetValue(CONST_RENT_GROUP_CODE, "RENT_GROUP_CODE")
   Call cls.SetValue(CONST_RENT_GROUP_NAME, "RENT_GROUP_NAME")
   Call cls.SetValue(CONST_EQ_DESCRIPTION, "EQ_DESCRIPTION")
   Call cls.SetValue(CONST_ADD_QTY, "ADD_QTY")

   Call cls.SetValue(CONST_REPLACE_QTY, "REPLACE_QTY")
   Call cls.SetValue(CONST_DOH_NO, "DOH_NO")
   'Call cls.SetValue(CONST_REQ_PRIORITY_NO, "REQ_PRIORITY_NO")
   Call cls.SetValue(CONST_REQ_PRIORITY_DESC, "REQ_PRIORITY_DESC")
   Call cls.SetValue(CONST_POINT, "POINT")
   
   
   ReDim pData(CONST_COL_COUNT - 1) As String
   count = 1
   For i = 1 To Rowcount
      pFlagStatus = ""
      
      pData(CONST_SEQ_NUMBER) = i
      pData(CONST_BUDGET_YEAR) = cls.GetValue(CONST_BUDGET_YEAR)
      pData(CONST_ORG_CODE) = Format_Org(cls.GetValue(CONST_ORG_CODE))
      pData(CONST_Org_Name) = cls.GetValue(CONST_Org_Name)

      
      pData(CONST_EQ_TYPE_CODE) = cls.GetValue(CONST_EQ_TYPE_CODE)
      pData(CONST_EQ_TYPE_NAME) = cls.GetValue(CONST_EQ_TYPE_NAME)
      pData(CONST_RENT_GROUP_CODE) = cls.GetValue(CONST_RENT_GROUP_CODE)
      pData(CONST_RENT_GROUP_NAME) = cls.GetValue(CONST_RENT_GROUP_NAME)
   
      pData(CONST_EQ_DESCRIPTION) = cls.GetValue(CONST_EQ_DESCRIPTION)
      
      pTmpAddQty = val(cls.GetValue(CONST_ADD_QTY))
      pTmpReplaceQty = val(cls.GetValue(CONST_REPLACE_QTY))
      pTmpDohNo = cls.GetValue(CONST_DOH_NO)
            
      pData(CONST_SUM_ADD_REPLACE) = CStr(pTmpAddQty + pTmpReplaceQty)
      
      If pTmpAddQty > 0 Then
         pData(CONST_ADD_QTY) = CStr(pTmpAddQty)
      Else
         pData(CONST_ADD_QTY) = ""
      End If
      If pTmpReplaceQty > 0 Then
         pData(CONST_REPLACE_QTY) = CStr(pTmpReplaceQty)
      Else
         pData(CONST_REPLACE_QTY) = ""
      End If
      
      If pTmpDohNo <> "" Then
         pData(CONST_DOH_NO) = Format_Machine(pTmpDohNo)
      Else
         pData(CONST_DOH_NO) = ""
      End If
      
      pData(CONST_REQ_PRIORITY_DESC) = cls.GetValue(CONST_REQ_PRIORITY_DESC)
      
      If i = 1 Then
         sOrgCode = pData(CONST_ORG_CODE)
         sRentGroupCode = pData(CONST_RENT_GROUP_CODE)
         sEqTypeCode = pData(CONST_EQ_TYPE_CODE)
         sReqPiority = pData(CONST_REQ_PRIORITY_DESC)
      End If
      

            
      If mFlagShowDohNo = ACTIVE_CODE And i > 1 Then
         pData(CONST_SEQ_NUMBER) = count
         
         If sOrgCode = pData(CONST_ORG_CODE) And _
            sRentGroupCode = pData(CONST_RENT_GROUP_CODE) And _
            sEqTypeCode = pData(CONST_EQ_TYPE_CODE) And _
            sReqPiority = pData(CONST_REQ_PRIORITY_DESC) Then
            
            sOrgCode = pData(CONST_ORG_CODE)
            sRentGroupCode = pData(CONST_RENT_GROUP_CODE)
            sEqTypeCode = pData(CONST_EQ_TYPE_CODE)
            sReqPiority = pData(CONST_REQ_PRIORITY_DESC)
            
            For j = 0 To CONST_DOH_NO - 1
               pData(j) = ""
            Next j
            count = count - 1
         Else
            sOrgCode = pData(CONST_ORG_CODE)
            sRentGroupCode = pData(CONST_RENT_GROUP_CODE)
            sEqTypeCode = pData(CONST_EQ_TYPE_CODE)
            sReqPiority = pData(CONST_REQ_PRIORITY_DESC)
            
         End If

      End If
      count = count + 1
      mArray.Add pData
   Next i
   
   mGridEX.Rebind
   LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

'Private Function AddVarData(ByVal pSASD As Long) As Boolean
'On Error GoTo ErrHandle
'Dim sEng_From As String
'Dim sEng_To As String
'Dim sOrg_From As String
'Dim sOrg_To As String
'Dim sMake As String
'Dim sModel As String
'Dim sModel_like As String
'Dim sRunning As String
'Dim sYear As String
'
'
'   sEng_From = Trim$(txtEngId_From.Text)
'   sEng_To = Trim$(txtEngId_To.Text)
'
''      If Len(sEng_From) <> 0 And Len(sEng_To) = 0 Then sEng_To = sEng_From
''      If Len(sEng_From) = 0 And Len(sEng_To) <> 0 Then sEng_From = sEng_To
'
'   If Trim$(mskOrgid_from.Text) <> gConstOrgFormat Then
'      sOrg_From = Format_Org(Trim$(mskOrgid_from.Text), False)
'   Else
'      sOrg_From = ""
'   End If
'   If Trim$(mskOrgid_To.Text) <> gConstOrgFormat Then
'      sOrg_To = Format_Org(Trim$(mskOrgid_To.Text), False)
'   Else
'      sOrg_To = ""
'   End If
''      If Len(sOrg_From) <> 0 And Len(sOrg_To) = 0 Then sOrg_To = sOrg_From
''      If Len(sOrg_From) = 0 And Len(sOrg_To) <> 0 Then sOrg_From = sOrg_To
'
'
'   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
'   If Not AddEXtra_Var(gSaSc, pSASD) Then GoTo BEFORE_EXIT
'   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", "2") Then GoTo BEFORE_EXIT
'   If Len(sEng_From) > 0 Then
'      If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE_FROM", sEng_From) Then GoTo BEFORE_EXIT
'   End If
'   If Len(sEng_To) > 0 Then
'      If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE_TO", sEng_To) Then GoTo BEFORE_EXIT
'   End If
'   If Len(sOrg_From) > 0 Then
'      If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_FROM", sOrg_From) Then GoTo BEFORE_EXIT
'   End If
'   If Len(sOrg_To) > 0 Then
''(Bug) 20/01/2005 Nung ORG_CODE_TO ผิด
'      If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_TO", sOrg_To) Then GoTo BEFORE_EXIT
'   End If
'   If Trim$(sMake) <> "" Then
'      If Not SASDAddVar(gSaSc, pSASD, "EQ_MAKE_CODE", sMake) Then GoTo BEFORE_EXIT
'   End If
'   If Trim$(sRunning) <> "" Then
'      If Not SASDAddVar(gSaSc, pSASD, "EQ_NUM", sRunning) Then GoTo BEFORE_EXIT
'   End If
'   If Not SASDAddVar(gSaSc, pSASD, "EQ_MODEL_NAME_LIKE", sModel_like) Then GoTo BEFORE_EXIT
'   If Trim$(sModel) <> "" Then
'      If Not SASDAddVar(gSaSc, pSASD, "EQ_MODEL_NAME", sModel) Then GoTo BEFORE_EXIT
'   End If
'   If Trim$(sYear) <> "" Then
'      If Not SASDAddVar(gSaSc, pSASD, "MFG_YEAR", sYear) Then GoTo BEFORE_EXIT
'   End If
'   If Trim$(BUDGET_EQUIP_TYPE) <> "" Then
'      If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT
'   End If
'
'BEFORE_EXIT:
'   Exit Function
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "AddVarData")
'   Err.Raise gErrhandler.LastErrNo, "AddVarData", gErrhandler.LastErrMsg
'End Function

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
