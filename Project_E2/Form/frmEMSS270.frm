VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmEMSS270 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7395
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   12060
   LinkTopic       =   "Form1"
   ScaleHeight     =   7395
   ScaleWidth      =   12060
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   1500
      Left            =   45
      TabIndex        =   24
      Top             =   4995
      Width           =   11700
      Begin EMS.SmartTextBox txtSumDrive 
         Height          =   315
         Left            =   9510
         TabIndex        =   33
         TabStop         =   0   'False
         Top             =   630
         Width           =   1515
         _extentx        =   2672
         _extenty        =   556
         alignment       =   1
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
         textfont        =   "frmEMSS270.frx":0000
      End
      Begin EMS.SmartTextBox txtSumAmount 
         Height          =   315
         Left            =   9510
         TabIndex        =   34
         TabStop         =   0   'False
         Top             =   270
         Width           =   1515
         _extentx        =   2672
         _extenty        =   556
         alignment       =   1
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
         textfont        =   "frmEMSS270.frx":002C
      End
      Begin EMS.SmartTextBox txtAmountO 
         Height          =   315
         Left            =   5850
         TabIndex        =   35
         TabStop         =   0   'False
         Top             =   1035
         Width           =   1005
         _extentx        =   1773
         _extenty        =   556
         alignment       =   1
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
         textfont        =   "frmEMSS270.frx":0058
      End
      Begin EMS.SmartTextBox txtAmountS 
         Height          =   315
         Left            =   5850
         TabIndex        =   36
         TabStop         =   0   'False
         Top             =   630
         Width           =   1005
         _extentx        =   1773
         _extenty        =   556
         alignment       =   1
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
         textfont        =   "frmEMSS270.frx":0084
      End
      Begin EMS.SmartTextBox txtAmountV 
         Height          =   315
         Left            =   5850
         TabIndex        =   37
         TabStop         =   0   'False
         Top             =   225
         Width           =   1005
         _extentx        =   1773
         _extenty        =   556
         alignment       =   1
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
         textfont        =   "frmEMSS270.frx":00B0
      End
      Begin EMS.SmartTextBox txtAmountC 
         Height          =   315
         Left            =   2385
         TabIndex        =   38
         TabStop         =   0   'False
         Top             =   1035
         Width           =   1005
         _extentx        =   1773
         _extenty        =   556
         alignment       =   1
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
         textfont        =   "frmEMSS270.frx":00DC
      End
      Begin EMS.SmartTextBox txtAmountM 
         Height          =   315
         Left            =   2385
         TabIndex        =   39
         TabStop         =   0   'False
         Top             =   630
         Width           =   1005
         _extentx        =   1773
         _extenty        =   556
         alignment       =   1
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
         textfont        =   "frmEMSS270.frx":0108
      End
      Begin EMS.SmartTextBox txtAmountW 
         Height          =   315
         Left            =   2385
         TabIndex        =   40
         TabStop         =   0   'False
         Top             =   225
         Width           =   1005
         _extentx        =   1773
         _extenty        =   556
         alignment       =   1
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
         textfont        =   "frmEMSS270.frx":0134
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "บาท"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   7
         Left            =   3420
         TabIndex        =   48
         Top             =   630
         Width           =   285
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "บาท"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   6
         Left            =   3420
         TabIndex        =   47
         Top             =   1035
         Width           =   285
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "บาท"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   5
         Left            =   6885
         TabIndex        =   46
         Top             =   225
         Width           =   285
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "บาท"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   4
         Left            =   6885
         TabIndex        =   45
         Top             =   630
         Width           =   285
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "บาท"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   3
         Left            =   6885
         TabIndex        =   44
         Top             =   1035
         Width           =   285
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "บาท"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   240
         Index           =   2
         Left            =   11115
         TabIndex        =   43
         Top             =   270
         Width           =   345
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "บาท"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   240
         Index           =   1
         Left            =   11115
         TabIndex        =   42
         Top             =   630
         Width           =   345
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "บาท"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   0
         Left            =   3420
         TabIndex        =   41
         Top             =   225
         Width           =   285
      End
      Begin VB.Label lblAmountM 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "รวมค่าเช่างานของผู้ให้เช่า"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   525
         TabIndex        =   32
         Top             =   630
         Width           =   1800
      End
      Begin VB.Label lblAmountC 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "รวมค่าเช่าฉุกเฉิน/สาธารณะ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   360
         TabIndex        =   31
         Top             =   1035
         Width           =   1965
      End
      Begin VB.Label lblAmountV 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "รวมค่าเช่างานอื่นๆของกรมฯ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3870
         TabIndex        =   30
         Top             =   225
         Width           =   1935
      End
      Begin VB.Label lblAmountS 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "รวมค่าเช่างานนอกกรม"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   4200
         TabIndex        =   29
         Top             =   630
         Width           =   1605
      End
      Begin VB.Label lblAmountO 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "รวมค่าเช่ารองานระหว่างเช่า"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3885
         TabIndex        =   28
         Top             =   1035
         Width           =   1935
      End
      Begin VB.Label lblSumAmount 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "รวมค่าเช่าทั้งหมด"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   240
         Left            =   8040
         TabIndex        =   27
         Top             =   270
         Width           =   1425
      End
      Begin VB.Label lblSumDrive 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "รวมค่าพนักงานขับ/ควบคุม"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   240
         Left            =   7320
         TabIndex        =   26
         Top             =   630
         Width           =   2145
      End
      Begin VB.Label lblAmountW 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "รวมค่าเช่างานตามปกติ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   735
         TabIndex        =   25
         Top             =   225
         Width           =   1590
      End
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00FF0000&
      Height          =   585
      Left            =   1485
      TabIndex        =   21
      Top             =   6510
      Width           =   6045
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลง File :"
         Height          =   285
         Left            =   120
         TabIndex        =   11
         Top             =   210
         Width           =   1095
      End
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Enabled         =   0   'False
         Height          =   375
         Left            =   5430
         TabIndex        =   13
         TabStop         =   0   'False
         Top             =   150
         Width           =   375
      End
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1230
         TabIndex        =   12
         TabStop         =   0   'False
         Top             =   180
         Width           =   4155
         _extentx        =   7329
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   14737632
         disableforecolor=   16777215
         locked          =   -1  'True
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS270.frx":0160
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10155
      TabIndex        =   14
      Top             =   6630
      Width           =   1335
   End
   Begin VB.Frame s 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1245
      Left            =   0
      TabIndex        =   0
      Top             =   120
      Width           =   11700
      Begin VB.ComboBox cboMonth 
         Height          =   315
         Index           =   1
         Left            =   7200
         TabIndex        =   3
         Top             =   345
         Width           =   1815
      End
      Begin VB.ComboBox cboMonth 
         Height          =   315
         Index           =   0
         Left            =   4200
         TabIndex        =   2
         Top             =   345
         Width           =   1815
      End
      Begin VB.CommandButton cmdOrg 
         Caption         =   "..."
         Height          =   300
         Index           =   1
         Left            =   6480
         Style           =   1  'Graphical
         TabIndex        =   7
         TabStop         =   0   'False
         Top             =   740
         Width           =   315
      End
      Begin VB.CommandButton cmdOrg 
         Caption         =   "..."
         Height          =   300
         Index           =   0
         Left            =   2580
         Style           =   1  'Graphical
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   750
         Width           =   315
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   10035
         TabIndex        =   8
         Top             =   345
         Width           =   1335
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   10035
         TabIndex        =   9
         Top             =   705
         Width           =   1335
      End
      Begin EMS.SmartTextBox txtBudgetYear 
         Height          =   315
         Left            =   1920
         TabIndex        =   1
         Top             =   345
         Width           =   645
         _extentx        =   1138
         _extenty        =   556
         alignment       =   2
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
         textfont        =   "frmEMSS270.frx":018C
      End
      Begin EMS.SmartTextBox txtOrg 
         Height          =   315
         Index           =   0
         Left            =   2940
         TabIndex        =   15
         TabStop         =   0   'False
         Top             =   750
         Width           =   2325
         _extentx        =   4101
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
         textfont        =   "frmEMSS270.frx":01B8
      End
      Begin EMS.SmartTextBox txtOrg 
         Height          =   315
         Index           =   1
         Left            =   6840
         TabIndex        =   16
         TabStop         =   0   'False
         Top             =   750
         Width           =   2640
         _extentx        =   4657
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
         textfont        =   "frmEMSS270.frx":01E4
      End
      Begin MSMask.MaskEdBox mskOrg 
         Height          =   300
         Index           =   1
         Left            =   5820
         TabIndex        =   6
         Top             =   750
         Width           =   630
         _ExtentX        =   1111
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskOrg 
         Height          =   300
         Index           =   0
         Left            =   1920
         TabIndex        =   4
         Top             =   750
         Width           =   630
         _ExtentX        =   1111
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin VB.Label lblToMonth 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   6930
         TabIndex        =   23
         Top             =   360
         Width           =   180
      End
      Begin VB.Label lblFromMonth 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เดือน"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3730
         TabIndex        =   20
         Top             =   365
         Width           =   390
      End
      Begin VB.Label lblToRentOrg 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   5400
         TabIndex        =   19
         Top             =   765
         Width           =   315
      End
      Begin VB.Label lblFrRentOrg 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   " ศูนย์เครื่องจักรกล"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   510
         TabIndex        =   18
         Top             =   765
         Width           =   1305
      End
      Begin VB.Label lblBudgetYear 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ปีงบประมาณ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   960
         TabIndex        =   17
         Top             =   360
         Width           =   870
      End
   End
   Begin VB.CommandButton cmdExportFile 
      Caption         =   "นำลง File"
      Height          =   375
      Left            =   0
      TabIndex        =   10
      Top             =   6630
      Width           =   1335
   End
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   6000
      Top             =   60
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      Filter          =   "*.txt"
   End
   Begin GridEX20.GridEX grdData 
      Height          =   3645
      Left            =   0
      TabIndex        =   22
      Top             =   1350
      Width           =   11715
      _ExtentX        =   20664
      _ExtentY        =   6429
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
      FormatStyle(1)  =   "frmEMSS270.frx":0210
      FormatStyle(2)  =   "frmEMSS270.frx":036C
      FormatStyle(3)  =   "frmEMSS270.frx":041C
      FormatStyle(4)  =   "frmEMSS270.frx":04D0
      FormatStyle(5)  =   "frmEMSS270.frx":05A8
      FormatStyle(6)  =   "frmEMSS270.frx":0660
      FormatStyle(7)  =   "frmEMSS270.frx":0740
      ImageCount      =   0
      PrinterProperties=   "frmEMSS270.frx":0760
   End
End
Attribute VB_Name = "frmEMSS270"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS270"
Private Const SCREEN_ID = "EMSS270"
Private Const TITLE_NAME = "สืบค้นชั่วโมงการปฏิบัติงานสะสมและรายได้สะสม"

Private Const FilterPic = "CSV (*.csv)|*.csv|Text (*.txt)|*.txt"
Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Private mClsReport As clsReport
Private mErrCode As Long
Private iMode As Enum_ScrMode
Private bFromLoad As Boolean

Private mFromMonth As String
Private mToMonth As String
Private mOrgId(2) As String


Private Const CONST_COL_COUNT = 23
Private Const CONST_SEQ = 0
Private Const CONST_DOH_NO = 1
Private Const CONST_OWNER_ORG = 2
Private Const CONST_RENTER_NAME = 3
Private Const CONST_TOT_WORK_W = 4
Private Const CONST_TOT_WORK_M = 5
Private Const CONST_TOT_WORK_C = 6
Private Const CONST_TOT_WORK_V = 7
Private Const CONST_TOT_WORK_O = 8
Private Const CONST_TOT_WORK_F = 9
Private Const CONST_TOT_WORK_R = 10
Private Const CONST_TOT_WORK_S = 11
Private Const CONST_TOT_WORK_N = 12
Private Const CONST_TOT_WORK_U = 13
Private Const CONST_TOT_WORK_Y = 14
Private Const CONST_TOT_AMOUNT_W = 15
Private Const CONST_TOT_AMOUNT_M = 16
Private Const CONST_TOT_AMOUNT_C = 17
Private Const CONST_TOT_AMOUNT_V = 18
Private Const CONST_TOT_AMOUNT_O = 19
Private Const CONST_TOT_AMOUNT_S = 20
Private Const CONST_TOT_AMOUNT = 21
Private Const CONST_TOTAL_DRIVE = 22

Private Const CONST_BATH_THAI = "บาท"

Private ColumnName(CONST_COL_COUNT) As String




'================================ Sub Program ================================

Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub


Private Sub SplitOrg_Code(ByVal pData As String, ByRef sOrgCode As String, ByRef sOrgSubCode As String)
On Error GoTo ErrHandle

sOrgCode = Mid$(pData, 1, 3)
sOrgSubCode = Mid$(pData, 5, 2)

sOrgCode = Replace(sOrgCode, "_", "0")
sOrgSubCode = Replace(sOrgSubCode, "_", "0")

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SplitOrg_Code")
   Err.Raise gErrhandler.LastErrNo, "SplitOrg_Code", gErrhandler.LastErrMsg
End Sub

Private Function GetOrg_ID(mskAd As MaskEdBox, ByVal pCaption As String, DescAdderss As SmartTextBox) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pData(10) As String
Dim mServiceName As String
Dim sOrg_code As String, sOrgSubCode As String
GetOrg_ID = False

Call SplitOrg_Code(mskAd.Text, sOrg_code, sOrgSubCode)
pSASD = gSASc.SASDAlloc
If Not modUtil.SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSASc, pSASD, "ORG_INT_TYPE", "I") Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSASc, pSASD, "ORG_CODE", sOrg_code) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSASc, pSASD, "ORG_SUBCODE", sOrgSubCode) Then GoTo BEFORE_EXIT


mServiceName = "E1_GetOrg"
If Not modUtil.CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
sData = gSASc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DATA_NOT_FOUND Then
   Call GetResMsg(0, GetMsg(No_Data_Found, pCaption), , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

pData(0) = SASDGetValue(gSASc, rcode, "ORG_ID")
pData(1) = SASDGetValue(gSASc, rcode, "ORG_NAME")
pData(2) = SASDGetValue(gSASc, rcode, "ORG_CENTER")
pData(3) = SASDGetValue(gSASc, rcode, "ORG_TASK")
pData(4) = SASDGetValue(gSASc, rcode, "ORG_LEVEL")
pData(5) = SASDGetValue(gSASc, rcode, "PRV_ID")
pData(6) = ""
pData(7) = ""
pData(8) = SASDGetValue(gSASc, rcode, "ORG_PORTION")
pData(9) = SASDGetValue(gSASc, rcode, "STATUS")
pData(10) = SASDGetValue(gSASc, rcode, "ORG_ID_PARENT")

mskAd.Text = sOrg_code & "-" & sOrgSubCode
mskAd.tag = Trim$(pData(0))
DescAdderss.Text = pData(1)

GetOrg_ID = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetOrg_ID")
   Err.Raise gErrhandler.LastErrNo, "GetOrg_ID", gErrhandler.LastErrMsg
End Function




Private Sub InitGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Dim i As Long
Dim pTmpDesc As String
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)
   
   i = 0


   pTmpDesc = "ลำดับที่"
   ColumnName(i) = pTmpDesc
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, pTmpDesc, 4, jgexAlignCenter)
   i = i + 1
   
   pTmpDesc = "หมายเลขเครื่องจักรกล"
   ColumnName(i) = pTmpDesc
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, pTmpDesc, 4, jgexAlignCenter)
   i = i + 1
   
   pTmpDesc = "ศูนย์เครื่องจักรกลต้นสังกัด"
   ColumnName(i) = pTmpDesc
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, pTmpDesc, 5, jgexAlignLeft)
   i = i + 1
   
   pTmpDesc = "ผู้เช่า"
   ColumnName(i) = pTmpDesc
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, pTmpDesc, 5, jgexAlignLeft)
   i = i + 1
   
   pTmpDesc = "งานตามหน้าที่ปกติ W"
   ColumnName(i) = pTmpDesc
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, pTmpDesc, 3, jgexAlignRight)
   i = i + 1
   
   pTmpDesc = "งานของผู้ให้เช่า M"
   ColumnName(i) = pTmpDesc
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, pTmpDesc, 3, jgexAlignRight)
   i = i + 1
   
   pTmpDesc = "ฉุกเฉิน/สาธารณะ C"
   ColumnName(i) = pTmpDesc
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, pTmpDesc, 3, jgexAlignRight)
   i = i + 1
   
   pTmpDesc = "งานอื่นๆของกรมฯ V"
   ColumnName(i) = pTmpDesc
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, pTmpDesc, 3, jgexAlignRight)
   i = i + 1
   
   pTmpDesc = "งานนอกกรมฯ O"
   ColumnName(i) = pTmpDesc
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, pTmpDesc, 3, jgexAlignRight)
   i = i + 1
   
   pTmpDesc = "อุปสรรคธรรมชาติ F"
   ColumnName(i) = pTmpDesc
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, pTmpDesc, 6, jgexAlignRight)
   i = i + 1
   
   pTmpDesc = "ชำรุด/บริการหล่อลื่น R"
   ColumnName(i) = pTmpDesc
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, pTmpDesc, 3, jgexAlignRight)
   i = i + 1
   
   pTmpDesc = "รองานระหว่างเช่า S"
   ColumnName(i) = pTmpDesc
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, pTmpDesc, 3, jgexAlignRight)
   i = i + 1
   
   pTmpDesc = "รอสนับสนุนงาน N"
   ColumnName(i) = pTmpDesc
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, pTmpDesc, 3, jgexAlignRight)
   i = i + 1
   
   pTmpDesc = "ความผิดของผู้ให้เช่า U"
   ColumnName(i) = pTmpDesc
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, pTmpDesc, 3, jgexAlignRight)
   i = i + 1
   
   pTmpDesc = "รอเช่าใช้ Y"
   ColumnName(i) = pTmpDesc
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, pTmpDesc, 3, jgexAlignRight)
   i = i + 1
   
   pTmpDesc = "ค่าเช่างานตามปกติ"
   ColumnName(i) = pTmpDesc
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, pTmpDesc, 4, jgexAlignRight)
   i = i + 1
   
   pTmpDesc = "ค่าเช่างานของผู้ให้เช่า"
   ColumnName(i) = pTmpDesc
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, pTmpDesc, 4, jgexAlignRight)
   i = i + 1
   
   pTmpDesc = "ค่าเช่าฉุกเฉิน/สาธารณะ"
   ColumnName(i) = pTmpDesc
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, pTmpDesc, 4, jgexAlignRight)
   i = i + 1
   
   pTmpDesc = "ค่าเช่างานอื่นๆของกรมฯ"
   ColumnName(i) = pTmpDesc
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, pTmpDesc, 4, jgexAlignRight)
   i = i + 1
   
   pTmpDesc = "ค่าเช่างานนอกกรม"
   ColumnName(i) = pTmpDesc
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, pTmpDesc, 4, jgexAlignRight)
   i = i + 1
   
   pTmpDesc = "ค่าเช่ารองานระหว่างเช่า"
   ColumnName(i) = pTmpDesc
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, pTmpDesc, 4, jgexAlignRight)
   i = i + 1
   
   pTmpDesc = "รวมค่าเช่า"
   ColumnName(i) = pTmpDesc
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, pTmpDesc, 4, jgexAlignRight)
   i = i + 1
   
   pTmpDesc = "ค่าพนักงานขับ/ควบคุม"
   ColumnName(i) = pTmpDesc
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, pTmpDesc, 2, jgexAlignRight)
   i = i + 1
   
   m_TotalWidth = 24
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 900)
   
   Call mCArray.init(CONST_COL_COUNT)
   
   
   Call mCGridEX.InitObject(grdData, mCArray, , False)



 grdData.Columns(1).Width = 700
 grdData.Columns(2).Width = 1800
 grdData.Columns(3).Width = 2820
 grdData.Columns(4).Width = 2955
 grdData.Columns(5).Width = 1725
 grdData.Columns(6).Width = 1500
 grdData.Columns(7).Width = 1650
 grdData.Columns(8).Width = 1635
 grdData.Columns(9).Width = 1350
 grdData.Columns(10).Width = 1725
 grdData.Columns(11).Width = 1875
 grdData.Columns(12).Width = 1545
 grdData.Columns(13).Width = 1605
 grdData.Columns(14).Width = 1935
 grdData.Columns(15).Width = 1800
 grdData.Columns(16).Width = 1800
 grdData.Columns(17).Width = 1800
 grdData.Columns(18).Width = 1800
 grdData.Columns(19).Width = 1800
 grdData.Columns(20).Width = 1800
 grdData.Columns(21).Width = 1800
 grdData.Columns(22).Width = 2200
 grdData.Columns(23).Width = 2600
 
'   mCGridEX.ColumnFormat(CONST_EN_TYPE_NAME + 1) = cfNone
'   mCGridEX.ColumnFormat(CONST_REMARK + 1) = cfNone
   grdData.Columns(21).Width = 1850
   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub cboMonth_Click(Index As Integer)
On Error GoTo ErrHandle

  Call ClearResult

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboMonth_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkToFile_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

 If chkToFile.value = checked Then
      cmdToFile.Enabled = True
      txtToFile.Locked = False
      txtToFile.Text = gAppPathReport & SCREEN_ID & ".csv"
   Else
      cmdToFile.Enabled = True
      txtToFile.Text = ""
      txtToFile.Locked = True
   End If

   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkToFile_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call ClearField
   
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
Private Sub ClearField()
On Error GoTo ErrHandle
   Dim obj As Control
            
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      End If
      If TypeOf obj Is MaskEdBox Then
         If obj.Name = mskOrg(0).Name Then
            obj.Text = gConstOrgFormat
         ElseIf obj.Name = mskOrg(1).Name Then
            obj.Text = gConstOrgFormat
'         ElseIf obj.Name = mskDohNo.Name Then
'            If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then
'               obj.Text = gConstMachineFormat9
'            Else
'               obj.Text = gConstMachineFormat8
'            End If
         Else
            'obj.Text = gConstMskDate
         End If
      End If
   Next
   
   mFromMonth = ""
   mToMonth = ""
   
   cboMonth(0).listindex = -1
   cboMonth(1).listindex = -1
   chkToFile.value = Unchecked
   
   mCArray.Clear
   mCGridEX.Rebind
   cmdExportFile.Enabled = False
   chkToFile.value = False
   Frame3.Enabled = False
   mLock.UnlockUI: If txtBudgetYear.Enabled Then txtBudgetYear.SetFocus
   
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub ClearResult()
On Error GoTo ErrHandle

   mCArray.Clear
   mCGridEX.Rebind
   cmdExportFile.Enabled = False
   chkToFile.value = Unchecked
   txtAmountW.Text = ""
   txtAmountV.Text = ""
   txtAmountM.Text = ""
   txtAmountS.Text = ""
   txtAmountC.Text = ""
   txtAmountO.Text = ""
   txtSumAmount.Text = ""
   txtSumDrive.Text = ""
   txtToFile.Text = ""
   Frame3.Enabled = False
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearResult")
   Err.Raise gErrhandler.LastErrNo, "ClearResult", gErrhandler.LastErrMsg
End Sub

Private Sub cmdExportFile_Click()
On Error GoTo ErrHandle

   If Not mLock.lockUI Then
      Exit Sub
   End If

   If chkToFile.value Then
   
      Dim filename As String
      filename = Trim$(txtToFile.Text)
   
   
      Call RenderDataFromObjectInArray
   
      If ExportFile.ExportFile(filename, ColumnName, mCArray) Then GoTo BEFORE_EXIT
      Call MsgBox("นำลง File เสร็จสิ้น", vbOKOnly, "แจ้งเตือน")
      
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdExportFile_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

' *** Render Sum Data To Array For Export File ***
Private Sub RenderDataFromObjectInArray()
On Error GoTo ErrHandle
   Dim pData() As String
   
   ReDim pData(CONST_COL_COUNT) As String

   pData(0) = ""
   pData(1) = ""
   pData(2) = ""
   pData(3) = ""
   mCArray.Add pData

   pData(0) = lblAmountW.Caption
   pData(1) = Trim$(txtAmountW.Text) & " " & CONST_BATH_THAI
   pData(2) = lblAmountV.Caption
   pData(3) = Trim$(txtAmountV.Text) & " " & CONST_BATH_THAI
   mCArray.Add pData
   
   pData(0) = lblAmountM.Caption
   pData(1) = Trim$(txtAmountM.Text) & " " & CONST_BATH_THAI
   pData(2) = lblAmountS.Caption
   pData(3) = Trim$(txtAmountS.Text) & " " & CONST_BATH_THAI
   mCArray.Add pData
   
   pData(0) = lblAmountC.Caption
   pData(1) = Trim$(txtAmountC.Text) & " " & CONST_BATH_THAI
   pData(2) = lblAmountO.Caption
   pData(3) = Trim$(txtAmountO.Text) & " " & CONST_BATH_THAI
   mCArray.Add pData
   
   pData(0) = lblSumAmount.Caption
   pData(1) = Trim$(txtSumAmount.Text) & " " & CONST_BATH_THAI
   pData(2) = lblSumDrive.Caption
   pData(3) = Trim$(txtSumDrive.Text) & " " & CONST_BATH_THAI
   mCArray.Add pData

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RenderDataFromObjectInArray")
   Err.Raise gErrhandler.LastErrNo, "RenderDataFromObjectInArray", gErrhandler.LastErrMsg
End Sub

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call MycmdSearch_Click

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
Private Sub MycmdSearch_Click()
On Error GoTo ErrHandle

   Call ClearResult
   If Not Validate_Data Then GoTo BEFORE_EXIT
   If Not LoadData Then
      mCArray.Clear
      mCGridEX.Rebind
      cmdExportFile.Enabled = False
      chkToFile.value = Unchecked
      txtAmountW.Text = ""
      txtAmountV.Text = ""
      txtAmountM.Text = ""
      txtAmountS.Text = ""
      txtAmountC.Text = ""
      txtAmountO.Text = ""
      txtSumAmount.Text = ""
      txtSumDrive.Text = ""
      txtToFile.Text = ""
      Frame3.Enabled = False
      GoTo BEFORE_EXIT
   End If
   cmdExportFile.Enabled = True
   Frame3.Enabled = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MycmdSearch_Click")
   Err.Raise gErrhandler.LastErrNo, "MycmdSearch_Click", gErrhandler.LastErrMsg
End Sub

Private Function Validate_Data() As Boolean
On Error GoTo ErrHandle
 '  Dim sFormat As String

   Validate_Data = False
   
'   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then  'ในเงินทุน
'      sFormat = gConstMachineFormat9
'   Else 'นอกเงินทุน
'      sFormat = gConstMachineFormat8
'   End If

   Dim isFromSetFocus As Boolean

'   If Trim$(txtBudgetYear.Text) = "" Then
'      Call GetResMsg(0, GetMsg(Missing_Data, lblBudgetYear.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
'      mLock.UnlockUI: If txtBudgetYear.Enabled Then txtBudgetYear.SetFocus
'      GoTo BEFORE_EXIT
'   End If
'
'   If Len(Trim$(txtBudgetYear.Text)) < 4 Or val(Trim$(txtBudgetYear.Text)) < 2500 Then
'      Call GetResMsg(0, GetMsg(No_Data_Match, lblBudgetYear.Caption, "ค่าที่ระบุต้องไม่ตำกว่า 2500"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'      mLock.UnlockUI: If txtBudgetYear.Enabled Then txtBudgetYear.SetFocus
'      GoTo BEFORE_EXIT
'   End If
   
   If Not ValidateBudgetMonth(mLock, lblFromMonth, cboMonth(0), lblToMonth, cboMonth(1), lblBudgetYear, txtBudgetYear, True, False) Then
      mLock.UnlockUI
      GoTo BEFORE_EXIT
   End If
   

   If Not Global_Validate_OrgCode_FromTo(mskOrg(0), mskOrg(1), txtOrg(0), txtOrg(1), True, isFromSetFocus) Then
      mLock.UnlockUI
      If isFromSetFocus Then
         If mskOrg(0).Enabled Then mskOrg(0).SetFocus
      Else
         If mskOrg(1).Enabled Then mskOrg(1).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   
   If chkToFile.value Then
      If Trim$(txtToFile.Text) <> "" Then
         If Not Check_PathFile(Trim$(txtToFile.Text)) Then GoTo BEFORE_EXIT
      End If
   End If
   
   Validate_Data = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Data")
   Err.Raise gErrhandler.LastErrNo, "Validate_Data", gErrhandler.LastErrMsg
End Function


Private Function LoadData() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim sData As String
   Dim pData() As String, pDataReturn() As String
   Dim i As Long, lngRowCount As Long, lngColCount As Long
   Dim blnFlagOverLimitRows As Boolean, bEOF As Boolean
   Dim cls As clsPipeData

   ' *** Sum_Detail ***
   Dim pDohNo As String: Dim pOwnerOrg As String
   Dim pRenterName As String: Dim pTotWorkW As String
   Dim pTotWorkM As String: Dim pTotWorkC As String
   Dim pTotWorkV As String: Dim pTotWorkO As String
   Dim pTotWorkF As String: Dim pTotWorkR As String
   Dim pTotWorkS As String: Dim pTotWorkN As String
   Dim pTotWorkU As String: Dim pTotWorkY As String
   Dim pTotAmountW As String: Dim pTotAmountM As String
   Dim pTotAmountC As String: Dim pTotAmountV As String
   Dim pTotAmountO As String: Dim pTotAmountS As String
   Dim pTotAmount As String: Dim pTotalDrive As String

   ' *** Sum_Amount ***
   Dim pSumAmountW As String: Dim pSumAmountM As String
   Dim pSumAmountC As String: Dim pSumAmountV As String
   Dim pSumAmountO As String: Dim pSumAmountS As String
   Dim pSumAmount As String: Dim pSumDrive As String


   LoadData = False
   'mArray.Clear
   'mGridEX.Rebind
   
   pSASD = gSASc.SASDAlloc

   If Not AddVarData(pSASD) Then GoTo BEFORE_EXIT
   
   ' *** Call Service ***
   If Not CallService(gSASc, "E2_SrhCalRent", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSASc, rcode) Then GoTo BEFORE_EXIT

   'Output Data
   sData = gSASc.SASDGetValue(rcode, "ROW_COUNT")
   lngRowCount = val(sData)

   lngRowCount = SASDGetValue(gSASc, rcode, row_count)
   lngColCount = SASDGetValue(gSASc, rcode, COL_COUNT)
   ReDim pDataReturn(lngColCount - 1) As String
   ReDim pData(CONST_COL_COUNT - 1) As String
   
   Set cls = New clsPipeData
   If Not cls.init(gSASc, ColumnPipe, lngRowCount, CONST_COL_COUNT, rcode) Then GoTo BEFORE_EXIT
   

   
   Call cls.SetValue(CONST_DOH_NO, "DOH_NO")
   Call cls.SetValue(CONST_OWNER_ORG, "OWNER_ORG")
   Call cls.SetValue(CONST_RENTER_NAME, "RENTER_NAME")
   Call cls.SetValue(CONST_TOT_WORK_W, "TOT_WORK_W")
   Call cls.SetValue(CONST_TOT_WORK_M, "TOT_WORK_M")
   Call cls.SetValue(CONST_TOT_WORK_C, "TOT_WORK_C")
   Call cls.SetValue(CONST_TOT_WORK_V, "TOT_WORK_V")
   Call cls.SetValue(CONST_TOT_WORK_O, "TOT_WORK_O")
   Call cls.SetValue(CONST_TOT_WORK_F, "TOT_WORK_F")
   Call cls.SetValue(CONST_TOT_WORK_R, "TOT_WORK_R")
   Call cls.SetValue(CONST_TOT_WORK_S, "TOT_WORK_S")
   Call cls.SetValue(CONST_TOT_WORK_N, "TOT_WORK_N")
   Call cls.SetValue(CONST_TOT_WORK_U, "TOT_WORK_U")
   Call cls.SetValue(CONST_TOT_AMOUNT_W, "TOT_AMOUNT_W")
   Call cls.SetValue(CONST_TOT_AMOUNT_M, "TOT_AMOUNT_M")
   Call cls.SetValue(CONST_TOT_AMOUNT_C, "TOT_AMOUNT_C")
   Call cls.SetValue(CONST_TOT_AMOUNT_V, "TOT_AMOUNT_V")
   Call cls.SetValue(CONST_TOT_AMOUNT_O, "TOT_AMOUNT_O")
   Call cls.SetValue(CONST_TOT_AMOUNT_S, "TOT_AMOUNT_S")
   Call cls.SetValue(CONST_TOT_AMOUNT, "TOTAL_AMOUNT")
   Call cls.SetValue(CONST_TOTAL_DRIVE, "TOTAL_DRIVE")
   Call cls.SetValue(CONST_TOT_WORK_Y, "TOT_WORK_Y")


   For i = 0 To lngRowCount - 1
      pDohNo = cls.GetValue(CONST_DOH_NO)
      pOwnerOrg = cls.GetValue(CONST_OWNER_ORG)
      pRenterName = cls.GetValue(CONST_RENTER_NAME)
      pTotWorkW = cls.GetValue(CONST_TOT_WORK_W)
      pTotWorkM = cls.GetValue(CONST_TOT_WORK_M)
      pTotWorkC = cls.GetValue(CONST_TOT_WORK_C)
      pTotWorkV = cls.GetValue(CONST_TOT_WORK_V)
      pTotWorkO = cls.GetValue(CONST_TOT_WORK_O)
      pTotWorkF = cls.GetValue(CONST_TOT_WORK_F)
      pTotWorkR = cls.GetValue(CONST_TOT_WORK_R)
      pTotWorkS = cls.GetValue(CONST_TOT_WORK_S)
      pTotWorkN = cls.GetValue(CONST_TOT_WORK_N)
      pTotWorkU = cls.GetValue(CONST_TOT_WORK_U)
      pTotAmountW = cls.GetValue(CONST_TOT_AMOUNT_W)
      pTotAmountM = cls.GetValue(CONST_TOT_AMOUNT_M)
      pTotAmountC = cls.GetValue(CONST_TOT_AMOUNT_C)
      pTotAmountV = cls.GetValue(CONST_TOT_AMOUNT_V)
      pTotAmountO = cls.GetValue(CONST_TOT_AMOUNT_O)
      pTotAmountS = cls.GetValue(CONST_TOT_AMOUNT_S)
      pTotAmount = cls.GetValue(CONST_TOT_AMOUNT)
      pTotalDrive = cls.GetValue(CONST_TOTAL_DRIVE)
      pTotWorkY = cls.GetValue(CONST_TOT_WORK_Y)
      
      pData(CONST_SEQ) = i + 1
      pData(CONST_DOH_NO) = Format_Machine(pDohNo, True)
      pData(CONST_OWNER_ORG) = pOwnerOrg
      pData(CONST_RENTER_NAME) = pRenterName
      pData(CONST_TOT_WORK_W) = FormatNumberEx(pTotWorkW, 0, , "-")
      pData(CONST_TOT_WORK_M) = FormatNumberEx(pTotWorkM, 0, , "-")
      pData(CONST_TOT_WORK_C) = FormatNumberEx(pTotWorkC, 0, , "-")
      pData(CONST_TOT_WORK_V) = FormatNumberEx(pTotWorkV, 0, , "-")
      pData(CONST_TOT_WORK_O) = FormatNumberEx(pTotWorkO, 0, , "-")
      pData(CONST_TOT_WORK_F) = FormatNumberEx(pTotWorkF, 0, , "-")
      pData(CONST_TOT_WORK_R) = FormatNumberEx(pTotWorkR, 0, , "-")
      pData(CONST_TOT_WORK_S) = FormatNumberEx(pTotWorkS, 0, , "-")
      pData(CONST_TOT_WORK_N) = FormatNumberEx(pTotWorkN, 0, , "-")
      pData(CONST_TOT_WORK_U) = FormatNumberEx(pTotWorkU, 0, , "-")
      pData(CONST_TOT_WORK_Y) = FormatNumberEx(pTotWorkY, 0, , "-")
      pData(CONST_TOT_AMOUNT_W) = Format_Number(pTotAmountW)
      pData(CONST_TOT_AMOUNT_M) = Format_Number(pTotAmountM)
      pData(CONST_TOT_AMOUNT_C) = Format_Number(pTotAmountC)
      pData(CONST_TOT_AMOUNT_V) = Format_Number(pTotAmountV)
      pData(CONST_TOT_AMOUNT_O) = Format_Number(pTotAmountO)
      pData(CONST_TOT_AMOUNT_S) = Format_Number(pTotAmountS)
      pData(CONST_TOT_AMOUNT) = Format_Number(pTotAmount)
      pData(CONST_TOTAL_DRIVE) = Format_Number(pTotalDrive)

      mCArray.Add pData
   Next i

   mCGridEX.Rebind
   
   pSumAmountW = gSASc.SASDGetValue(rcode, "SUM_AMOUNT_W")
   pSumAmountM = gSASc.SASDGetValue(rcode, "SUM_AMOUNT_M")
   pSumAmountC = gSASc.SASDGetValue(rcode, "SUM_AMOUNT_C")
   pSumAmountV = gSASc.SASDGetValue(rcode, "SUM_AMOUNT_V")
   pSumAmountO = gSASc.SASDGetValue(rcode, "SUM_AMOUNT_O")
   pSumAmountS = gSASc.SASDGetValue(rcode, "SUM_AMOUNT_S")
   pSumAmount = gSASc.SASDGetValue(rcode, "SUM_AMOUNT")
   pSumDrive = gSASc.SASDGetValue(rcode, "SUM_DRIVE")
   
   txtAmountW.Text = Format_Number(pSumAmountW)
   txtAmountM.Text = Format_Number(pSumAmountM)
   txtAmountC.Text = Format_Number(pSumAmountC)
   txtAmountV.Text = Format_Number(pSumAmountV)
   txtAmountO.Text = Format_Number(pSumAmountO)
   txtAmountS.Text = Format_Number(pSumAmountS)
   txtSumAmount.Text = Format_Number(pSumAmount)
   txtSumDrive.Text = Format_Number(pSumDrive)
   
   LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function



Private Function AddVarData(ByVal pSASD As Long) As Boolean
On Error GoTo ErrHandle

   Dim pBudgetEquipType As String
   Dim pRentOrgFrom As String
   Dim pRentOrgTo As String
   Dim pBudgetYear As String
   Dim pMonthFrom As String
   Dim pMonthTo As String
   
   AddVarData = False

   pBudgetEquipType = ""
   pRentOrgFrom = ""
   pRentOrgTo = ""
   pBudgetYear = ""
   pMonthFrom = ""
   pMonthTo = ""

   pBudgetEquipType = gCurrBudgetEquipType
   pBudgetYear = Trim$(txtBudgetYear.Text)
   pRentOrgFrom = Format_Org(Trim$(mskOrg(0).Text), False)
   
   Call GetIndexOfCboBudgetMonth(cboMonth(0), mFromMonth)
   Call GetIndexOfCboBudgetMonth(cboMonth(1), mToMonth)
   
   If Trim$(mskOrg(1).Text) <> gConstOrgFormat Then pRentOrgTo = Format_Org(Trim$(mskOrg(1).Text), False)
   
   
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", pBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", pBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RENT_ORG_FROM", pRentOrgFrom) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSASc, pSASD, "MONTH_FR", mFromMonth) Then GoTo BEFORE_EXIT
   
   
   'If mFromMonth <> mToMonth Then If Not SASDAddVar(gSASc, pSASD, "MONTH_TO", mToMonth) Then GoTo BEFORE_EXIT
   If mFromMonth <> "" And mToMonth = "" Then
      mToMonth = mFromMonth
      If Not SASDAddVar(gSASc, pSASD, "MONTH_TO", mToMonth) Then GoTo BEFORE_EXIT
   ElseIf mToMonth <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "MONTH_TO", mToMonth) Then GoTo BEFORE_EXIT
   End If

   If pRentOrgTo <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "RENT_ORG_TO", pRentOrgTo) Then GoTo BEFORE_EXIT
   End If
   
   AddVarData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVarData")
   Err.Raise gErrhandler.LastErrNo, "AddVarData", gErrhandler.LastErrMsg
End Function



Private Sub cmdToFile_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If


   If Not SelectFileDialog(cmdDialog, txtToFile) Then
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdToFile_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SelectFile()
On Error GoTo ErrHandle
Dim PathName As String

   cmdDialog.filename = ""
   cmdDialog.DialogTitle = "ระบุชื่อ File"
   cmdDialog.InitDir = gAppPathReport
   cmdDialog.DefaultExt = "txt"
   cmdDialog.Flags = cdlOFNOverwritePrompt
   cmdDialog.Filter = FilterPic
   cmdDialog.FilterIndex = 1
   cmdDialog.ShowSave
   PathName = cmdDialog.filename

   If PathName = "" Then
      txtToFile.Text = ""
      chkToFile.value = Unchecked
      txtToFile.Locked = True
      cmdToFile.Enabled = True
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
'===================================== Event =====================================

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.lockUI Then
      Exit Sub
   End If
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   
   Call InitForm_Style(Me, True, True)
   Call InitGrid
   Call initCombo
   
   cmdExportFile.Enabled = False
   cmdToFile.Enabled = False
   txtToFile.Locked = True
   chkToFile.value = False
   Frame3.Enabled = False
   
   txtBudgetYear.Text = gUser.Default_Budget_Year
   mskOrg(0).Text = Format_Org(gUser.ORG_FULLCODE)
   txtOrg(0).Text = gUser.ORG_NAME
   
   bFromLoad = True
   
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

Private Sub initCombo()
On Error GoTo ErrHandle

   'If Not LoadDataCbo_RentType(cboRentType, mRentType(), True, True) Then GoTo BEFORE_EXIT
   LoadCboMonth (0)
   LoadCboMonth (1)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "initCombo")
   Err.Raise gErrhandler.LastErrNo, "initCombo", gErrhandler.LastErrMsg
End Sub

Private Sub LoadCboMonth(ByVal iCombo As Integer)
Dim i As Integer
On Error Resume Next

   Call LoadComboBudgetMonth(cboMonth(0))
   Call LoadComboBudgetMonth(cboMonth(1))
End Sub


Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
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

'===================================== Button ====================================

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



' ********************************* RENT_ORG *****************************
Private Sub mskOrg_Change(Index As Integer)
On Error GoTo ErrHandle

   txtOrg(Index).Text = ""
   Call ClearResult
   
'   mCArray.Clear
'   mCGridEX.Rebind
'   cmdExportFile.Enabled = False
'   chkToFile.value = Unchecked
'   txtAmountW.Text = ""
'   txtAmountV.Text = ""
'   txtAmountM.Text = ""
'   txtAmountS.Text = ""
'   txtAmountC.Text = ""
'   txtAmountO.Text = ""
'   txtSumAmount.Text = ""
'   txtSumDrive.Text = ""
'   txtToFile.Text = ""
'   Frame3.Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub mskOrg_GotFocus(Index As Integer)
On Error GoTo ErrHandle
   Call SetHighLightMaskEdBox(mskOrg(Index))
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub mskOrg_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
Dim pOrgID As String
Dim pOrgCode As String
Dim pOrgSubCode As String
Dim pOrgName As String

Dim sSERVICE_OPTION As String
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If mskOrg(Index).Text = gConstOrgFormat Then GoTo BEFORE_EXIT
   If KeyCode = 13 Then
      If Not Validate_Org(mskOrg(Index), , "หน่วยงานต้นสังกัด") Then mLock.UnlockUI: If mskOrg(Index).Enabled Then mskOrg(Index).SetFocus: GoTo BEFORE_EXIT
      'If chkOrg_int = Check_True Then sSERVICE_OPTION = "I" Else sSERVICE_OPTION = "E"
      sSERVICE_OPTION = "I"
      
      If Not modLookup.GetOrg(pOrgCode, pOrgSubCode, pOrgID, pOrgName, mskOrg(Index)) Then GoTo BEFORE_EXIT
    
      mskOrg(Index).Text = pOrgCode & "-" & pOrgSubCode
      txtOrg(Index).Text = pOrgName
      mOrgId(Index) = pOrgID
      
      'If Not LoadDataOrg(mskOrg(Index), "หน่วยงานต้นสังกัด", sOrg_name, sORG_ID, sSERVICE_OPTION) Then mLock.UnlockUI: If mskOrg(Index).Enabled Then mskOrg(Index).SetFocus: GoTo BEFORE_EXIT
      'txtOrg(Index).Text = sOrg_name
     ' mORG_ID = sOrg_ID
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub cmdOrg_Click(Index As Integer)

On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call LoadDataOrgList(mskOrg(Index), txtOrg(Index))
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrg_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If

End Sub
Private Sub LoadDataOrgList(ByRef txt As Control, ByRef txtName As Control)
On Error GoTo ErrHandle
Dim frm As frmEMSS138
Dim sData As String

   Set frm = New frmEMSS138
   frm.gService_Type = gOrgLevel.Department
   frm.gAmphur_Level = "Y"
   Load frm
   frm.show vbModal
   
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


Private Sub cboMonth_LostFocus(Index As Integer)
On Error GoTo ErrHandle
   Dim pRentMonth As String

   pRentMonth = ""

   pRentMonth = cboMonth(Index).listindex
   If pRentMonth >= 0 Then
      If Len(pRentMonth) = 1 Then
         If pRentMonth = "9" Then
            pRentMonth = CStr(val(pRentMonth) + 1)
         Else
            pRentMonth = "0" & CStr(val(pRentMonth) + 1)
         End If
      Else
         pRentMonth = CStr(val(pRentMonth) + 1)
      End If

   Else
      pRentMonth = ""
   End If

   If Index = 0 Then
      mFromMonth = pRentMonth
   ElseIf Index = 1 Then
      mToMonth = pRentMonth
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboMonth_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtBudgetYear_Change()
On Error GoTo ErrHandle

   Call ClearResult

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBudgetYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

