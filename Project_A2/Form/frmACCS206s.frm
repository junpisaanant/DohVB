VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmACCS206s 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "ค้นหาใบแจ้งหนี้ค่าเช่า"
   ClientHeight    =   3120
   ClientLeft      =   45
   ClientTop       =   780
   ClientWidth     =   8235
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3120
   ScaleWidth      =   8235
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ตกลง"
      Height          =   375
      Left            =   30
      TabIndex        =   28
      Top             =   2730
      Width           =   1275
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   6930
      TabIndex        =   27
      Top             =   2730
      Width           =   1275
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00FFFFFF&
      Height          =   2775
      Left            =   0
      TabIndex        =   0
      Top             =   -60
      Width           =   8235
      Begin VB.ComboBox cboOrgTask 
         Height          =   315
         Left            =   1455
         Style           =   2  'Dropdown List
         TabIndex        =   40
         Top             =   1260
         Width           =   1980
      End
      Begin EMS.SmartTextBox txtRentYear 
         Height          =   315
         Left            =   6585
         TabIndex        =   39
         Top             =   180
         Width           =   705
         _ExtentX        =   1244
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
         MaxValue        =   2575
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
      Begin VB.ComboBox cboMonth 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   4515
         Style           =   2  'Dropdown List
         TabIndex        =   37
         Top             =   180
         Width           =   1485
      End
      Begin EMS.SmartTextBox txtBudgetYear 
         Height          =   315
         Left            =   2010
         TabIndex        =   35
         Top             =   180
         Width           =   705
         _ExtentX        =   1244
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
         MaxValue        =   2999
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
      Begin EMS.SmartTextBox txtRentOrgName 
         Height          =   315
         Left            =   2565
         TabIndex        =   33
         TabStop         =   0   'False
         Top             =   1980
         Width           =   4095
         _ExtentX        =   7223
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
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
      Begin VB.CommandButton cmdRentOrg 
         Caption         =   "..."
         Height          =   320
         Left            =   2160
         TabIndex        =   32
         Top             =   1980
         Width           =   375
      End
      Begin VB.CommandButton cmdOrg 
         Caption         =   "..."
         Height          =   320
         Left            =   2160
         TabIndex        =   11
         Top             =   2340
         Width           =   375
      End
      Begin VB.ComboBox cboRenterType 
         Height          =   315
         Left            =   1455
         Style           =   2  'Dropdown List
         TabIndex        =   9
         Top             =   1590
         Width           =   1980
      End
      Begin VB.CommandButton cmdRenterCode 
         Caption         =   "..."
         Height          =   320
         Left            =   4170
         TabIndex        =   8
         Top             =   1590
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   3
         Left            =   7710
         Style           =   1  'Graphical
         TabIndex        =   5
         Top             =   540
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   2
         Left            =   5640
         Style           =   1  'Graphical
         TabIndex        =   4
         Top             =   540
         Width           =   375
      End
      Begin VB.ComboBox cboStepFlag 
         Height          =   315
         Left            =   4515
         Style           =   2  'Dropdown List
         TabIndex        =   3
         Top             =   1260
         Width           =   1545
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   0
         Left            =   5640
         Style           =   1  'Graphical
         TabIndex        =   2
         Top             =   900
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   1
         Left            =   7710
         Style           =   1  'Graphical
         TabIndex        =   1
         Top             =   900
         Width           =   375
      End
      Begin EMS.SmartTextBox txtDocNo 
         Height          =   315
         Left            =   1455
         TabIndex        =   6
         Top             =   900
         Width           =   1905
         _ExtentX        =   3360
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin EMS.SmartTextBox txtInvDocNo 
         Height          =   315
         Left            =   1455
         TabIndex        =   7
         Top             =   540
         Width           =   1905
         _ExtentX        =   3360
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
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
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Left            =   2565
         TabIndex        =   10
         TabStop         =   0   'False
         Top             =   2340
         Width           =   4095
         _ExtentX        =   7223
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
      Begin EMS.SmartTextBox txtRenterCode 
         Height          =   315
         Left            =   3435
         TabIndex        =   12
         Top             =   1590
         Width           =   705
         _ExtentX        =   1244
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
         MaxValue        =   0
         MaxLength       =   5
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
      Begin EMS.SmartTextBox txtRenterName 
         Height          =   315
         Left            =   4575
         TabIndex        =   13
         TabStop         =   0   'False
         Top             =   1590
         Width           =   3510
         _ExtentX        =   6191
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
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   3
         Left            =   6585
         TabIndex        =   14
         Top             =   540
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
         Index           =   2
         Left            =   4515
         TabIndex        =   15
         Top             =   540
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
         Left            =   4515
         TabIndex        =   16
         Top             =   900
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
         Index           =   1
         Left            =   6585
         TabIndex        =   17
         Top             =   900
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
      Begin MSMask.MaskEdBox mskOrgCode 
         Height          =   300
         Left            =   1455
         TabIndex        =   29
         Top             =   2340
         Width           =   675
         _ExtentX        =   1191
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskRentOrgCode 
         Height          =   300
         Left            =   1455
         TabIndex        =   31
         Top             =   1980
         Width           =   675
         _ExtentX        =   1191
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin VB.Label labOrgTask 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ประเภทงาน"
         Height          =   195
         Left            =   390
         TabIndex        =   41
         Top             =   1320
         Width           =   975
      End
      Begin VB.Label Label11 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ปี"
         Height          =   195
         Left            =   6120
         TabIndex        =   38
         Top             =   240
         Width           =   345
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ค่าเช่าประจำเดือน"
         Height          =   195
         Left            =   3120
         TabIndex        =   36
         Top             =   240
         Width           =   1275
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ค่าเช่าประจำปีงบประมาณ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   170
         TabIndex        =   34
         Top             =   240
         Width           =   1785
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ศูนย์ฯ ผู้ให้เช่า"
         Height          =   195
         Left            =   90
         TabIndex        =   30
         Top             =   2040
         Width           =   1275
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ผู้ออกใบแจ้งหนี้"
         Height          =   195
         Left            =   270
         TabIndex        =   26
         Top             =   2400
         Width           =   1095
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ผู้เช่า"
         Height          =   195
         Left            =   1005
         TabIndex        =   25
         Top             =   1650
         Width           =   360
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ใบแจ้งหนี้เลขที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   300
         TabIndex        =   24
         Top             =   600
         Width           =   1065
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลขที่หนังสือ"
         Height          =   195
         Left            =   525
         TabIndex        =   23
         Top             =   960
         Width           =   840
      End
      Begin VB.Label Label8 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "วันที่แจ้งหนี้"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3570
         TabIndex        =   22
         Top             =   600
         Width           =   825
      End
      Begin VB.Label lblEndDate 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   6285
         TabIndex        =   21
         Top             =   600
         Width           =   180
      End
      Begin VB.Label Label9 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ขั้นตอน"
         Height          =   225
         Left            =   3870
         TabIndex        =   20
         Top             =   1305
         Width           =   525
      End
      Begin VB.Label Label10 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "วันที่หนังสือ"
         Height          =   195
         Left            =   3600
         TabIndex        =   19
         Top             =   960
         Width           =   795
      End
      Begin VB.Label Label16 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึง"
         Height          =   195
         Left            =   6285
         TabIndex        =   18
         Top             =   930
         Width           =   180
      End
   End
End
Attribute VB_Name = "frmACCS206s"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mYEAR_MONTH As String
Private mOrgID As String
Private mSpId As String
Private mOrgCode As String
Private mOrgSubCode As String
Private mOrgName As String
Private mSelect As Boolean
Private bFromLoad As Boolean
Private mMP As Long
Private mClsOrg As clsOrg
Private mClsRentOrg As clsOrg
Private Const TITLE_NAME As String = "ค้นหาใบแจ้งหนี้ค่าเช่า"
Private Const MODULE_NAME As String = "frmACCS206s"
Private Const SCREEN_ID As String = "ACCS206s"
Private mLock As ClsLockUI
Private m_OPTION_STATUS As Boolean
Private mCancel As Boolean

Private sINV_DOC_DATE_FR As String
Private sINV_DOC_DATE_TO As String
Private sINV_DOC_NO As String
Private sDOC_NO As String
Private sDOC_DATE_FR As String
Private sDOC_DATE_TO As String
Private sORG_ID As String
Private sORG_TASK As String
Private sRENTER_ID As String
Private sSTEP_FLAG As String
Private sBUDGET_YEAR As String
Private sRENT_ORG_ID As String
Private sRENT_MONTH As String
Private sRENT_YEAR As String

Public Property Let pDOC_DATE_FR(val As String)
   sINV_DOC_DATE_FR = val
End Property

Public Property Let pDOC_DATE_TO(val As String)
   sINV_DOC_DATE_TO = val
End Property

Public Property Let pINV_DOC_NO(val As String)
   sINV_DOC_NO = val
End Property

Public Property Let pRENT_MONTH(val As String)
   sRENT_MONTH = val
End Property

Public Property Let pRENT_YEAR(val As String)
   sRENT_YEAR = val
End Property

Public Property Let pDOC_NO(val As String)
   sDOC_NO = val
End Property

Public Property Let pORG_ID(val As String)
   sORG_ID = val
End Property

Public Property Let pRENTER_ID(val As String)
   sRENTER_ID = val
End Property

Public Property Let pSTEP_FLAG(val As String)
   sSTEP_FLAG = val
End Property

Public Property Let pBUDGET_YEAR(val As String)
   sBUDGET_YEAR = val
End Property

Public Property Let pRENT_ORG_ID(val As String)
   sRENT_ORG_ID = val
End Property

Public Property Get pINV_DOC_DATE_FR() As String
   pINV_DOC_DATE_FR = sINV_DOC_DATE_FR
End Property

Public Property Get pINV_DOC_DATE_TO() As String
   pINV_DOC_DATE_TO = sINV_DOC_DATE_TO
End Property

Public Property Get pDOC_DATE_FR() As String
   sDOC_DATE_FR = sINV_DOC_DATE_FR
End Property

Public Property Get pDOC_DATE_TO() As String
   sDOC_DATE_TO = sINV_DOC_DATE_TO
End Property

Public Property Get pINV_DOC_NO() As String
   pINV_DOC_NO = sINV_DOC_NO
End Property

Public Property Get pRENT_MONTH() As String
   pRENT_MONTH = sRENT_MONTH
End Property

Public Property Get pRENT_YEAR() As String
   pRENT_YEAR = sRENT_YEAR
End Property

Public Property Get pORG_TASK() As String
   pORG_TASK = sORG_TASK
End Property

Public Property Get pDOC_NO() As String
   pDOC_NO = sDOC_NO
End Property

Public Property Get pORG_ID() As String
   pORG_ID = sORG_ID
End Property

Public Property Get pRENTER_ID() As String
   pRENTER_ID = sRENTER_ID
End Property

Public Property Get pSTEP_FLAG() As String
   pSTEP_FLAG = sSTEP_FLAG
End Property

Public Property Get pBUDGET_YEAR() As String
   pBUDGET_YEAR = sBUDGET_YEAR
End Property

Public Property Get pRENT_ORG_ID() As String
   pRENT_ORG_ID = sRENT_ORG_ID
End Property

Public Property Get Cancel() As Boolean
   Cancel = mCancel
End Property

Public Property Let gOPTION_STATUS(pData As Boolean)
   m_OPTION_STATUS = pData
End Property

Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub cboRenterType_Click()
On Error GoTo ErrHandle

txtRenterCode.tag = ""
txtRenterCode.Text = ""
txtRenterName.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboRenterType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
      mCancel = True
     Call DoExit

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrg_Click()
On Error GoTo ErrHandle
   
   Call OnCmdOrgClick(mskOrgCode, txtOrgName)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrg_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle
Dim i As Long
   mskOrgCode.Mask = gConstOrg
   i = 0
   txtBudgetYear.TabIndex = i
   i = i + 1
   cboMonth.TabIndex = i
   i = i + 1
   txtRentYear.TabIndex = i
   i = i + 1
   txtInvDocNo.TabIndex = i
   i = i + 1
   mskDate(2).TabIndex = i
   i = i + 1
   cmdDate(2).TabIndex = i
   i = i + 1
   mskDate(3).TabIndex = i
   i = i + 1
   cmdDate(3).TabIndex = i
   i = i + 1
   txtDocNo.TabIndex = i
   i = i + 1
   mskDate(0).TabIndex = i
   i = i + 1
   cmdDate(0).TabIndex = i
   i = i + 1
   mskDate(1).TabIndex = i
   i = i + 1
   cmdDate(1).TabIndex = i
   i = i + 1
   cboOrgTask.TabIndex = i
   i = i + 1
   cboStepFlag.TabIndex = i
   i = i + 1
   cboRenterType.TabIndex = i
   i = i + 1
   txtRenterCode.TabIndex = i
   i = i + 1
   cmdRenterCode.TabIndex = i
   i = i + 1
   txtRenterName.TabIndex = i
   i = i + 1
   
   mskRentOrgCode.TabIndex = i
   i = i + 1
   cmdRentOrg.TabIndex = i
   i = i + 1
   txtRentOrgName.TabIndex = i
   i = i + 1
   
   mskOrgCode.TabIndex = i
   i = i + 1
   cmdOrg.TabIndex = i
   i = i + 1
   txtOrgName.TabIndex = i
   i = i + 1
   cmdSearch.TabIndex = i
   i = i + 1
   cmdCancel.TabIndex = i
   i = i + 1
   
   cboStepFlag.listindex = 0
   Call SetDefault
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub cmdRenterCode_Click()
On Error GoTo ErrHandle
   
   Call OnCmdRenterClick(txtRenterCode, txtRenterName, cboRenterType)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdRenterCode_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdRentOrg_Click()
On Error GoTo ErrHandle
   
   Call OnCmdOrgClick(mskRentOrgCode, txtRentOrgName)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdRentOrg_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   Dim err As Enum_ErrorType
   Dim sMonth As String
   
   If Trim$(txtBudgetYear.Text) = "" Then
      MsgBox GetMsg(Missing_Data, Label2.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtBudgetYear.Visible And txtBudgetYear.Enabled Then
         txtBudgetYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(txtInvDocNo.Text) > 20 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ใบแจ้งหนี้เลขที่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If ChkSetFocus(txtInvDocNo) Then txtInvDocNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date_FromTo_Ex(mskDate(2), mskDate(3), "วันที่แจ้งหนี้", "วันที่แจ้งหนี้ (ถึง)", False, False, , err) Then
      mLock.UnlockUI
      If err = ERR_TYPE_FROM Then
         If ChkSetFocus(mskDate(2)) Then mskDate(2).SetFocus
      Else
         If ChkSetFocus(mskDate(3)) Then mskDate(3).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(txtDocNo.Text) > 20 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "เลขที่หนังสือ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If ChkSetFocus(txtDocNo) Then txtDocNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date_FromTo_Ex(mskDate(0), mskDate(1), "วันที่หนังสือ", "วันที่หนังสือ (ถึง)", , , , err) Then
      mLock.UnlockUI
      If err = ERR_TYPE_FROM Then
         If ChkSetFocus(mskDate(0)) Then mskDate(0).SetFocus
      Else
         If ChkSetFocus(mskDate(1)) Then mskDate(1).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If txtRenterCode.Text <> "" And txtRenterName.Text = "" Then
      If Not E2_GetRenter(txtRenterCode, txtRenterName, cboRenterType, False) Then
         Call GetResMsg(0, GetMsg(Invalid_Data, "ผู้เช่า"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If ChkSetFocus(txtRenterCode) Then txtRenterCode.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not gUser.IsOrgCenter Then
      If mskOrgCode.Text <> "240-00" And mskOrgCode.Text <> Format_Org(gUser.org_fullcode) And mskOrgCode.Text <> gConstOrgFormat Then
         Call GetResMsg(0, "สามารถค้นหาข้อมูลได้เฉพาะใบแจ้งหนี้ที่หน่วยงาน " & Format_Org(gUser.org_fullcode) & " เป็นผู้บันทึก และที่หน่วยงาน 240-00 บันทึกให้เท่านั้น", , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If ChkSetFocus(mskOrgCode) Then mskOrgCode.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If mskRentOrgCode.Text <> gConstOrgFormat And txtRentOrgName.Text = "" Then
      Set mClsRentOrg = New clsOrg
      If Not GetOrg_Acc(mClsRentOrg, mskRentOrgCode) Then
         mLock.UnlockUI
         If ChkSetFocus(mskRentOrgCode) Then mskRentOrgCode.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If mskOrgCode.Text <> gConstOrgFormat And txtOrgName.Text = "" Then
      Set mClsOrg = New clsOrg
      If Not GetOrg_Acc(mClsOrg, mskOrgCode) Then
         mLock.UnlockUI
         If ChkSetFocus(mskOrgCode) Then mskOrgCode.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
          
   If cboMonth.Text <> "" Then
      Call GetIndexOfCboMonth(cboMonth, sMonth)
      sMonth = Format$(val(sMonth), "00")
      If txtRentYear.Text = "" Then
                  MsgBox GetMsg(Missing_Data, "ปี"), vbExclamation, MSG_TITLE_EXCLAMATION
                  mLock.UnlockUI
                  If txtRentYear.Visible And txtRentYear.Enabled Then
                     txtRentYear.SetFocus
                  End If
                  GoTo BEFORE_EXIT
      End If
   End If
   
   If txtRentYear.Text <> "" And Len(txtRentYear.Text) <> 4 Then
         Call GetResMsg(0, GetMsg(Invalid_Data, "ปี"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If ChkSetFocus(txtRentYear) Then txtRentYear.SetFocus
         GoTo BEFORE_EXIT
   End If
   
   
   sINV_DOC_DATE_FR = DateDMY2YMD(mskDate(2).Text)
   sINV_DOC_DATE_TO = DateDMY2YMD(mskDate(3).Text)
   sINV_DOC_NO = Trim$(txtInvDocNo.Text)
   sDOC_NO = Trim$(txtDocNo.Text)
   sDOC_DATE_FR = DateDMY2YMD(mskDate(0).Text)
   sDOC_DATE_TO = DateDMY2YMD(mskDate(1).Text)
   sORG_ID = mskOrgCode.tag
   sRENTER_ID = txtRenterCode.tag
   sSTEP_FLAG = GetStepFlag(cboStepFlag.Text)
   sBUDGET_YEAR = Trim$(txtBudgetYear.Text)
   sRENT_MONTH = sMonth
   sRENT_YEAR = Trim$(txtRentYear.Text)
   sRENT_ORG_ID = mskRentOrgCode.tag
   
   Select Case cboOrgTask.listindex
      Case 0: sORG_TASK = ""
      Case 1: sORG_TASK = "B"   ' งานบำรุง
      Case 2: sORG_TASK = "K"   ' งานก่อสร้าง
      Case Else: sORG_TASK = ""
   End Select
   

   mCancel = False
   Me.Hide
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearch_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New ClsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Me.tag = SCREEN_ID
   Me.Caption = TITLE_NAME & " [" & (SCREEN_ID) & "]"
   Call InitForm_Style(Me, True, True)
   bFromLoad = True
   
    Dim i As Integer
   For i = 0 To cmdDate.count - 1
      cmdDate(i).Picture = LoadResPicture("CALENDAR", 0)
   Next
   
   cboMonth.Clear
   Call LoadComboMonth(cboMonth)
   Call cboMonth.AddItem("", 0)
   
   Call initCombo
   Call SetTabIndex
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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle



BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Sub mskOrgCode_Click()
On Error GoTo ErrHandle
   
   txtRenterName.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_Click")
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

Private Sub mskOrgCode_Change()
On Error GoTo ErrHandle
   
   txtOrgName.Text = ""
   mskOrgCode.tag = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightMaskEdBox(mskOrgCode)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Set mClsOrg = New clsOrg
   If KeyAscii <> vbKeyReturn Then GoTo BEFORE_EXIT
   Call GetOrg_Acc(mClsOrg, mskOrgCode)
   txtOrgName.Text = mClsOrg.org_name
   
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Sub initCombo()
On Error GoTo ErrHandle

   cboRenterType.Clear
   cboRenterType.AddItem RENTER_TYPE_DESC_A
   cboRenterType.AddItem RENTER_TYPE_DESC_B
   cboRenterType.AddItem RENTER_TYPE_DESC_C
   cboRenterType.AddItem RENTER_TYPE_DESC_D
   cboRenterType.listindex = 0
   
   cboOrgTask.Clear
   cboOrgTask.AddItem "ทั้งหมด"
   cboOrgTask.AddItem "งานบำรุง"
   cboOrgTask.AddItem "งานก่อสร้าง"
   cboOrgTask.listindex = 0
   
   Call LoadComboStepFlag(cboStepFlag)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "initCombo")
   err.Raise gErrhandler.LastErrNo, "initCombo", gErrhandler.LastErrMsg
End Sub
   

Private Sub mskRentOrgCode_Change()
On Error GoTo ErrHandle
   
   txtRentOrgName.Text = ""
   mskRentOrgCode.tag = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskRentOrgCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskRentOrgCode_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightMaskEdBox(mskRentOrgCode)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskRentOrgCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskRentOrgCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Set mClsRentOrg = New clsOrg
   If KeyAscii <> vbKeyReturn Then GoTo BEFORE_EXIT
   Call GetOrg_Acc(mClsRentOrg, mskRentOrgCode)
   txtRentOrgName.Text = mClsRentOrg.org_name
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskRentOrgCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRenterCode_Change()
On Error GoTo ErrHandle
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


Private Sub txtRenterCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyAscii <> vbKeyReturn Then GoTo BEFORE_EXIT
   Call E2_GetRenter(txtRenterCode, txtRenterName, cboRenterType)
   
BEFORE_EXIT:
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


Private Function GetCboRenterTypeCode() As String
   Select Case cboRenterType.listindex
      Case 0: GetCboRenterTypeCode = RENTER_TYPE_CODE_A
      Case 1: GetCboRenterTypeCode = RENTER_TYPE_CODE_B
      Case 2: GetCboRenterTypeCode = RENTER_TYPE_CODE_C
      Case 3: GetCboRenterTypeCode = RENTER_TYPE_CODE_D
   End Select
End Function


Private Sub SetDefault()
On Error GoTo ErrHandle
   mskOrgCode.Text = Format_Org(gUser.org_fullcode)
   mskOrgCode.tag = gUser.ORG_ID
   txtOrgName.Text = gUser.org_name
    txtBudgetYear.Text = gUser.Default_Budget_Year
    
   If gUser.ORG_CENTER = "N" Then
      mskRentOrgCode.Text = Format_Org(gUser.org_fullcode)
      mskRentOrgCode.tag = gUser.ORG_ID
      txtRentOrgName.Text = gUser.org_name
      mskRentOrgCode.Enabled = False
      cmdRentOrg.Enabled = False
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetDefault")
   err.Raise gErrhandler.LastErrNo, "SetDefault", gErrhandler.LastErrMsg
End Sub
