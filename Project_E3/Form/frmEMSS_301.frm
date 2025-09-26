VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS_301 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   6180
   ClientLeft      =   2880
   ClientTop       =   3120
   ClientWidth     =   9720
   FillColor       =   &H00FF0000&
   ForeColor       =   &H00FFFFFF&
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6180
   ScaleWidth      =   9720
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      ForeColor       =   &H00000000&
      Height          =   2280
      Left            =   60
      TabIndex        =   0
      Top             =   60
      Width           =   9585
      Begin VB.OptionButton optRent 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ศูนย์เครื่องจักรกลผู้เช่า"
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   3240
         TabIndex        =   29
         Top             =   360
         Width           =   2055
      End
      Begin VB.OptionButton optOwn 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ศูนย์เครื่องจักรกลต้นสังกัด"
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   750
         TabIndex        =   28
         Top             =   360
         Width           =   2355
      End
      Begin MSMask.MaskEdBox mskOrgCode 
         Height          =   315
         Left            =   1530
         TabIndex        =   1
         Top             =   735
         Width           =   615
         _ExtentX        =   1085
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         BackColor       =   16777215
         ForeColor       =   0
         PromptChar      =   "_"
      End
      Begin VB.CommandButton cmdId_Cap 
         Caption         =   "..."
         Height          =   300
         Left            =   2190
         Style           =   1  'Graphical
         TabIndex        =   11
         TabStop         =   0   'False
         Top             =   1830
         Width           =   315
      End
      Begin VB.CommandButton cmdId_Make 
         Caption         =   "..."
         Height          =   300
         Left            =   2190
         Style           =   1  'Graphical
         TabIndex        =   8
         TabStop         =   0   'False
         Top             =   1470
         Width           =   315
      End
      Begin VB.CommandButton cmdId_Eng 
         Caption         =   "..."
         Height          =   300
         Left            =   2190
         Style           =   1  'Graphical
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   1110
         Width           =   315
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   8025
         TabIndex        =   16
         Top             =   270
         Width           =   1335
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   8025
         TabIndex        =   17
         Top             =   630
         Width           =   1335
      End
      Begin EMS.SmartTextBox txtTypeCode 
         Height          =   315
         Left            =   1530
         TabIndex        =   4
         Top             =   1110
         Width           =   615
         _ExtentX        =   1085
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   2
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
      Begin EMS.SmartTextBox txtmakeCode 
         Height          =   315
         Left            =   1530
         TabIndex        =   7
         Top             =   1470
         Width           =   615
         _ExtentX        =   1085
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   3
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
      Begin EMS.SmartTextBox txtCap_Code 
         Height          =   315
         Left            =   1530
         TabIndex        =   10
         Top             =   1830
         Width           =   615
         _ExtentX        =   1085
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   1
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
      Begin EMS.SmartTextBox txtRunning 
         Height          =   315
         Left            =   6345
         TabIndex        =   13
         Top             =   780
         Width           =   990
         _ExtentX        =   1746
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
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
      Begin EMS.SmartTextBox txtYear 
         Height          =   315
         Left            =   6345
         TabIndex        =   14
         Top             =   1140
         Width           =   990
         _ExtentX        =   1746
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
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
      Begin EMS.SmartTextBox txtLicense_Num 
         Height          =   315
         Left            =   6345
         TabIndex        =   15
         Top             =   1500
         Width           =   1440
         _ExtentX        =   2540
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   10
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
      Begin EMS.SmartTextBox txtDescTypeCode 
         Height          =   315
         Left            =   2550
         TabIndex        =   6
         TabStop         =   0   'False
         Top             =   1110
         Width           =   2085
         _ExtentX        =   3678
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
      Begin EMS.SmartTextBox txtDesc_Make_code 
         Height          =   315
         Left            =   2550
         TabIndex        =   9
         TabStop         =   0   'False
         Top             =   1470
         Width           =   2085
         _ExtentX        =   3678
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
      Begin EMS.SmartTextBox txtDesc_Cap_Code 
         Height          =   315
         Left            =   2550
         TabIndex        =   12
         TabStop         =   0   'False
         Top             =   1830
         Width           =   2085
         _ExtentX        =   3678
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
      Begin EMS.SmartTextBox txtDescOrgCode 
         Height          =   315
         Left            =   2550
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   750
         Width           =   2085
         _ExtentX        =   3678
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
      Begin VB.CommandButton cmdId_Org 
         Caption         =   "..."
         Height          =   300
         Left            =   2190
         Style           =   1  'Graphical
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   750
         Width           =   315
      End
      Begin VB.Label lblOrg 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ศูนย์เครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   210
         TabIndex        =   27
         Top             =   750
         Width           =   1260
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ปี ค.ศ."
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   5760
         TabIndex        =   26
         Top             =   1140
         Width           =   465
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "Running Number"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   5055
         TabIndex        =   25
         Top             =   780
         Width           =   1200
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "หมายเลขทะเบียน"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   5010
         TabIndex        =   24
         Top             =   1500
         Width           =   1245
      End
      Begin VB.Label lblType 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "รหัสเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   255
         TabIndex        =   23
         Top             =   1095
         Width           =   1200
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "รหัสยี่ห้อ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   870
         TabIndex        =   22
         Top             =   1470
         Width           =   585
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "รหัสสมรรถนะ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   495
         TabIndex        =   21
         Top             =   1830
         Width           =   960
      End
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   60
      TabIndex        =   19
      Top             =   5760
      Width           =   1230
   End
   Begin VB.CommandButton cmdEnd 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   8400
      TabIndex        =   20
      Top             =   5760
      Width           =   1230
   End
   Begin GridEX20.GridEX grdEX 
      Height          =   3300
      Left            =   60
      TabIndex        =   18
      Top             =   2370
      Width           =   9585
      _ExtentX        =   16907
      _ExtentY        =   5821
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      HideSelection   =   2
      HeaderStyle     =   3
      MethodHoldFields=   -1  'True
      ForeColorInfoText=   8421504
      ForeColorHeader =   0
      AllowEdit       =   0   'False
      BorderStyle     =   2
      GroupByBoxVisible=   0   'False
      RowHeaders      =   -1  'True
      DataMode        =   99
      GridLinesColor  =   8421504
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   7
      Column(1)       =   "frmEMSS_301.frx":0000
      Column(2)       =   "frmEMSS_301.frx":0174
      Column(3)       =   "frmEMSS_301.frx":02C4
      Column(4)       =   "frmEMSS_301.frx":03DC
      Column(5)       =   "frmEMSS_301.frx":04F4
      Column(6)       =   "frmEMSS_301.frx":061C
      Column(7)       =   "frmEMSS_301.frx":0714
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS_301.frx":0824
      FormatStyle(2)  =   "frmEMSS_301.frx":095C
      FormatStyle(3)  =   "frmEMSS_301.frx":0A0C
      FormatStyle(4)  =   "frmEMSS_301.frx":0AC0
      FormatStyle(5)  =   "frmEMSS_301.frx":0B74
      FormatStyle(6)  =   "frmEMSS_301.frx":0C2C
      ImageCount      =   0
      PrinterProperties=   "frmEMSS_301.frx":0D0C
   End
End
Attribute VB_Name = "frmEMSS_301"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const CONST_COL_COUNT = 13
Private Const CONST_DOH_NO = 0   ' หมายเลขเครื่องจักรกล
Private Const CONST_EQ_TYPE_NAME = 1 'ชื่อประเภท
Private Const CONST_EQ_CAP_NAME = 2 'สมรรถนะ
Private Const CONST_EQ_MAKE_NAME = 3 'ยี่ห้อ
Private Const CONST_LICENSE_NUM = 4 'หมายเลขทะเบียน
Private Const CONST_ENGINE_NUM = 5 'หมายเลขเครื่องยนต์
Private Const CONST_CHASSIS_NUM = 6  'หมายเลขคัชซีส์(ตัวรถ)
Private Const CONST_ENGINE_CUR_NUM = 7 'หมายเลขเครื่องยนต์ปัจจุบัน
Private Const CONST_OWNER_FULLNAME = 8 'หน่วยงานต้นสังกัด
Private Const CONST_RENT_FULLNAME = 9 'หน่วยงานผู้เช่า

Private Const CONST_DOH_ID = 10 'ID ของเครื่องจักรกล
Private Const CONST_EQ_NUM = 11 'Running
Private Const CONST_EQ_MODEL_NAME = 12 'รุ่น

Private Const CONST_SERVICE_OPTION_RENT_ORG_ID = "1"
Private Const CONST_SERVICE_OPTION_OWNER_ORG_ID = "2"

Private mCArray As CGrdArray
Private mCGridEx As CGridEX

Private mCase As String
Private mblnCmdOK As Boolean
Private mCurrBudgetEquipType As String

Private mblnFromSrhPage As Boolean
Private mSearchEqStatus As String

Private s_DOH_NO As String
Private s_EQ_TYPE_NAME As String
Private s_EQ_CAP_NAME As String
Private s_EQ_MAKE_NAME As String
Private s_LICENSE_NUM As String
Private s_ENGINE_NUM As String
Private s_CHASSIS_NUM As String
Private s_ENGINE_CUR_NUM As String
Private s_DOH_ID As String
Private s_EQ_NUM As String
Private mModelName As String
Private mOrgId As String
Private mOwnerOrg As Boolean
Private mLockOrg As Boolean
Private mUnlockOrg As Boolean
Private mProtectOrg As Boolean

Private mMP As Long
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS301"
Private Const SCREEN_ID = "EMSS301"
Private Const TITLE_NAME = "ค้นหาหมายเลขเครื่องจักรกล"

Public Property Get gDOH_NO() As String
   gDOH_NO = s_DOH_NO
End Property

Public Property Get gEQ_TYPE_NAME() As String
   gEQ_TYPE_NAME = s_EQ_TYPE_NAME
End Property

Public Property Get gEQ_CAP_NAME() As String
   gEQ_CAP_NAME = s_EQ_CAP_NAME
End Property

Public Property Get gEQ_MAKE_NAME() As String
   gEQ_MAKE_NAME = s_EQ_MAKE_NAME
End Property

Public Property Get gLICENSE_NUM() As String
   gLICENSE_NUM = s_LICENSE_NUM
End Property

Public Property Get gENGINE_NUM() As String
   gENGINE_NUM = s_ENGINE_NUM
End Property

Public Property Get gCHASSIS_NUM() As String
   gCHASSIS_NUM = s_CHASSIS_NUM
End Property

Public Property Get gENGINE_CUR_NUM() As String
   gENGINE_CUR_NUM = s_ENGINE_CUR_NUM
End Property

Public Property Get gDOH_ID() As String
   gDOH_ID = s_DOH_ID
End Property

Public Property Get gEQ_NUM() As String
   gEQ_NUM = s_EQ_NUM
End Property

Public Property Get gEQ_MODEL_NAME() As String
   gEQ_MODEL_NAME = mModelName
End Property


Public Property Let gCase(pData As String)
   mCase = pData
End Property

Public Property Get gCase() As String
   gCase = mCase
End Property

Public Property Get gConfirm() As Boolean
   gConfirm = mblnCmdOK
End Property

Public Property Let gFromSrh(pData As Boolean)
   mblnFromSrhPage = pData
End Property

Public Property Let SearchEqStatus(pData As String)
   mSearchEqStatus = pData
End Property

Private Sub initGrid()
On Error GoTo ErrHandle

Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Call Grid_Init_Default(grdEX, False, True, True)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 4, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อเครื่องจักรกล", 4, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สมรรถนะ", 5, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยี่ห้อ", 3, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขทะเบียน", 4, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องยนต์", 3, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขคัชซีส์", 5, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องยนต์ปัจจุบัน", 5, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เครื่องจักรกลต้นสังกัด", 6, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เครื่องจักรกลผู้เช่า", 6, jgexAlignLeft)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "DOH_ID", 0, jgexAlignLeft, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "EQ_NUM", 0, jgexAlignLeft, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "MODEL_NAME", 0, jgexAlignLeft, , , False)

m_TotalWidth = 18
   
Call CrateGrid(grdEX, m_GXColumns, m_TotalWidth)

Set mCGridEx = New CGridEX
Set mCArray = New CGrdArray
Call mCArray.init(CONST_COL_COUNT)
Call mCGridEx.InitObject(grdEX, mCArray, , False)

mCGridEx.AutoSortColumn = False
mCGridEx.NotColumnResize = True

  

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

ValidateData = False

'   If mskOrgCode.Text = gConstOrgAddressFormat And _
'      Trim$(txtYear.Text) = "" And Trim$(txtmakeCode.Text) = "" And Trim(txtLicense_Num.Text) = "" And _
'      Trim(txtTypeCode.Text) = "" And Trim(txtCap_Code.Text) = "" And Trim(txtRunning.Text) = "" Then
'         Call GetResMsg(0, GetMsg(Require_Condition), , vbExclamation, MSG_TITLE_EXCLAMATION)
'         mLock.UnlockUI
'         mskOrgCode.SetFocus
'         GoTo BEFORE_EXIT
'   End If

   If mskOrgCode.Text <> gConstOrgAddressFormat Then
      If Not Validate_Org_Code Then
         GoTo BEFORE_EXIT
      End If
      If Not GetOrgCode(mskOrgCode.Text) Then
         mLock.UnlockUI
         If mskOrgCode.Enabled Then mskOrgCode.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not mblnFromSrhPage Then
      If Not Validate_EQ_Type_Code Then GoTo BEFORE_EXIT
      If Not Check_Type_machine(Trim$(txtTypeCode.Text), "รหัสเครื่องจักรกล") Then
         mLock.UnlockUI
         If txtTypeCode.Enabled Then txtTypeCode.SetFocus
         GoTo BEFORE_EXIT
      End If
      If Not GetEQ_Type_Code(Trim$(txtTypeCode.Text)) Then
         mLock.UnlockUI
         If txtTypeCode.Enabled Then txtTypeCode.SetFocus
         GoTo BEFORE_EXIT
      End If
   Else
      If Len(Trim$(txtTypeCode.Text)) <> 0 Then
         If Not Validate_EQ_Type_Code Then GoTo BEFORE_EXIT
         If Not Check_Type_machine(Trim$(txtTypeCode.Text), "รหัสเครื่องจักรกล") Then
            mLock.UnlockUI
            If txtTypeCode.Enabled Then txtTypeCode.SetFocus
            GoTo BEFORE_EXIT
         End If
         If Not GetEQ_Type_Code(Trim$(txtTypeCode.Text)) Then
            mLock.UnlockUI
            If txtTypeCode.Enabled Then txtTypeCode.SetFocus
            GoTo BEFORE_EXIT
         End If
      End If
   End If

If Trim$(txtCap_Code.Text) <> "" Then
   If Not IsNumeric(txtCap_Code.Text) Then
        Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสสมรรถนะ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
        mLock.UnlockUI
        If txtCap_Code.Enabled Then txtCap_Code.SetFocus
        GoTo BEFORE_EXIT
   End If
   
   If Not GetEQ_Cap_Code(Trim$(txtTypeCode.Text), Trim$(txtCap_Code.Text)) Then
      mLock.UnlockUI
      If txtCap_Code.Enabled Then txtCap_Code.SetFocus
      GoTo BEFORE_EXIT
   End If
   
End If

If Trim$(txtmakeCode.Text) <> "" Then
   If Not Check_Type_MakeCode Then
      mLock.UnlockUI
      If txtmakeCode.Enabled Then txtmakeCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not IsNumeric(txtmakeCode.Text) Then
        Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสยี่ห้อ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
        mLock.UnlockUI
        If txtmakeCode.Enabled Then txtmakeCode.SetFocus
        GoTo BEFORE_EXIT
   End If
   
   If Not GetEQ_Make_Code(Trim$(txtmakeCode.Text)) Then
      mLock.UnlockUI
      If txtmakeCode.Enabled Then txtmakeCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
End If

If Trim$(txtRunning.Text) <> "" Then
   If Not IsNumeric(txtRunning.Text) Then
        Call GetResMsg(0, GetMsg(Invalid_Data, "Running Number"), , vbExclamation, MSG_TITLE_EXCLAMATION)
        mLock.UnlockUI
        If txtRunning.Enabled Then txtRunning.SetFocus
        GoTo BEFORE_EXIT
   End If
End If

If Trim$(txtYear.Text) <> "" Then
   If Not IsNumeric(txtYear.Text) Or Len(txtYear.Text) < 4 Then
        Call GetResMsg(0, GetMsg(Invalid_Data, "ปี ค.ศ.", " [YYYY]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
        mLock.UnlockUI
        txtYear.SetFocus
        GoTo BEFORE_EXIT
   End If
End If

ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   cmdChoose.Enabled = False
   Call ClearField
   mCArray.Clear
   mCGridEx.DataClear
   mCGridEx.Rebind
   mLock.UnlockUI
   If mskOrgCode.Enabled Then mskOrgCode.SetFocus
   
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

Private Sub cmdChoose_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If mCArray.ItemCount > 0 Then
      If Not FillData Then GoTo BEFORE_EXIT
      mblnCmdOK = True
      Me.Hide
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Screen.MousePointer = mMP
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdChoose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdId_Org_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim strOrgCode As String
   Dim frm As frmEMSS815
   Set frm = New frmEMSS815
   
   frm.gAMPHUR_LEVEL = "N" 'ไม่แสดงหมวด
   frm.gSCREEN_ID = "frmEMSS815"
   frm.gTITLE_NAME = "ค้นหาหน่วยงาน"
   frm.gService_Type = gUser.Org_Level
   frm.show vbModal
   If Not frm.SelectCancel Then
      mOrgId = frm.gOrg_ID
      mskOrgCode.Text = frm.gOrg_Code & "-" & frm.gORG_SUBCODE
      txtDescOrgCode.Text = frm.gOrg_Name
      'mOrgCode = FRM.gORG_CODE
      'mOrgSubCode = FRM.gORG_SUBCODE
      'mOrgName = FRM.gORG_NAME
   End If
   Unload frm
   
   mLock.UnlockUI
   If mskOrgCode.Enabled Then mskOrgCode.SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdId_Org_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdEX_DblClick()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
mLock.UnlockUI
Call cmdChoose_Click

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Screen.MousePointer = mMP
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdEX_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdEX_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

If KeyCode = vbKeyReturn Then
   KeyCode = 0
   mLock.UnlockUI
   Call cmdChoose_Click
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdEX_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Function FillData() As Boolean
On Error GoTo ErrHandle

FillData = False

   s_DOH_NO = mCArray.data(grdEX.RowIndex(grdEX.row), CONST_DOH_NO)
   If Len(Replace(s_DOH_NO, "-", "")) = gBudgetEquipType.Gov_DOH_NO_Lenght Then
      gCurrBudgetEquipType = gBudgetEquipType.Gov_Code
   Else
      gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code
   End If
   s_EQ_TYPE_NAME = mCArray.data(grdEX.RowIndex(grdEX.row), CONST_EQ_TYPE_NAME)
   s_EQ_CAP_NAME = mCArray.data(grdEX.RowIndex(grdEX.row), CONST_EQ_CAP_NAME)
   s_EQ_MAKE_NAME = mCArray.data(grdEX.RowIndex(grdEX.row), CONST_EQ_MAKE_NAME)
   s_LICENSE_NUM = mCArray.data(grdEX.RowIndex(grdEX.row), CONST_LICENSE_NUM)
   s_ENGINE_NUM = mCArray.data(grdEX.RowIndex(grdEX.row), CONST_ENGINE_NUM)
   s_CHASSIS_NUM = mCArray.data(grdEX.RowIndex(grdEX.row), CONST_CHASSIS_NUM)
   s_ENGINE_CUR_NUM = mCArray.data(grdEX.RowIndex(grdEX.row), CONST_ENGINE_CUR_NUM)
   s_DOH_ID = mCArray.data(grdEX.RowIndex(grdEX.row), CONST_DOH_ID)
   s_EQ_NUM = mCArray.data(grdEX.RowIndex(grdEX.row), CONST_EQ_NUM)
   mModelName = mCArray.data(grdEX.RowIndex(grdEX.row), CONST_EQ_MODEL_NAME)



FillData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillData")
   err.Raise gErrhandler.LastErrNo, "FillData", gErrhandler.LastErrMsg
End Function


Private Sub cmdEnd_Click()
On Error GoTo ErrHandle

   Screen.MousePointer = mMP
   Me.Hide
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEnd_Click")
   err.Raise gErrhandler.LastErrNo, "cmdEnd_Click", gErrhandler.LastErrMsg
End Sub

Private Function Validate_EQ_Type_Code() As Boolean
On Error GoTo ErrHandle
Validate_EQ_Type_Code = False

'If Trim$(mskOrgCode.Text) = gConstOrgAddressFormat Then
'   Call GetResMsg(0, GetMsg(Missing_Data, "รหัสหน่วยงาน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'   mLock.UnlockUI
'   If mskOrgCode.enabled Then mskOrgCode.SetFocus
'   GoTo BEFORE_EXIT
If Trim$(txtTypeCode.Text) = "" Then
   Call GetResMsg(0, GetMsg(Missing_Data, "รหัสเครื่องจักรกลก่อน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   If txtTypeCode.Enabled Then txtTypeCode.SetFocus
   GoTo BEFORE_EXIT
Else
   If Not IsNumeric(txtTypeCode.Text) Then
        Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสเครื่องจักรกล"), , vbExclamation, MSG_TITLE_EXCLAMATION)
        mLock.UnlockUI
        If txtTypeCode.Enabled Then txtTypeCode.SetFocus
        GoTo BEFORE_EXIT
   End If
End If

Validate_EQ_Type_Code = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_EQ_Type_Code")
   err.Raise gErrhandler.LastErrNo, "Validate_EQ_Type_Code", gErrhandler.LastErrMsg
End Function

Private Function Validate_Org_Code() As Boolean
On Error GoTo ErrHandle

   Dim strOrg As String

   Validate_Org_Code = False
   
   If Not mskOrgCode.Text = gConstOrgAddressFormat Then
'      MsgBox GetMsg(Missing_Data, "รหัสหน่วยงาน"), vbExclamation, MSG_TITLE_EXCLAMATION
'      mLock.UnlockUI
'      If mskOrgCode.enabled Then mskOrgCode.SetFocus
'      GoTo BEFORE_EXIT
'   Else
      strOrg = ReplaceMask(mskOrgCode.Text)
      If Len(strOrg) <> 3 And Len(strOrg) <> 5 Then
         MsgBox GetMsg(Invalid_Data, "หน่วยงาน"), vbExclamation, MSG_TITLE_EXCLAMATION
         If mskOrgCode.Enabled Then
            mskOrgCode.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   
   
   Validate_Org_Code = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Org_Code")
   err.Raise gErrhandler.LastErrNo, "Validate_Org_Code", gErrhandler.LastErrMsg
End Function

Private Sub cmdId_Cap_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim frm As frmEMSS814 'ค้นรหัสสมรรถนะ

If Not Validate_EQ_Type_Code Then GoTo BEFORE_EXIT
If Not GetEQ_Type_Code(Trim$(txtTypeCode.Text)) Then
   mLock.UnlockUI
   If txtTypeCode.Enabled Then txtTypeCode.SetFocus
   GoTo BEFORE_EXIT
End If

Set frm = New frmEMSS814
frm.gSCREEN_ID = "EMSS814"
frm.gTITLE_NAME = "ค้นหารหัสสมรรถนะ"
frm.gCase = gConstCaseCAP_MACHINE
frm.gInputEQ_TYPE = Trim$(txtTypeCode.Text)
Load frm
If frm.gLoadForm Then
   frm.show vbModal
   If frm.gConfirm Then
      txtCap_Code.Text = frm.gEQ_CAP_CODE
      txtDesc_Cap_Code.Text = frm.gEQ_CAP_NAME
   End If
End If
Unload frm
mLock.UnlockUI
If txtCap_Code.Enabled Then txtCap_Code.SetFocus

   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdId_Cap_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdId_Eng_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim frm As frmEMSS814 'ค้นรหัสประเภท
Set frm = New frmEMSS814
frm.gCase = gConstCaseTYPE_MACHINE
frm.gSCREEN_ID = "EMSS814"
frm.gTITLE_NAME = "ค้นหารหัสเครื่องจักรกล"
Load frm
If frm.gLoadForm Then
   frm.show vbModal
   If frm.gConfirm Then
      txtTypeCode.Text = frm.gEQ_TYPE_CODE
      txtDescTypeCode.Text = frm.gEQ_TYPE_NAME
   End If
End If
Unload frm
mLock.UnlockUI
If txtTypeCode.Enabled Then txtTypeCode.SetFocus
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdId_Eng_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdId_Make_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim frm As frmEMSS850

Set frm = New frmEMSS850
frm.gSCREEN_ID = "EMSS850"
frm.gTITLE_NAME = "ค้นหารหัสยี่ห้อ"
Load frm
frm.show vbModal
If Not frm.SelectCancel Then
   txtmakeCode.Text = frm.gBrandId
   txtDesc_Make_code.Text = frm.gBrandName
End If
Unload frm
mLock.UnlockUI
If txtmakeCode.Enabled Then txtmakeCode.SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdId_Make_Click")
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
Dim errcode As Long
      
If Not ValidateData Then GoTo BEFORE_EXIT
If mCase = gConstCaseE5 Then ' มาจาก หน้าซ่อมใหญ่
   If Not LoadData_CaseE5(errcode) Then GoTo BEFORE_EXIT
Else
   If Not LoadData_JN1(errcode) Then GoTo BEFORE_EXIT
End If

If grdEX.Enabled Then
   mLock.UnlockUI
   If grdEX.ItemCount > 0 Then
      grdEX.SetFocus
      grdEX.row = 1
      cmdChoose.Enabled = True
   Else
      cmdChoose.Enabled = False
      'If Trim$(txtTypeCode.Text) <> "" Then
      '   If txtTypeCode.Enabled Then txtTypeCode.SetFocus
      'End If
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

Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Me.Caption = TITLE_NAME & space(1) & "[" & SCREEN_ID & "]"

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

Private Sub Form_Load()
On Error GoTo ErrHandle

   mMP = Screen.MousePointer
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call InitForm_Style(Me, True, True, False)
   Call SET_UI
   Call initGrid
   
   If gUser.Org_Center <> gOrgCenter.Org_Center_Y_Code And Not mblnFromSrhPage Then
      mskOrgCode.Enabled = False
      cmdId_Org.Enabled = False
      mProtectOrg = True
      
      If mUnlockOrg Then
         mskOrgCode.Enabled = True
         cmdId_Org.Enabled = True
      End If
   Else
       mskOrgCode.Enabled = True
      cmdId_Org.Enabled = True
      
      If mLockOrg Then
         mskOrgCode.Enabled = False
         cmdId_Org.Enabled = False
         mProtectOrg = True
      End If
   End If
   

   
   cmdChoose.Enabled = False
   
   If mblnFromSrhPage = False Then
      lblOrg.ForeColor = &HFF0000
      lblType.ForeColor = &HFF0000
   ElseIf mblnFromSrhPage = True Then
      lblOrg.ForeColor = &H0&
      lblType.ForeColor = &H0&
   End If
   
   
   
   If mOwnerOrg Then
      optOwn.value = True
   Else
      optRent.value = True
   End If
   
   mblnCmdOK = False
   mskOrgCode.Mask = gConstOrgAddressMask

   mskOrgCode.Text = Format_OrgAddress(gUser.ORG_FULLCODE)
   txtDescOrgCode.Text = gUser.ORG_NAME
   mOrgId = gUser.ORG_ID
   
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

Private Sub SET_UI()
On Error GoTo ErrHandle

Call CenterForm(Me)
If mCase = gConstCaseE5 Then ' มาจาก หน้าซ่อมใหญ่
   optOwn.Visible = False
   optRent.Visible = False
   
   lblOrg.ForeColor = &HFF0000
   lblType.ForeColor = &HFF0000
Else
   lblOrg.ForeColor = &H0&
   lblType.ForeColor = &H0&
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SET_UI")
   err.Raise gErrhandler.LastErrNo, "SET_UI", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control
            
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      End If
   Next
   
   If Not mProtectOrg Then
      mskOrgCode.Text = gConstOrgAddressFormat
      mOrgId = ""
   Else
      mskOrgCode.Text = gUser.Org_Code & "-" & gUser.Org_SubCode
      txtDescOrgCode.Text = gUser.ORG_NAME
      mOrgId = gUser.ORG_ID
   End If

Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

If Not mLock Is Nothing Then Set mLock = Nothing
Screen.MousePointer = mMP
If Not mCArray Is Nothing Then Set mCArray = Nothing
If Not mCGridEx Is Nothing Then Set mCGridEx = Nothing
Set frmEMSS_301 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

Private Function LoadData_JN1(ByRef errcode As Long) As Boolean
On Error GoTo ErrHandle

Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim pData() As String
Dim i As Long
Dim sSERVICE_OPTION As String
Dim sEQ_TYPE_CODE As String
Dim sEQ_MAKE_CODE As String
Dim sEQ_CAP_CODE As String
Dim sEQ_NUM As String
Dim sEQ_YY As String
Dim sLICENSE_NUM As String
Dim sLIKE_LICENSE_NUM As String
Dim mServiceName As String
Dim sMaxRow As String
Dim blnFlagOverLimitRows As Boolean

Dim sSrh_Option As String

LoadData_JN1 = False
mCArray.Clear
mCGridEx.DataClear

sEQ_YY = Trim$(txtYear.Text)

mServiceName = "E3_SrhEquip"

sSrh_Option = "Y"

If optOwn Then
   sSERVICE_OPTION = CONST_SERVICE_OPTION_OWNER_ORG_ID
Else
   sSERVICE_OPTION = CONST_SERVICE_OPTION_RENT_ORG_ID
End If
sEQ_TYPE_CODE = Trim$(txtTypeCode.Text)
sEQ_MAKE_CODE = Trim$(txtmakeCode.Text)
sEQ_CAP_CODE = Trim$(txtCap_Code.Text)
sEQ_NUM = Trim$(txtRunning.Text)
sLICENSE_NUM = ReplaceStarWithPercent(txtLicense_Num.Text, sLIKE_LICENSE_NUM)

pSASD = gSASc.SASDAlloc
If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_ID", mOrgId) Then GoTo BEFORE_EXIT
'If Not SASDAddVar(gSASc, pSASD, "ORG_CODE_SCODE", "53000") Then GoTo BEFORE_EXIT
If Len(mCurrBudgetEquipType) = 0 Then
   mCurrBudgetEquipType = gCurrBudgetEquipType
End If
If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", mCurrBudgetEquipType) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", sSERVICE_OPTION) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "SRH_OPTION", sSrh_Option) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE", sEQ_TYPE_CODE) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "LIKE_LICENSE_NUM", sLIKE_LICENSE_NUM) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "EQ_MAKE_CODE", sEQ_MAKE_CODE) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "EQ_CAP_CODE", sEQ_CAP_CODE) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "EQ_NUM", sEQ_NUM) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "EQ_YY", sEQ_YY) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "LICENSE_NUM", sLICENSE_NUM) Then GoTo BEFORE_EXIT

If Trim$(mSearchEqStatus) <> "" Then
   If Not SASDAddVar(gSASc, pSASD, "SRH_EQ_STATUS", mSearchEqStatus) Then GoTo BEFORE_EXIT
End If

If Not CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT

If Not SASDShow_Return_Get(gSASc, rcode) Then
   GoTo BEFORE_EXIT
End If

ReDim pData(CONST_COL_COUNT) As String

RowCount = val(SASDGetValue(gSASc, rcode, "RECORD_COUNT"))
For i = 0 To RowCount - 1

   pData(CONST_DOH_NO) = SASDGetValue_Array(gSASc, rcode, "DOH_NO", i)
   If Len(pData(CONST_DOH_NO)) = gBudgetEquipType.NonGov_DOH_NO_Lenght Then
      gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code
   Else
      gCurrBudgetEquipType = gBudgetEquipType.Gov_Code
   End If
   pData(CONST_DOH_NO) = Format_Machine(pData(CONST_DOH_NO), True)
   pData(CONST_EQ_TYPE_NAME) = SASDGetValue_Array(gSASc, rcode, "EQ_TYPE_NAME", i)
   pData(CONST_EQ_CAP_NAME) = SASDGetValue_Array(gSASc, rcode, "EQ_CAP_NAME", i)
   pData(CONST_EQ_MAKE_NAME) = SASDGetValue_Array(gSASc, rcode, "EQ_MAKE_NAME", i)
   pData(CONST_LICENSE_NUM) = SASDGetValue_Array(gSASc, rcode, "LICENSE_NUM", i)
   pData(CONST_ENGINE_NUM) = SASDGetValue_Array(gSASc, rcode, "ENGINE_NUM", i)
   pData(CONST_CHASSIS_NUM) = SASDGetValue_Array(gSASc, rcode, "CHASSIS_NUM", i)
   pData(CONST_ENGINE_CUR_NUM) = SASDGetValue_Array(gSASc, rcode, "ENGINE_CUR_NUM", i)
   pData(CONST_EQ_NUM) = SASDGetValue_Array(gSASc, rcode, "EQ_NUM", i)
   pData(CONST_OWNER_FULLNAME) = SASDGetValue_Array(gSASc, rcode, "OWNER_FULLNAME", i)
   pData(CONST_RENT_FULLNAME) = SASDGetValue_Array(gSASc, rcode, "RENT_FULLNAME", i)
   
   
   pData(CONST_DOH_ID) = SASDGetValue_Array(gSASc, rcode, "DOH_ID", i)
   pData(CONST_EQ_MODEL_NAME) = SASDGetValue_Array(gSASc, rcode, "EQ_MODEL_NAME", i)
   
   mCArray.Add pData
Next

mCGridEx.Rebind

If blnFlagOverLimitRows Then
   Call GetResMsg(0, GetMsg(Over_Limit_Data_Return, "[" & RowCount & " Record]"), , vbInformation, MSG_TITLE_INFORMATION)
End If

LoadData_JN1 = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData_JN1")
   err.Raise gErrhandler.LastErrNo, "LoadData_JN1", gErrhandler.LastErrMsg
End Function

Private Function LoadData_CaseE5(ByRef errcode As Long) As Boolean
On Error GoTo ErrHandle

Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim pData() As String
Dim i As Long
Dim sSERVICE_OPTION As String
Dim sEQ_TYPE_CODE As String
Dim sEQ_MAKE_CODE As String
Dim sEQ_CAP_CODE As String
Dim sEQ_NUM As String
Dim sEQ_YY As String
Dim sLICENSE_NUM As String
Dim sLIKE_LICENSE_NUM As String
Dim out_DOH_ID As String, out_doh_no As String
Dim out_EQ_TYPE_NAME As String, out_EQ_CAP_NAME As String
Dim out_EQ_MAKE_NAME As String, out_EQ_MODEL_NAME As String
Dim out_EQ_NUM As String, out_LICENSE_NUM As String
Dim out_ENGINE_NUM As String, out_CHASSIS_NUM As String
Dim out_ENGINE_CUR_NUM As String
Dim out_OWNER_ORG_ID As String, out_OWNER_CODE_SUBCODE As String
Dim out_OWNER_NAME As String, out_RENT_ORG_ID As String
Dim out_RENT_CODE_SUBCODE As String, out_RENT_NAME As String

Dim lng_DOH_ID As Long, lng_doh_no As Long
Dim lng_EQ_TYPE_NAME As Long, lng_EQ_CAP_NAME As Long
Dim lng_EQ_MAKE_NAME As Long, lng_EQ_MODEL_NAME As Long
Dim lng_EQ_NUM As Long, lng_LICENSE_NUM As Long
Dim lng_ENGINE_NUM As Long, lng_CHASSIS_NUM As Long
Dim lng_ENGINE_CUR_NUM As Long

Dim lng_OWNER_ORG_ID As Long, lng_OWNER_CODE_SUBCODE As Long
Dim lng_OWNER_NAME As Long, lng_RENT_ORG_ID As Long
Dim lng_RENT_CODE_SUBCODE As Long, lng_RENT_NAME As Long

Dim mServiceName As String
Dim sMaxRow As String
Dim blnFlagOverLimitRows As Boolean
Dim blnEOF As Boolean

Dim sSrh_Option As String

LoadData_CaseE5 = False
mCArray.Clear
mCGridEx.DataClear

sSrh_Option = "" ' Not From Search Page

sEQ_YY = Trim$(txtYear.Text)

mServiceName = "E5_SrhEquip"
sSERVICE_OPTION = "1"
sEQ_TYPE_CODE = Trim$(txtTypeCode.Text)
sEQ_MAKE_CODE = Trim$(txtmakeCode.Text)
sEQ_CAP_CODE = Trim$(txtCap_Code.Text)
sEQ_NUM = Trim$(txtRunning.Text)
sLICENSE_NUM = ReplaceStarWithPercent(txtLicense_Num.Text, sLIKE_LICENSE_NUM)

pSASD = gSASc.SASDAlloc
If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If gUser.Org_Center <> gOrgCenter.Org_Center_Y_Code Then
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", mOrgId) Then GoTo BEFORE_EXIT
ElseIf mOrgId <> gUser.ORG_ID Then
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", mOrgId) Then GoTo BEFORE_EXIT
End If
If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", sSERVICE_OPTION) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "SRH_OPTION", sSrh_Option) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE", sEQ_TYPE_CODE) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "LIKE_LICENSE_NUM", sLIKE_LICENSE_NUM) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "EQ_MAKE_CODE", sEQ_MAKE_CODE) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "EQ_CAP_CODE", sEQ_CAP_CODE) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "EQ_NUM", sEQ_NUM) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "EQ_YY", sEQ_YY) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "LICENSE_NUM", sLICENSE_NUM) Then GoTo BEFORE_EXIT

If Not CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

sData = gSASc.SASDGetValue(rcode, "RET_CODE")

'If val(sData) >= RET_INVALID_NOT_NULL Then
'   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
'   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
'   GoTo BEFORE_EXIT
'End If

If Not SASDShow_Return_Get(gSASc, rcode) Then
   GoTo BEFORE_EXIT
End If

ReDim pData(CONST_COL_COUNT) As String
lng_DOH_ID = 1: lng_doh_no = 1
lng_EQ_TYPE_NAME = 1: lng_EQ_CAP_NAME = 1
lng_EQ_MAKE_NAME = 1: lng_EQ_MODEL_NAME = 1
lng_EQ_NUM = 1: lng_LICENSE_NUM = 1
lng_ENGINE_NUM = 1: lng_CHASSIS_NUM = 1
lng_ENGINE_CUR_NUM = 1: lng_OWNER_ORG_ID = 1
lng_OWNER_CODE_SUBCODE = 1: lng_OWNER_NAME = 1
lng_RENT_ORG_ID = 1: lng_RENT_CODE_SUBCODE = 1
lng_RENT_NAME = 1

out_DOH_ID = SASDGetValue(gSASc, rcode, "DOH_ID")
out_doh_no = SASDGetValue(gSASc, rcode, "DOH_NO")
out_EQ_TYPE_NAME = SASDGetValue(gSASc, rcode, "EQ_TYPE_NAME")
out_EQ_CAP_NAME = SASDGetValue(gSASc, rcode, "EQ_CAP_NAME")
out_EQ_MAKE_NAME = SASDGetValue(gSASc, rcode, "EQ_MAKE_NAME")
out_EQ_MODEL_NAME = SASDGetValue(gSASc, rcode, "EQ_MODEL_NAME")
out_EQ_NUM = SASDGetValue(gSASc, rcode, "EQ_NUM")
out_LICENSE_NUM = SASDGetValue(gSASc, rcode, "LICENSE_NUM")
out_ENGINE_NUM = SASDGetValue(gSASc, rcode, "ENGINE_NUM")
out_CHASSIS_NUM = SASDGetValue(gSASc, rcode, "CHASSIS_NUM")
out_ENGINE_CUR_NUM = SASDGetValue(gSASc, rcode, "ENGINE_CUR_NUM")

out_OWNER_ORG_ID = SASDGetValue(gSASc, rcode, "OWNER_ORG_ID")
out_OWNER_NAME = SASDGetValue(gSASc, rcode, "OWNER_NAME")
out_RENT_ORG_ID = SASDGetValue(gSASc, rcode, "RENT_ORG_ID")
out_RENT_NAME = SASDGetValue(gSASc, rcode, "RENT_NAME")

RowCount = val(SASDGetValue(gSASc, rcode, ROW_COUNT))
For i = 0 To RowCount - 1

   pData(CONST_DOH_NO) = GetParam(out_doh_no, lng_doh_no, blnEOF)
   pData(CONST_DOH_NO) = Format_Machine(pData(CONST_DOH_NO), True)
   pData(CONST_EQ_TYPE_NAME) = GetParam(out_EQ_TYPE_NAME, lng_EQ_TYPE_NAME, blnEOF)
   pData(CONST_EQ_CAP_NAME) = GetParam(out_EQ_CAP_NAME, lng_EQ_CAP_NAME, blnEOF)
   pData(CONST_EQ_MAKE_NAME) = GetParam(out_EQ_MAKE_NAME, lng_EQ_MAKE_NAME, blnEOF)
   pData(CONST_LICENSE_NUM) = GetParam(out_LICENSE_NUM, lng_LICENSE_NUM, blnEOF)
   pData(CONST_ENGINE_NUM) = GetParam(out_ENGINE_NUM, lng_ENGINE_NUM, blnEOF)
   pData(CONST_CHASSIS_NUM) = GetParam(out_CHASSIS_NUM, lng_CHASSIS_NUM, blnEOF)
   pData(CONST_ENGINE_CUR_NUM) = GetParam(out_ENGINE_CUR_NUM, lng_ENGINE_CUR_NUM, blnEOF)
   pData(CONST_EQ_NUM) = GetParam(out_EQ_NUM, lng_EQ_NUM, blnEOF)
   pData(CONST_DOH_ID) = GetParam(out_DOH_ID, lng_DOH_ID, blnEOF)
   pData(CONST_EQ_MODEL_NAME) = GetParam(out_EQ_MODEL_NAME, lng_EQ_MODEL_NAME, blnEOF)
   pData(CONST_OWNER_FULLNAME) = GetParam(out_OWNER_NAME, lng_OWNER_NAME, blnEOF)
   pData(CONST_RENT_FULLNAME) = GetParam(out_RENT_NAME, lng_RENT_NAME, blnEOF)

   
   mCArray.Add pData
Next

mCGridEx.Rebind

LoadData_CaseE5 = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData_CaseE5")
   err.Raise gErrhandler.LastErrNo, "LoadData_CaseE5", gErrhandler.LastErrMsg
End Function


Private Sub mskOrgCode_Change()
On Error GoTo ErrHandle

   Call Clear_Grid
   txtDescOrgCode.Text = ""
   txtCap_Code.Text = ""
   txtDesc_Cap_Code.Text = ""
   
   If (mskOrgCode.Text = gConstOrgAddressFormat) Then
      optOwn.Enabled = False
      optRent.Enabled = False
      
      mOrgId = ""
   Else
      optOwn.Enabled = True
      optRent.Enabled = True
      
      optRent.value = True
   End If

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

Private Sub mskOrgCode_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode = vbKeyReturn Then
      If Not Validate_Org_Code Then GoTo BEFORE_EXIT
      If Not GetOrgCode(mskOrgCode.Text) Then
         GoTo BEFORE_EXIT
      End If
      mLock.UnlockUI
      If mskOrgCode.Enabled Then Call SetHighLightMaskEdBox(mskOrgCode)
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optOwn_Click()
On Error GoTo ErrHandle

   Call Clear_Grid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optOwn_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optRent_Click()
On Error GoTo ErrHandle

   Call Clear_Grid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optRent_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtCap_Code_Change()
On Error GoTo ErrHandle

Call Clear_Grid
txtDesc_Cap_Code.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCap_Code_Change")
   err.Raise gErrhandler.LastErrNo, "txtCap_Code_Change", gErrhandler.LastErrMsg
End Sub

Private Sub txtCap_Code_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtCap_Code)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCap_Code_GotFocus")
   err.Raise gErrhandler.LastErrNo, "txtCap_Code_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtCap_Code_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

If KeyCode = vbKeyReturn Then
   If Trim$(txtCap_Code.Text) <> "" Then
      If Not Validate_EQ_Type_Code Then GoTo BEFORE_EXIT
      If Not GetEQ_Type_Code(Trim$(txtTypeCode.Text)) Then
         mLock.UnlockUI
         If txtTypeCode.Enabled Then txtTypeCode.SetFocus
         GoTo BEFORE_EXIT
      End If
      If Not GetEQ_Cap_Code(Trim$(txtTypeCode.Text), Trim$(txtCap_Code.Text)) Then GoTo BEFORE_EXIT
      mLock.UnlockUI
      If txtTypeCode.Enabled Then Call SetHighLightTextBox(txtCap_Code)
   End If
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtCap_Code_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtLicense_Num_Change()
On Error GoTo ErrHandle

Call Clear_Grid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtLicense_Num_Change")
   err.Raise gErrhandler.LastErrNo, "txtLicense_Num_Change", gErrhandler.LastErrMsg
End Sub

Private Sub txtLicense_Num_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtLicense_Num)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtLicense_Num_GotFocus")
   err.Raise gErrhandler.LastErrNo, "txtLicense_Num_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub Clear_Grid()
On Error GoTo ErrHandle

   If mCArray Is Nothing Then
      GoTo BEFORE_EXIT
   End If
   If mCGridEx Is Nothing Then
      GoTo BEFORE_EXIT
   End If
   If mCArray.ItemCount = 0 Then
      GoTo BEFORE_EXIT
   End If

   mCArray.Clear
   mCGridEx.Rebind
   cmdChoose.Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Clear_Grid")
   err.Raise gErrhandler.LastErrNo, "Clear_Grid", gErrhandler.LastErrMsg
End Sub

Private Sub txtmakeCode_Change()
On Error GoTo ErrHandle

   Call Clear_Grid
   txtDesc_Make_code.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtmakeCode_Change")
   err.Raise gErrhandler.LastErrNo, "txtmakeCode_Change", gErrhandler.LastErrMsg
End Sub

Private Sub txtmakeCode_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtmakeCode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtmakeCode_GotFocus")
   err.Raise gErrhandler.LastErrNo, "txtmakeCode_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtmakeCode_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

If KeyCode = vbKeyReturn Then
   If Trim$(txtmakeCode.Text) <> "" Then
      If Not Check_Type_MakeCode Then GoTo BEFORE_EXIT
      If Not GetEQ_Make_Code(Trim$(txtmakeCode.Text)) Then GoTo BEFORE_EXIT
   End If
   mLock.UnlockUI
   If txtmakeCode.Enabled Then Call SetHighLightTextBox(txtmakeCode)
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtmakeCode_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRunning_Change()
On Error GoTo ErrHandle

Call Clear_Grid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRunning_Change")
   err.Raise gErrhandler.LastErrNo, "txtRunning_Change", gErrhandler.LastErrMsg
End Sub

Private Sub txtRunning_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtRunning)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRunning_GotFocus")
   err.Raise gErrhandler.LastErrNo, "txtRunning_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtTypeCode_Change()
On Error GoTo ErrHandle

Call Clear_Grid
txtDescTypeCode.Text = ""
txtCap_Code.Text = ""
txtDesc_Cap_Code.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtTypeCode_Change")
   err.Raise gErrhandler.LastErrNo, "txtTypeCode_Change", gErrhandler.LastErrMsg
End Sub

Private Sub txtTypeCode_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtTypeCode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtTypeCode_GotFocus")
   err.Raise gErrhandler.LastErrNo, "txtTypeCode_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Function Check_Type_machine(ByVal pType As String, ByVal pCaption As String) As Boolean
On Error GoTo ErrHandle
Check_Type_machine = False
If Len(pType) <> 2 Then
   Call GetResMsg(0, GetMsg(Invalid_Data, pCaption, "[ตัวเลข 2 หลัก]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
End If
Check_Type_machine = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Check_Type_machine")
   err.Raise gErrhandler.LastErrNo, "Check_Type_machine", gErrhandler.LastErrMsg
End Function

Private Function Check_Type_MakeCode() As Boolean
On Error GoTo ErrHandle

   Check_Type_MakeCode = False
   
   If Len(txtmakeCode.Text) <> 3 Then
      MsgBox GetMsg(Invalid_Data, "รหัสยี่ห้อ [ตัวเลข 3 หลัก]"), vbExclamation, MSG_TITLE_EXCLAMATION
      GoTo BEFORE_EXIT
   End If
   
   Check_Type_MakeCode = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Check_Type_MakeCode")
   err.Raise gErrhandler.LastErrNo, "Check_Type_MakeCode", gErrhandler.LastErrMsg
End Function

Private Sub txtTypeCode_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

If KeyCode = vbKeyReturn Then
   If Trim$(txtTypeCode.Text) <> "" Then
      If Not Check_Type_machine(Trim$(txtTypeCode.Text), "รหัสเครื่องจักรกล") Then GoTo BEFORE_EXIT
      If Not GetEQ_Type_Code(Trim$(txtTypeCode.Text)) Then GoTo BEFORE_EXIT
   End If
   mLock.UnlockUI
   If txtTypeCode.Enabled Then Call SetHighLightTextBox(txtTypeCode)
End If


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtTypeCode_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_Change()
On Error GoTo ErrHandle

Call Clear_Grid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_Change")
   err.Raise gErrhandler.LastErrNo, "txtYear_Change", gErrhandler.LastErrMsg
End Sub

Private Sub txtYear_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtYear)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_GotFocus")
   err.Raise gErrhandler.LastErrNo, "txtYear_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Function GetEQ_Cap_Code(ByVal sEQ_Type As String, ByVal sEQ_Cap As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pData(1) As String
Dim mServiceName As String
GetEQ_Cap_Code = False

pSASD = gSASc.SASDAlloc
If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE", sEQ_Type) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "EQ_CAP_CODE", sEQ_Cap) Then GoTo BEFORE_EXIT

mServiceName = "E1_GetEquipCap"
If Not CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

sData = gSASc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DATA_NOT_FOUND Then
   txtDesc_Cap_Code.Text = ""
   Call GetResMsg(0, GetMsg(No_Data_Found, vbNewLine & "รหัสสมรรถนะที่ระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

pData(0) = SASDGetValue(gSASc, rcode, "EQ_CAP_NAME")
txtDesc_Cap_Code.Text = pData(0)

GetEQ_Cap_Code = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetEQ_Cap_Code")
   err.Raise gErrhandler.LastErrNo, "GetEQ_Cap_Code", gErrhandler.LastErrMsg
End Function

Private Function GetEQ_Type_Code(ByVal sEQ_Type As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pData(1) As String
Dim mServiceName As String
GetEQ_Type_Code = False

pSASD = gSASc.SASDAlloc
If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE", sEQ_Type) Then GoTo BEFORE_EXIT

mServiceName = "E1_GetEquipType"
If Not CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

sData = gSASc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DATA_NOT_FOUND Then
   txtDescTypeCode.Text = ""
   Call GetResMsg(0, GetMsg(No_Data_Found, vbNewLine & " รหัสเครื่องจักรกลที่ระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

pData(0) = SASDGetValue(gSASc, rcode, "EQ_TYPE_NAME")
pData(1) = SASDGetValue(gSASc, rcode, "EQ_TYPE_NAME_EN")
txtDescTypeCode.Text = pData(0)

GetEQ_Type_Code = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetEQ_Type_Code")
   err.Raise gErrhandler.LastErrNo, "GetEQ_Type_Code", gErrhandler.LastErrMsg
End Function

Private Function GetEQ_Make_Code(ByVal sEQ_makeCode As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pData(1) As String
Dim mServiceName As String
GetEQ_Make_Code = False

pSASD = gSASc.SASDAlloc
If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "EQ_MAKE_CODE", sEQ_makeCode) Then GoTo BEFORE_EXIT

mServiceName = "E1_GetEquipMake"
If Not CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

sData = gSASc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DATA_NOT_FOUND Then
   txtDesc_Make_code.Text = ""
   Call GetResMsg(0, GetMsg(No_Data_Found, vbNewLine & " รหัสยี่ห้อที่ระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

pData(0) = SASDGetValue(gSASc, rcode, "EQ_MAKE_NAME")
pData(1) = SASDGetValue(gSASc, rcode, "EQ_MAKE_NAME_EN")
txtDesc_Make_code.Text = pData(0)

GetEQ_Make_Code = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetEQ_Make_Code")
   err.Raise gErrhandler.LastErrNo, "GetEQ_Make_Code", gErrhandler.LastErrMsg
End Function

Private Function GetOrgCode(ByVal pOrgCode As String) As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim sData As String
   Dim strData As String
   Dim mServiceName As String
   Dim strOrgCode As String
   Dim strOrgSubCode As String
   Dim str As String

   GetOrgCode = False

   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   str = ReplaceOrg(mskOrgCode.Text)
   strOrgCode = Left$(str, 3)
   If Len(str) = 5 Then
      strOrgSubCode = Right$(str, 2)
   Else
      strOrgSubCode = "00"
      mskOrgCode.Text = strOrgCode & "-" & strOrgSubCode
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "ORG_CODE", strOrgCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_SUBCODE", strOrgSubCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_INT_TYPE", "I") Then GoTo BEFORE_EXIT
   
   mServiceName = "E1_GetOrg"
   If Not CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Get(gSASc, rcode, , , , "หน่วยงาน") Then
      GoTo BEFORE_EXIT
   End If
   
   'sData = gSASc.SASDGetValue(rcode, "RET_CODE")
   'If val(sData) = RET_DATA_NOT_FOUND Then
   '   txtDesc_Cap_Code.Text = ""
   '   Call GetResMsg(0, GetMsg(No_Data_Found, vbNewLine & "รหัสสมรรถนะที่ระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   '   GoTo BEFORE_EXIT
   'ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   '   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
   '   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   '   GoTo BEFORE_EXIT
   'End If
   
   strData = SASDGetValue(gSASc, rcode, "ORG_NAME")
   mOrgId = SASDGetValue(gSASc, rcode, "ORG_ID")
   txtDescOrgCode.Text = strData
   
   GetOrgCode = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GETOrgCode")
   err.Raise gErrhandler.LastErrNo, "GETOrgCode", gErrhandler.LastErrMsg
End Function

Private Function ReplaceOrg(pString As String) As String
On Error GoTo ErrHandle

   ReplaceOrg = Replace(Format_OrgAddress(pString, False), "_", "")

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ReplaceOrg")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Public Property Let OwnerOrg(pBln As Boolean)
   mOwnerOrg = pBln
End Property

Public Property Let LockOrg(pBln As Boolean)
   mLockOrg = pBln
End Property

Public Property Let UnLockOrg(pBln As Boolean)
   mUnlockOrg = pBln
End Property

Public Property Let BudgetEquipType(pStr As String)
   mCurrBudgetEquipType = pStr
End Property
