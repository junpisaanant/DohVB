VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS821 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหา"
   ClientHeight    =   6060
   ClientLeft      =   2400
   ClientTop       =   2130
   ClientWidth     =   8595
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6060
   ScaleWidth      =   8595
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1935
      Left            =   60
      TabIndex        =   11
      Top             =   60
      Width           =   8415
      Begin VB.CommandButton cmdId_Cap 
         Caption         =   "..."
         Height          =   300
         Left            =   2040
         Style           =   1  'Graphical
         TabIndex        =   18
         TabStop         =   0   'False
         Top             =   660
         Width           =   315
      End
      Begin VB.CommandButton cmdId_Make 
         Caption         =   "..."
         Height          =   300
         Left            =   2040
         Style           =   1  'Graphical
         TabIndex        =   17
         TabStop         =   0   'False
         Top             =   1020
         Width           =   315
      End
      Begin VB.CommandButton cmdId_Eng 
         Caption         =   "..."
         Height          =   300
         Left            =   2040
         Style           =   1  'Graphical
         TabIndex        =   16
         TabStop         =   0   'False
         Top             =   300
         Width           =   315
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   6975
         TabIndex        =   6
         Top             =   300
         Width           =   1335
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   6975
         TabIndex        =   7
         Top             =   660
         Width           =   1335
      End
      Begin EMS.SmartTextBox txtTypeCode 
         Height          =   315
         Left            =   1380
         TabIndex        =   0
         Top             =   300
         Width           =   615
         _ExtentX        =   1085
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
         InputStyle      =   1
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
         Left            =   1380
         TabIndex        =   2
         Top             =   1020
         Width           =   615
         _ExtentX        =   1085
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
         InputStyle      =   1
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
         Left            =   1380
         TabIndex        =   1
         Top             =   660
         Width           =   615
         _ExtentX        =   1085
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
         InputStyle      =   1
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
         Left            =   5940
         TabIndex        =   4
         Top             =   300
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
         InputStyle      =   1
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
         Left            =   5940
         TabIndex        =   5
         Top             =   660
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
         InputStyle      =   1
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
         Left            =   1380
         TabIndex        =   3
         Top             =   1380
         Width           =   3255
         _ExtentX        =   5741
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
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
         Left            =   2430
         TabIndex        =   21
         TabStop         =   0   'False
         Top             =   300
         Width           =   2205
         _ExtentX        =   3889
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
         Left            =   2430
         TabIndex        =   22
         TabStop         =   0   'False
         Top             =   1020
         Width           =   2205
         _ExtentX        =   3889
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
         Left            =   2430
         TabIndex        =   23
         TabStop         =   0   'False
         Top             =   660
         Width           =   2205
         _ExtentX        =   3889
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
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ปี ค.ศ."
         Height          =   195
         Left            =   5400
         TabIndex        =   20
         Top             =   660
         Width           =   465
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Running Number"
         Height          =   195
         Left            =   4680
         TabIndex        =   19
         Top             =   300
         Width           =   1200
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเลขทะเบียน"
         Height          =   195
         Left            =   60
         TabIndex        =   15
         Top             =   1380
         Width           =   1245
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสเครื่องจักรกล"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   90
         TabIndex        =   14
         Top             =   315
         Width           =   1200
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสยี่ห้อ"
         Height          =   195
         Left            =   690
         TabIndex        =   13
         Top             =   1020
         Width           =   585
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสสมรรถนะ"
         Height          =   195
         Left            =   330
         TabIndex        =   12
         Top             =   690
         Width           =   960
      End
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   60
      TabIndex        =   9
      Top             =   5595
      Width           =   1230
   End
   Begin VB.CommandButton cmdEnd 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   7290
      TabIndex        =   10
      Top             =   5595
      Width           =   1230
   End
   Begin GridEX20.GridEX grdEx 
      Height          =   3465
      Left            =   60
      TabIndex        =   8
      Top             =   2040
      Width           =   8445
      _ExtentX        =   14896
      _ExtentY        =   6112
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      HideSelection   =   2
      HeaderStyle     =   3
      MethodHoldFields=   -1  'True
      AllowEdit       =   0   'False
      BorderStyle     =   2
      GroupByBoxVisible=   0   'False
      RowHeaders      =   -1  'True
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   7
      Column(1)       =   "frmEMSS821.frx":0000
      Column(2)       =   "frmEMSS821.frx":0180
      Column(3)       =   "frmEMSS821.frx":02D0
      Column(4)       =   "frmEMSS821.frx":03E8
      Column(5)       =   "frmEMSS821.frx":0500
      Column(6)       =   "frmEMSS821.frx":0628
      Column(7)       =   "frmEMSS821.frx":0720
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS821.frx":0830
      FormatStyle(2)  =   "frmEMSS821.frx":098C
      FormatStyle(3)  =   "frmEMSS821.frx":0A3C
      FormatStyle(4)  =   "frmEMSS821.frx":0AF0
      FormatStyle(5)  =   "frmEMSS821.frx":0BC8
      FormatStyle(6)  =   "frmEMSS821.frx":0C80
      ImageCount      =   0
      PrinterProperties=   "frmEMSS821.frx":0D60
   End
End
Attribute VB_Name = "frmEMSS821"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS821"
Private Const SCREEN_ID = "EMSS821"
Private Const TITLE_NAME = "ค้นหาหมายเลขเครื่องจักรกล"

Private Const CONST_COL_COUNT = 11
Private Const CONST_DOH_NO = 0   ' หมายเลขเครื่องจักร
Private Const CONST_EQ_TYPE_NAME = 1 'ชื่อประเภท
Private Const CONST_EQ_CAP_NAME = 2 'สมรรถนะ
Private Const CONST_EQ_MAKE_NAME = 3 'ยี่ห้อ
Private Const CONST_LICENSE_NUM = 4 'หมายเลขทะเบียน
Private Const CONST_ENGINE_NUM = 5 'หมายเลขเครื่องยนต์
Private Const CONST_CHASSIS_NUM = 6  'หมายเลขคัชซีส์(ตัวรถ)
Private Const CONST_ENGINE_CUR_NUM = 7 'หมายเลขเครื่องยนต์ปัจจุบัน
Private Const CONST_ORG_NAME = 8 'หน่วยงาน
Private Const CONST_DOH_ID = 9 'ID ของเครื่องจักรกล
Private Const CONST_EQ_NUM = 10 'Running

Private mCArray As CgrdArray
Private mCGridEx As CGridEX

Private mCase As String
Private mblnCmdOK As Boolean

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
Private Input_Budgetyear As String

Public Property Let gBUDGET_YEAR(pData As String)
   Input_Budgetyear = pData
End Property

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

Public Property Let gCase(pData As String)
   mCase = pData
End Property

Public Property Get gCase() As String
   gCase = mCase
End Property

Public Property Get gConfirm() As Boolean
   gConfirm = mblnCmdOK
End Property

Private Sub InitGrid()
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

If mCase = gConstCaseJN1 Then
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องยนต์", 3, jgexAlignLeft)
ElseIf mCase = gconstCaseQUERY Then
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องยนต์", 0, jgexAlignLeft, , , False)
End If

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขคัชซีส์", 5, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องยนต์ปัจจุบัน", 5, jgexAlignCenter)

If mCase = gConstCaseJN1 Then
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยงานต้นสังกัด", 0, jgexAlignLeft, , , False)
ElseIf mCase = gconstCaseQUERY Then
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยงานต้นสังกัด", 5, jgexAlignLeft)
End If

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "DOH_ID", 0, jgexAlignLeft, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "EQ_NUM", 0, jgexAlignLeft, , , False)

If mCase = gConstCaseJN1 Then
   m_TotalWidth = 18
ElseIf mCase = gconstCaseQUERY Then
   m_TotalWidth = 16
End If
   
Call CrateGrid(grdEX, m_GXColumns, m_TotalWidth)

Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray
Call mCArray.init(CONST_COL_COUNT)
Call mCGridEx.InitObject(grdEX, mCArray, , False)

mCGridEx.AutoSortColumn = False
mCGridEx.NotColumnResize = True

  

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

ValidateData = False

If Trim$(txtYear.Text) = "" And Trim$(txtMakeCode.Text) = "" And Trim(txtLicense_Num.Text) = "" And _
 Trim(txtTypeCode.Text) = "" And Trim(txtCap_Code.Text) = "" And Trim(txtRunning.Text) = "" Then
   Call GetResMsg(0, GetMsg(Require_Condition), , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   txtTypeCode.SetFocus
   GoTo BEFORE_EXIT
End If


If Trim$(txtTypeCode.Text) = "" Then
   Call GetResMsg(0, GetMsg(Missing_Data, "รหัสเครื่องจักรกล"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   If txtTypeCode.enabled Then txtTypeCode.SetFocus
   GoTo BEFORE_EXIT
Else
   If Not IsNumeric(txtTypeCode.Text) Then
        Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสเครื่องจักรกล"), , vbExclamation, MSG_TITLE_EXCLAMATION)
        mLock.UnlockUI
        If txtTypeCode.enabled Then txtTypeCode.SetFocus
        GoTo BEFORE_EXIT
   End If
   
   If Not Check_Type_machine(Trim$(txtTypeCode.Text), "รหัสเครื่องจักรกล") Then
      mLock.UnlockUI
      If txtTypeCode.enabled Then txtTypeCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not GetEQ_Type_Code(Trim$(txtTypeCode.Text)) Then
      mLock.UnlockUI
      If txtTypeCode.enabled Then txtTypeCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
End If

If Trim$(txtCap_Code.Text) <> "" Then
   If Not IsNumeric(txtCap_Code.Text) Then
        Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสสมรรถนะ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
        mLock.UnlockUI
        If txtCap_Code.enabled Then txtCap_Code.SetFocus
        GoTo BEFORE_EXIT
   End If
   
   If Not GetEQ_Cap_Code(Trim$(txtTypeCode.Text), Trim$(txtCap_Code.Text)) Then
      mLock.UnlockUI
      If txtCap_Code.enabled Then txtCap_Code.SetFocus
      GoTo BEFORE_EXIT
   End If
   
End If

If Trim$(txtMakeCode.Text) <> "" Then
   If Not IsNumeric(txtMakeCode.Text) Then
        Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสยี่ห้อ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
        mLock.UnlockUI
        If txtMakeCode.enabled Then txtMakeCode.SetFocus
        GoTo BEFORE_EXIT
   End If
   
   If Not Check_Make_Code(Trim$(txtMakeCode.Text), "รหัสยี่ห้อ") Then
      mLock.UnlockUI
      If txtMakeCode.enabled Then txtMakeCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not GetEQ_Make_Code(Trim$(txtMakeCode.Text)) Then
      mLock.UnlockUI
      If txtMakeCode.enabled Then txtMakeCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
End If


If Trim$(txtRunning.Text) <> "" Then
   If Not IsNumeric(txtRunning.Text) Then
        Call GetResMsg(0, GetMsg(Invalid_Data, "Running Number"), , vbExclamation, MSG_TITLE_EXCLAMATION)
        mLock.UnlockUI
        If txtRunning.enabled Then txtRunning.SetFocus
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
   
   If val(txtYear.Text) > val(gConstYearLimit) Then
   Call GetResMsg(0, GetMsg(Invalid_Data, "ปี ค.ศ.", " [YYYY]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
   End If
   
End If


ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function Check_Make_Code(ByVal pType As String, ByVal pCaption As String) As Boolean
On Error GoTo ErrHandle
Check_Make_Code = False
If Len(pType) <> 3 Then
   Call GetResMsg(0, GetMsg(Invalid_Data, pCaption, "[ตัวเลข 3 หลัก]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
End If
Check_Make_Code = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Check_Make_Code")
   Err.Raise gErrhandler.LastErrNo, "Check_Make_Code", gErrhandler.LastErrMsg
End Function

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearField
   mCArray.Clear
   mCGridEx.DataClear
   mCGridEx.Rebind
   mLock.UnlockUI
   If txtTypeCode.enabled Then txtTypeCode.SetFocus
   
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
      Unload Me
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdChoose_Click")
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

If mCase = gConstCaseJN1 Or mCase = gconstCaseQUERY Then

   s_DOH_NO = mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_DOH_NO)
   s_EQ_TYPE_NAME = mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_EQ_TYPE_NAME)
   s_EQ_CAP_NAME = mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_EQ_CAP_NAME)
   s_EQ_MAKE_NAME = mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_EQ_MAKE_NAME)
   s_LICENSE_NUM = mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_LICENSE_NUM)
   s_ENGINE_NUM = mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_ENGINE_NUM)
   s_CHASSIS_NUM = mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_CHASSIS_NUM)
   s_ENGINE_CUR_NUM = mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_ENGINE_CUR_NUM)
   s_DOH_ID = mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_DOH_ID)
   s_EQ_NUM = mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_EQ_NUM)

End If

FillData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillData")
   Err.Raise gErrhandler.LastErrNo, "FillData", gErrhandler.LastErrMsg
End Function


Private Sub cmdEnd_Click()
On Error GoTo ErrHandle

   Unload Me ' ค้นหาสัญญา
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEnd_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdEnd_Click", gErrhandler.LastErrMsg
End Sub

Private Function Validate_EQ_Type_Code() As Boolean
On Error GoTo ErrHandle
Validate_EQ_Type_Code = False

If Trim$(txtTypeCode.Text) = "" Then
   Call GetResMsg(0, GetMsg(Missing_Data, "รหัสเครื่องจักรกลก่อน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   If txtTypeCode.enabled Then txtTypeCode.SetFocus
   GoTo BEFORE_EXIT
Else
   If Not IsNumeric(txtTypeCode.Text) Then
        Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสเครื่องจักรกล"), , vbExclamation, MSG_TITLE_EXCLAMATION)
        mLock.UnlockUI
        If txtTypeCode.enabled Then txtTypeCode.SetFocus
        GoTo BEFORE_EXIT
   End If
End If

Validate_EQ_Type_Code = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_EQ_Type_Code")
   Err.Raise gErrhandler.LastErrNo, "Validate_EQ_Type_Code", gErrhandler.LastErrMsg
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
   If txtTypeCode.enabled Then txtTypeCode.SetFocus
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
If txtCap_Code.enabled Then txtCap_Code.SetFocus

   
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
If txtTypeCode.enabled Then txtTypeCode.SetFocus
   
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
   txtMakeCode.Text = frm.gBrandId
   txtDesc_Make_code.Text = frm.gBrandName
End If
Unload frm
mLock.UnlockUI
If txtMakeCode.enabled Then txtMakeCode.SetFocus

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
Dim ErrCode As Long
If Not ValidateData Then GoTo BEFORE_EXIT
If mCase = gConstCaseJN1 Then
   If Not LoadData_JN1(ErrCode) Then GoTo BEFORE_EXIT
ElseIf mCase = gconstCaseQUERY Then
   If Not MySearchClick Then GoTo BEFORE_EXIT
End If

If grdEX.enabled Then
   mLock.UnlockUI
   If grdEX.ItemCount > 0 Then
      grdEX.SetFocus
      grdEX.Row = 1
      cmdChoose.enabled = True
   Else
      cmdChoose.enabled = False
      If Trim$(txtTypeCode.Text) <> "" Then
         If txtTypeCode.enabled Then txtTypeCode.SetFocus
      End If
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

Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"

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
Set mLock = New clsLockUI
Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call InitForm_Style(Me, True, True, False)
Call SET_UI
If mCase = gConstCaseJN1 Or mCase = gconstCaseQUERY Then
   Call InitGrid
End If
cmdChoose.enabled = False
mblnCmdOK = False
   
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

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SET_UI")
   Err.Raise gErrhandler.LastErrNo, "SET_UI", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control
            
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      End If
   Next

Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

If Not mLock Is Nothing Then Set mLock = Nothing
If Not mCArray Is Nothing Then Set mCArray = Nothing
If Not mCGridEx Is Nothing Then Set mCGridEx = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

Private Function LoadData_JN1(ByRef ErrCode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim pData() As String
Dim i As Long
Dim sService_option As String, sORG_ID As String
Dim sEQ_TYPE_CODE As String, sEQ_MAKE_CODE As String
Dim sEQ_CAP_CODE As String, sEQ_NUM As String
Dim sEQ_YY As String, sLICENSE_NUM As String, sLIKE_LICENSE_NUM As String
Dim sBUDGET_YEAR As String
Dim sIsOrgCenter As String
Dim mServiceName As String, sMaxRow As String
Dim blnFlagOverLimitRows As Boolean
Dim out_DOH_ID As String, out_DOH_NO As String
Dim out_EQ_TYPE_NAME As String, out_EQ_CAP_NAME As String
Dim out_EQ_MAKE_NAME As String, out_EQ_NUM As String
Dim out_LICENSE_NUM As String, out_ENGINE_NUM As String
Dim out_CHASSIS_NUM As String, out_ENGINE_CUR_NUM As String
Dim lng_DOH_ID As Long, lng_DOH_NO As Long
Dim lng_EQ_TYPE_NAME As Long, lng_EQ_CAP_NAME As Long
Dim lng_EQ_MAKE_NAME As Long, lng_EQ_NUM As Long
Dim lng_LICENSE_NUM As Long, lng_ENGINE_NUM As Long
Dim lng_CHASSIS_NUM As Long, lng_ENGINE_CUR_NUM As Long
Dim blnEOF As Boolean
LoadData_JN1 = False
mCArray.Clear
mCGridEx.DataClear

sEQ_YY = Trim$(txtYear.Text)

sService_option = "O"
If gUser.IsOrgCenter Then
   sIsOrgCenter = "Y"
Else
   sIsOrgCenter = "N"
End If
sORG_ID = gUser.ORG_ID
sEQ_TYPE_CODE = Trim$(txtTypeCode.Text)
sEQ_MAKE_CODE = Trim$(txtMakeCode.Text)
sEQ_CAP_CODE = Trim$(txtCap_Code.Text)
sEQ_NUM = Trim$(txtRunning.Text)
sLICENSE_NUM = ReplaceStarWithPercent(txtLicense_Num.Text, sLIKE_LICENSE_NUM)
sBUDGET_YEAR = val(Input_Budgetyear) - 1

pSASD = gSaSc.SASDAlloc
If Not modUtil.SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_ID", sORG_ID) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", sService_option) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE", sEQ_TYPE_CODE) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "LIKE_LICENSE_NUM", sLIKE_LICENSE_NUM) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBUDGET_YEAR) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "IS_ORG_CENTER", sIsOrgCenter) Then GoTo BEFORE_EXIT

If sEQ_MAKE_CODE <> "" Then
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "EQ_MAKE_CODE", sEQ_MAKE_CODE) Then GoTo BEFORE_EXIT
End If

If sEQ_CAP_CODE <> "" Then
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "EQ_CAP_CODE", sEQ_CAP_CODE) Then GoTo BEFORE_EXIT
End If

If sEQ_NUM <> "" Then
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "EQ_NUM", sEQ_NUM) Then GoTo BEFORE_EXIT
End If

If sEQ_YY <> "" Then
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "EQ_YY", sEQ_YY) Then GoTo BEFORE_EXIT
End If

If sLICENSE_NUM <> "" Then
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "LICENSE_NUM", sLICENSE_NUM) Then GoTo BEFORE_EXIT
End If
mServiceName = "E8_SrhEquip"
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
If rcode <= 0 Then
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DATA_NOT_FOUND Then
   mCGridEx.Rebind
   LoadData_JN1 = True
   Call GetResMsg(0, GetMsg(No_Data_Found), , vbInformation, MSG_TITLE_INFORMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) = RET_OVER_MAX_LIMIT_ROW Then  ' มีข้อมูลเกิน limit ที่ตั้งไว้

   blnFlagOverLimitRows = True
   
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

out_DOH_ID = SASDGetValue(gSaSc, rcode, "DOH_ID")
out_DOH_NO = SASDGetValue(gSaSc, rcode, "DOH_NO")
out_EQ_TYPE_NAME = SASDGetValue(gSaSc, rcode, "EQ_TYPE_NAME")
out_EQ_CAP_NAME = SASDGetValue(gSaSc, rcode, "EQ_CAP_NAME")
out_EQ_MAKE_NAME = SASDGetValue(gSaSc, rcode, "EQ_MAKE_NAME")
out_EQ_NUM = SASDGetValue(gSaSc, rcode, "EQ_NUM")
out_LICENSE_NUM = SASDGetValue(gSaSc, rcode, "LICENSE_NUM")
out_ENGINE_NUM = SASDGetValue(gSaSc, rcode, "ENGINE_NUM")
out_CHASSIS_NUM = SASDGetValue(gSaSc, rcode, "CHASSIS_NUM")
out_ENGINE_CUR_NUM = SASDGetValue(gSaSc, rcode, "ENGINE_CUR_NUM")

sData = gSaSc.SASDGetValue(rcode, "ROW_COUNT")
Rowcount = val(sData)
ReDim pData(CONST_COL_COUNT - 1) As String
lng_DOH_ID = 1: lng_DOH_NO = 1
lng_EQ_TYPE_NAME = 1: lng_EQ_CAP_NAME = 1
lng_EQ_MAKE_NAME = 1: lng_EQ_NUM = 1
lng_LICENSE_NUM = 1: lng_ENGINE_NUM = 1
lng_CHASSIS_NUM = 1: lng_ENGINE_CUR_NUM = 1

For i = 0 To Rowcount - 1
   pData(CONST_DOH_NO) = Format_Machine(GetParam(out_DOH_NO, lng_DOH_NO, blnEOF), True)
   pData(CONST_EQ_TYPE_NAME) = GetParam(out_EQ_TYPE_NAME, lng_EQ_TYPE_NAME, blnEOF)
   pData(CONST_EQ_CAP_NAME) = GetParam(out_EQ_CAP_NAME, lng_EQ_CAP_NAME, blnEOF)
   pData(CONST_EQ_MAKE_NAME) = GetParam(out_EQ_MAKE_NAME, lng_EQ_MAKE_NAME, blnEOF)
   pData(CONST_LICENSE_NUM) = GetParam(out_LICENSE_NUM, lng_LICENSE_NUM, blnEOF)
   pData(CONST_ENGINE_NUM) = GetParam(out_ENGINE_NUM, lng_ENGINE_NUM, blnEOF)
   pData(CONST_CHASSIS_NUM) = GetParam(out_CHASSIS_NUM, lng_CHASSIS_NUM, blnEOF)
   pData(CONST_ENGINE_CUR_NUM) = GetParam(out_ENGINE_CUR_NUM, lng_ENGINE_CUR_NUM, blnEOF)
   pData(CONST_EQ_NUM) = GetParam(out_EQ_NUM, lng_EQ_NUM, blnEOF)
   mCArray.Add pData
  
Next

mCGridEx.Rebind
If blnFlagOverLimitRows Then
   'Call GetResMsg(0, GetMsg(Over_Limit_Data_Return, "[" & Rowcount & " Record]" & vbNewLine), , vbInformation, MSG_TITLE_INFORMATION)
   Call ShowMsgOverLimitRows(gSaSc, Rowcount)
End If

LoadData_JN1 = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData_JN1")
   Err.Raise gErrhandler.LastErrNo, "LoadData_JN1", gErrhandler.LastErrMsg
End Function

Private Function MySearchClick() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim ColCount As Long
Dim Rowcount As Long
Dim sData As String
Dim sDoh_ID As String
Dim sMake_id As String
Dim sEff_id As String
Dim sRun As String
Dim sYear As String
Dim sReg As String, sReg_like As String
Dim pData() As String
Dim i As Long
Dim lRows As Long
Dim lCols As Long
Dim blnFlagOverLimitRows As Boolean
Dim blnEOF As Boolean
Dim sEQ_YY As String, sEQ_TYPE_CODE As String
Dim sEQ_MAKE_CODE As String, sEQ_CAP_CODE As String
Dim sEQ_NUM As String, sLICENSE_NUM As String
Dim sLIKE_LICENSE_NUM As String
Dim sOut_EQ_NO As String
mCArray.Clear
mCGridEx.DataClear
   
MySearchClick = False

sEQ_YY = Trim$(txtYear.Text)
sEQ_TYPE_CODE = Trim$(txtTypeCode.Text)
sEQ_MAKE_CODE = Trim$(txtMakeCode.Text)
sEQ_CAP_CODE = Trim$(txtCap_Code.Text)
sEQ_NUM = Trim$(txtRunning.Text)
sLICENSE_NUM = ReplaceStarWithPercent(txtLicense_Num.Text, sLIKE_LICENSE_NUM)
   
   pSASD = gSaSc.SASDAlloc
   If Not modUtil.SASDClear(gSaSc, pSASD) Then
      Call MsgBox("SASD Clear Fail", vbCritical, "Error")
      GoTo BEFORE_EXIT
   End If
   If Not modUtil.SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not sEQ_TYPE_CODE = "" Then
      If Not modUtil.SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE", sEQ_TYPE_CODE) Then GoTo BEFORE_EXIT
   End If
   
   If Not sEQ_MAKE_CODE = "" Then
      If Not modUtil.SASDAddVar(gSaSc, pSASD, "EQ_MAKE_CODE", sEQ_MAKE_CODE) Then GoTo BEFORE_EXIT
   End If
   
   If Not sEQ_CAP_CODE = "" Then
      If Not modUtil.SASDAddVar(gSaSc, pSASD, "EQ_CAP_CODE", sEQ_CAP_CODE) Then GoTo BEFORE_EXIT
   End If
   
   If Not sEQ_NUM = "" Then
      If Not modUtil.SASDAddVar(gSaSc, pSASD, "EQ_NUM", sEQ_NUM) Then GoTo BEFORE_EXIT
   End If
   
   If Not sEQ_YY = "" Then
      If Not modUtil.SASDAddVar(gSaSc, pSASD, "EQ_YEAR", sEQ_YY) Then GoTo BEFORE_EXIT
   End If
   
   If Not sLICENSE_NUM = "" Then
      If Not modUtil.SASDAddVar(gSaSc, pSASD, "LICENSE_NUM", sLICENSE_NUM) Then GoTo BEFORE_EXIT
   End If
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "LICENSE_NUM_LIKE", sLIKE_LICENSE_NUM) Then GoTo BEFORE_EXIT
   
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSaSc, "E1_LstEquipNum", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
   If val(sData) = RET_DATA_NOT_FOUND Then
      mCGridEx.Rebind
      MySearchClick = True
      Call GetResMsg(0, GetMsg(No_Data_Found), , vbInformation, MSG_TITLE_INFORMATION)
      GoTo BEFORE_EXIT
   ElseIf val(sData) = RET_OVER_MAX_LIMIT_ROW Then  ' มีข้อมูลเกิน limit ที่ตั้งไว้
   
      blnFlagOverLimitRows = True
      
   ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
      sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If

   sData = gSaSc.SASDGetValue(rcode, "ROWS")
   Rowcount = val(sData)

   ReDim pData(CONST_COL_COUNT - 1) As String

   For lRows = 0 To Rowcount - 1
      lCols = 1
      sData = gSaSc.SASDGetValue(rcode, "RECORD" & "[" & lRows & "]")
      pData(CONST_DOH_ID) = GetParam(sData, lCols, blnEOF)
      pData(CONST_DOH_NO) = Format_Machine(GetParam(sData, lCols, blnEOF))
      sOut_EQ_NO = Format_DohId(GetParam(sData, lCols, blnEOF))
      pData(CONST_EQ_TYPE_NAME) = GetParam(sData, lCols, blnEOF)
      pData(CONST_EQ_CAP_NAME) = GetParam(sData, lCols, blnEOF)
      pData(CONST_LICENSE_NUM) = GetParam(sData, lCols, blnEOF)
      pData(CONST_CHASSIS_NUM) = GetParam(sData, lCols, blnEOF)
      pData(CONST_ENGINE_CUR_NUM) = GetParam(sData, lCols, blnEOF)
      pData(CONST_ORG_NAME) = GetParam(sData, lCols, blnEOF)
      pData(CONST_EQ_MAKE_NAME) = GetParam(sData, lCols, blnEOF)
      mCArray.Add pData
      
   Next lRows

   mCGridEx.Rebind
   
   If blnFlagOverLimitRows Then
      Call GetResMsg(0, GetMsg(Over_Limit_Data_Return, "[" & Rowcount & " Records]" & vbNewLine), , vbInformation, MSG_TITLE_INFORMATION)
   End If
   
   MySearchClick = True

   Call CallSASDFree(gSaSc, pSASD, rcode)
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "MySearchClick")
   Err.Raise gErrhandler.LastErrNo, "MySearchClick", gErrhandler.LastErrMsg
End Function


Private Sub txtCap_Code_Change()
On Error GoTo ErrHandle

Call Clear_Grid
txtDesc_Cap_Code.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCap_Code_Change")
   Err.Raise gErrhandler.LastErrNo, "txtCap_Code_Change", gErrhandler.LastErrMsg
End Sub

Private Sub txtCap_Code_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtCap_Code)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCap_Code_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtCap_Code_GotFocus", gErrhandler.LastErrMsg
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
         If txtTypeCode.enabled Then txtTypeCode.SetFocus
         GoTo BEFORE_EXIT
      End If
      If Not GetEQ_Cap_Code(Trim$(txtTypeCode.Text), Trim$(txtCap_Code.Text)) Then GoTo BEFORE_EXIT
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
   Err.Raise gErrhandler.LastErrNo, "txtLicense_Num_Change", gErrhandler.LastErrMsg
End Sub

Private Sub txtLicense_Num_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtLicense_Num)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtLicense_Num_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtLicense_Num_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub Clear_Grid()
On Error GoTo ErrHandle

mCArray.Clear
mCGridEx.Rebind
cmdChoose.enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Clear_Grid")
   Err.Raise gErrhandler.LastErrNo, "Clear_Grid", gErrhandler.LastErrMsg
End Sub

Private Sub txtMakeCode_Change()
On Error GoTo ErrHandle

   Call Clear_Grid
   txtDesc_Make_code.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtmakeCode_Change")
   Err.Raise gErrhandler.LastErrNo, "txtmakeCode_Change", gErrhandler.LastErrMsg
End Sub

Private Sub txtMakeCode_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtMakeCode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtmakeCode_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtmakeCode_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtmakeCode_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

If KeyCode = vbKeyReturn Then
   If Trim$(txtMakeCode.Text) <> "" Then
      If Not Check_Make_Code(Trim$(txtMakeCode.Text), "รหัสยี่ห้อ") Then GoTo BEFORE_EXIT
      If Not GetEQ_Make_Code(Trim$(txtMakeCode.Text)) Then GoTo BEFORE_EXIT
   End If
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
   Err.Raise gErrhandler.LastErrNo, "txtRunning_Change", gErrhandler.LastErrMsg
End Sub

Private Sub txtRunning_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtRunning)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRunning_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtRunning_GotFocus", gErrhandler.LastErrMsg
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
   Err.Raise gErrhandler.LastErrNo, "txtTypeCode_Change", gErrhandler.LastErrMsg
End Sub

Private Sub txtTypeCode_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtTypeCode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtTypeCode_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtTypeCode_GotFocus", gErrhandler.LastErrMsg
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
   Err.Raise gErrhandler.LastErrNo, "Check_Type_machine", gErrhandler.LastErrMsg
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
   Err.Raise gErrhandler.LastErrNo, "txtYear_Change", gErrhandler.LastErrMsg
End Sub

Private Sub txtYear_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtYear)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtYear_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Function GetEQ_Cap_Code(ByVal sEQ_Type As String, ByVal sEQ_Cap As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pData(1) As String
Dim mServiceName As String
GetEQ_Cap_Code = False

pSASD = gSaSc.SASDAlloc
If Not modUtil.SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE", sEQ_Type) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "EQ_CAP_CODE", sEQ_Cap) Then GoTo BEFORE_EXIT
mServiceName = "E1_GetEquipCap"
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DATA_NOT_FOUND Then
   txtDesc_Cap_Code.Text = ""
   Call GetResMsg(0, GetMsg(No_Data_Found, vbNewLine & "รหัสสมรรถนะที่ระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

pData(0) = SASDGetValue(gSaSc, rcode, "EQ_CAP_NAME")
txtDesc_Cap_Code.Text = pData(0)

GetEQ_Cap_Code = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetEQ_Cap_Code")
   Err.Raise gErrhandler.LastErrNo, "GetEQ_Cap_Code", gErrhandler.LastErrMsg
End Function

Private Function GetEQ_Type_Code(ByVal sEQ_Type As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pData(1) As String
Dim mServiceName As String
GetEQ_Type_Code = False

pSASD = gSaSc.SASDAlloc
If Not modUtil.SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE", sEQ_Type) Then GoTo BEFORE_EXIT
mServiceName = "E1_GetEquipType"
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DATA_NOT_FOUND Then
   txtDescTypeCode.Text = ""
   Call GetResMsg(0, GetMsg(No_Data_Found, vbNewLine & " รหัสเครื่องจักรกลที่ระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

pData(0) = SASDGetValue(gSaSc, rcode, "EQ_TYPE_NAME")
pData(1) = SASDGetValue(gSaSc, rcode, "EQ_TYPE_NAME_EN")
txtDescTypeCode.Text = pData(0)

GetEQ_Type_Code = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetEQ_Type_Code")
   Err.Raise gErrhandler.LastErrNo, "GetEQ_Type_Code", gErrhandler.LastErrMsg
End Function

Private Function GetEQ_Make_Code(ByVal sEQ_makeCode As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pData(1) As String
Dim mServiceName As String
GetEQ_Make_Code = False

pSASD = gSaSc.SASDAlloc
If Not modUtil.SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "EQ_MAKE_CODE", sEQ_makeCode) Then GoTo BEFORE_EXIT
mServiceName = "E1_GetEquipMake"
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DATA_NOT_FOUND Then
   txtDesc_Make_code.Text = ""
   Call GetResMsg(0, GetMsg(No_Data_Found, vbNewLine & " รหัสยี่ห้อที่ระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

pData(0) = SASDGetValue(gSaSc, rcode, "EQ_MAKE_NAME")
pData(1) = SASDGetValue(gSaSc, rcode, "EQ_MAKE_NAME_EN")
txtDesc_Make_code.Text = pData(0)

GetEQ_Make_Code = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetEQ_Make_Code")
   Err.Raise gErrhandler.LastErrNo, "GetEQ_Make_Code", gErrhandler.LastErrMsg
End Function
