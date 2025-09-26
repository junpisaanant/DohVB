VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS190_1 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาข้อมูลใบสำคัญจ่าย [frmACCS190_1]"
   ClientHeight    =   6345
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   8985
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6345
   ScaleWidth      =   8985
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   5860
      Left            =   60
      TabIndex        =   2
      Top             =   0
      Width           =   8895
      Begin VB.Frame Frame1 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   1900
         Left            =   30
         TabIndex        =   3
         Top             =   80
         Width           =   8800
         Begin VB.CommandButton cmdClearCon 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   375
            Left            =   7260
            TabIndex        =   8
            Top             =   800
            Width           =   1335
         End
         Begin VB.CommandButton cmdCalen 
            Height          =   315
            Index           =   0
            Left            =   3260
            Style           =   1  'Graphical
            TabIndex        =   7
            TabStop         =   0   'False
            Top             =   1460
            Width           =   375
         End
         Begin VB.CommandButton cmdCalen 
            Height          =   315
            Index           =   1
            Left            =   6330
            Style           =   1  'Graphical
            TabIndex        =   6
            TabStop         =   0   'False
            Top             =   1460
            Width           =   375
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   375
            Left            =   7260
            TabIndex        =   5
            Top             =   375
            Width           =   1335
         End
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   315
            Left            =   2850
            TabIndex        =   4
            TabStop         =   0   'False
            Top             =   740
            Width           =   375
         End
         Begin EMS.SmartTextBox txtDocNo 
            Height          =   315
            Left            =   2100
            TabIndex        =   9
            Top             =   1100
            Width           =   2160
            _ExtentX        =   3810
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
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
            Left            =   2100
            TabIndex        =   10
            Top             =   1460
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
            Left            =   5165
            TabIndex        =   11
            Top             =   1460
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Left            =   3260
            TabIndex        =   12
            TabStop         =   0   'False
            Top             =   740
            Width           =   3585
            _ExtentX        =   6324
            _ExtentY        =   556
            BackColor       =   14737632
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
         Begin MSMask.MaskEdBox mskOrgCode 
            Height          =   315
            Left            =   2100
            TabIndex        =   13
            Top             =   740
            Width           =   720
            _ExtentX        =   1270
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtReqNo 
            Height          =   315
            Left            =   5165
            TabIndex        =   14
            Top             =   1095
            Width           =   1680
            _ExtentX        =   2963
            _ExtentY        =   556
            Alignment       =   2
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
         Begin EMS.SmartTextBox txtBudgetYear 
            Height          =   315
            Left            =   2100
            TabIndex        =   22
            TabStop         =   0   'False
            Top             =   375
            Width           =   720
            _ExtentX        =   1270
            _ExtentY        =   556
            Alignment       =   2
            BackColor       =   14737632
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
         Begin VB.Label lblBudgetYear 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ค่าใช้จ่ายของปีงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   240
            TabIndex        =   21
            Top             =   435
            Width           =   1770
         End
         Begin VB.Label lblDocDateFr 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ใบสำคัญจ่าย"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   825
            TabIndex        =   19
            Top             =   1520
            Width           =   1185
         End
         Begin VB.Label lblDocDateTo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4885
            TabIndex        =   18
            Top             =   1520
            Width           =   180
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่ใบสำคัญจ่าย "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   735
            TabIndex        =   17
            Top             =   1160
            Width           =   1275
         End
         Begin VB.Label lblOrg 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หน่วยงาน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1320
            TabIndex        =   16
            Top             =   800
            Width           =   690
         End
         Begin VB.Label lblPayee 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่ฏีกา"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4420
            TabIndex        =   15
            Top             =   1160
            Width           =   645
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   3750
         Left            =   30
         TabIndex        =   20
         Top             =   2010
         Width           =   8805
         _ExtentX        =   15531
         _ExtentY        =   6615
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         HeaderStyle     =   3
         MethodHoldFields=   -1  'True
         AllowEdit       =   0   'False
         BorderStyle     =   3
         GroupByBoxVisible=   0   'False
         RowHeaders      =   -1  'True
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmACCS190_1.frx":0000
         FormatStyle(2)  =   "frmACCS190_1.frx":015C
         FormatStyle(3)  =   "frmACCS190_1.frx":020C
         FormatStyle(4)  =   "frmACCS190_1.frx":02C0
         FormatStyle(5)  =   "frmACCS190_1.frx":0398
         FormatStyle(6)  =   "frmACCS190_1.frx":0450
         FormatStyle(7)  =   "frmACCS190_1.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS190_1.frx":0550
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   7620
      TabIndex        =   1
      Top             =   5900
      Width           =   1335
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   90
      TabIndex        =   0
      Top             =   5900
      Width           =   1335
   End
End
Attribute VB_Name = "frmACCS190_1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS190_1"
Private Const SCREEN_ID = "ACCS190_1"
Private Const TITLE_NAME = "ค้นหาข้อมูลใบสำคัญจ่าย"

Private Enum FIELD
   F_REF_TYPE = 0
   F_DOC_REQ_TYPE
   F_DOC_ID
   F_DOC_NO
   F_DOC_DATE
   F_PAYEE
   F_DOC_AMT
   F_PAY_AMT
   F_REMAIN_AMT
   F_E11_F128_1_ID
   F_REQ_ID
   F_REQ_NO
   F_COUNT
End Enum

Private Enum COL
   C_REF_TYPE = 0
   C_DOC_DATE
   C_DOC_NO
   C_PAYEE
   C_DOC_AMT
   C_DOC_ID
   C_DOC_REQ_TYPE
   C_E11_F128_1_ID
   C_COUNT
End Enum

Private mCGridEX As CGridEX
Private mCArray As CgrdArray

Dim blnEOF As Boolean

Dim mSelected As Boolean

Private mPVType As String

Private mBudgetYear As String
Private mDocID As String
Private mDocReqType As String
Private mE11_F128_1_ID As String
Private mDataOpt As String

Private MainMode As Enum_ScrMode

Private mOrgCode As String

Private blckOrg As Boolean

Private mCOrg As clsOrg

Public Property Get P_DOC_ID() As String
   P_DOC_ID = mDocID
End Property

Public Property Get P_DOC_REQ_TYPE() As String
   P_DOC_REQ_TYPE = mDocReqType
End Property

Public Property Get P_E11_F128_1_ID() As String
   P_E11_F128_1_ID = mE11_F128_1_ID
End Property

Public Property Get P_SELECTED() As Boolean
   P_SELECTED = mSelected
End Property

Public Property Let P_LOCK_ORG(lck_org As Boolean)
   blckOrg = lck_org
End Property

Public Property Get P_ORG_CODE() As String
   P_ORG_CODE = mOrgCode
End Property

Public Property Let P_ORG_CODE(sOrgCode As String)
   mOrgCode = sOrgCode
End Property

Public Property Get P_PV_TYPE() As String
   P_PV_TYPE = mPVType
End Property

Public Property Let P_BUDGET_YEAR(sBudgetYear As String)
   mBudgetYear = sBudgetYear
End Property

Public Property Let P_DATA_OPTION(sDataOpt As String)
   mDataOpt = sDataOpt
End Property


'##################################################################
'#                                                                #
'#                        FUNCTION ZONE                           #
'#                                                                #
'##################################################################

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray


   Call Grid_Init_Default(grdData, True, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "TYPE", 1, jgexAlignCenter, , , False)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ใบสำคัญจ่าย", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบสำคัญจ่าย", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จ่ายให้", 7, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 4, jgexAlignRight)
   
   m_TotalWidth = 19
   
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, GRID_ROW_HEADER_WIDTH)
   Call mCArray.init(COL.C_COUNT)
   Call mCGridEX.InitObject(grdData, mCArray, , False)
   
   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle

   If mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT
   
   mCArray.Clear
   mCGridEX.Rebind
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Sub SetLocalMode(ScrMode As Enum_ScrMode)
On Error GoTo ErrHandle

   Select Case ScrMode
      Case Initial
         grdData.Enabled = False
         cmdChoose.Enabled = False
      Case Ready
         grdData.Enabled = True
         cmdChoose.Enabled = True
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim pData() As String
Dim sServiceName As String
Dim i As Long

Dim sDocNo As String
Dim sDocDateFr As String
Dim sDocDateTo As String
Dim sTotalAmtFr As String
Dim sTotalAmtTo As String
Dim sReqNo As String

Dim cls As clsPipeData

LoadData = False
mCArray.Clear
mCGridEX.Rebind

   sServiceName = "A1_LstForReturnCompound"
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   sDocNo = Trim$(txtDocNo.text)
   sDocDateFr = Trim$(DateDMY2YMD(mskDate(IDX.I_FR).text))
   sDocDateTo = Trim$(DateDMY2YMD(mskDate(IDX.I_TO).text))
   sReqNo = Trim$(txtReqNo.text)

   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", "L") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DATA_OPTION", mDataOpt) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mCOrg.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CENTER", mCOrg.ORG_CENTER) Then GoTo BEFORE_EXIT
   If Not sDocNo = "" Then
      If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", sDocNo) Then GoTo BEFORE_EXIT
   End If
   If sDocDateFr <> "" Then
         If Not SASDAddVar(gSaSc, pSASD, "DOC_DATE_FR", sDocDateFr) Then GoTo BEFORE_EXIT
   End If
   If sDocDateTo <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "DOC_DATE_TO", sDocDateTo) Then GoTo BEFORE_EXIT
   End If
   If sReqNo <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "REQ_NO", sReqNo) Then GoTo BEFORE_EXIT
   End If

   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   RowCount = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT"))
   
   Set cls = New clsPipeData
   Call cls.init(gSaSc, columnpipe, RowCount, FIELD.F_COUNT, rcode)
   
   Call cls.SetValue(FIELD.F_REF_TYPE, "REF_TYPE")
   Call cls.SetValue(FIELD.F_DOC_REQ_TYPE, "DOC_REQ_TYPE")
   Call cls.SetValue(FIELD.F_DOC_ID, "DOC_ID")
   Call cls.SetValue(FIELD.F_DOC_NO, "DOC_NO")
   Call cls.SetValue(FIELD.F_DOC_DATE, "DOC_DATE")
   Call cls.SetValue(FIELD.F_PAYEE, "PAYEE")
   Call cls.SetValue(FIELD.F_DOC_AMT, "DOC_AMT")
   Call cls.SetValue(FIELD.F_PAY_AMT, "PAY_AMT")
   Call cls.SetValue(FIELD.F_REMAIN_AMT, "REMAIN_AMT")
   Call cls.SetValue(FIELD.F_E11_F128_1_ID, "E11_F128_1_ID")
   Call cls.SetValue(FIELD.F_REQ_ID, "REQ_ID")
   Call cls.SetValue(FIELD.F_REQ_NO, "REQ_NO")
   
   ReDim pData(COL.C_COUNT) As String
   
   For i = 0 To RowCount - 1
      pData(COL.C_DOC_ID) = cls.GetValue(FIELD.F_DOC_ID)
      pData(COL.C_DOC_REQ_TYPE) = cls.GetValue(FIELD.F_DOC_REQ_TYPE)
      pData(COL.C_REF_TYPE) = cls.GetValue(FIELD.F_REF_TYPE)
      pData(COL.C_DOC_DATE) = ThaiDate(cls.GetValue(FIELD.F_DOC_DATE))
      pData(COL.C_DOC_NO) = cls.GetValue(FIELD.F_DOC_NO)
      pData(COL.C_PAYEE) = cls.GetValue(FIELD.F_PAYEE)
      pData(COL.C_DOC_AMT) = Format_Number(cls.GetValue(FIELD.F_DOC_AMT))
      pData(COL.C_E11_F128_1_ID) = cls.GetValue(FIELD.F_E11_F128_1_ID)
      
      mCArray.Add pData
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

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
Dim WhichError As Enum_ErrorType
ValidateData = False

   If mBudgetYear = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblBudgetYear.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      GoTo BEFORE_EXIT
   End If

   If mskOrgCode.text <> gConstOrgAddressFormat Then
'      If gUser.ORG_CENTER = "Y" Then
'         If Not GetOrg_Acc(mCOrg, mskOrgCode, ONLY_CENTER_ORG) Then
'            mLock.UnlockUI
'            If mskOrgCode.Visible And mskOrgCode.Enabled Then
'               mskOrgCode.SetFocus
'            End If
'            GoTo BEFORE_EXIT
'         End If
'      Else
'         If Not GetOrg_Acc(mCOrg, mskOrgCode, ONLY_NOT_CENTER_ORG) Then
'           mLock.UnlockUI
'           If mskOrgCode.Visible And mskOrgCode.Enabled Then
'              mskOrgCode.SetFocus
'           End If
'           GoTo BEFORE_EXIT
'         End If
'      End If
       If Not GetOrg_Acc(mCOrg, mskOrgCode, ALL_ORG) Then
         mLock.UnlockUI
         If mskOrgCode.Visible And mskOrgCode.Enabled Then
            mskOrgCode.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      txtOrgName.text = mCOrg.Org_Name
   Else
      Call GetResMsg(0, GetMsg(Missing_Data, lblOrg.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If mskOrgCode.Visible = True And mskOrgCode.Enabled = True Then
         mskOrgCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date(mskDate(IDX.I_FR).text, lblDocDateFr.Caption, False, True) Then
      mLock.UnlockUI
      If mskDate(IDX.I_FR).Visible And mskDate(IDX.I_FR).Enabled Then
         mskDate(IDX.I_FR).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date_FromTo_Ex(mskDate(IDX.I_FR), mskDate(IDX.I_TO), lblDocDateFr.Caption, lblDocDateTo.Caption, , , , WhichError) Then
      Select Case WhichError
         Case ERR_TYPE_FROM
            If mskDate(IDX.I_FR).Visible And mskDate(IDX.I_FR).Enabled Then
               mskDate(IDX.I_FR).SetFocus
            End If
         Case ERR_TYPE_TO
            If mskDate(IDX.I_TO).Visible And mskDate(IDX.I_TO).Enabled Then
               mskDate(IDX.I_TO).SetFocus
            End If
      End Select
      GoTo BEFORE_EXIT
   End If
   

ValidateData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub cmdClearCon_Click()
On Error GoTo ErrHandle
Dim ctl As control
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   cmdChoose.Enabled = False
   
   mskDate(0).text = gConstMskDate
   mskDate(1).text = gConstMskDate
      
   txtDocNo.text = ""
   txtReqNo.text = ""
     
   mCArray.Clear
   mCGridEX.Rebind

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdClearCon_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub InitCtrlProperty()
On Error GoTo ErrHandle
Dim TabIndex As Integer
   
   Call SetCtrlProperty(mskOrgCode, TabIndex)
   Call SetCtrlProperty(cmdFind, TabIndex)
   Call SetSmartTextBoxProperty(txtOrgName, TabIndex, True)
   
   Call SetSmartTextBoxProperty(txtDocNo, TabIndex, , , gMaxLengthDocNo)
   Call SetSmartTextBoxProperty(txtReqNo, TabIndex, , , 10)
   
   Call SetCtrlProperty(mskDate(IDX.I_FR), TabIndex)
   Call SetCtrlProperty(cmdCalen(IDX.I_FR), TabIndex)
   
   Call SetCtrlProperty(mskDate(IDX.I_TO), TabIndex)
   Call SetCtrlProperty(cmdCalen(IDX.I_TO), TabIndex)
      
   Call SetCtrlProperty(cmdSearch, TabIndex)
   Call SetCtrlProperty(cmdClearCon, TabIndex)
   Call SetCtrlProperty(grdData, TabIndex)
   Call SetCtrlProperty(cmdChoose, TabIndex)
   Call SetCtrlProperty(cmdExit, TabIndex)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitCtrlProperty")
   Err.Raise gErrhandler.LastErrNo, "InitCtrlProperty", gErrhandler.LastErrMsg
End Sub

'##################################################################
'#                                                                #
'#                      CONTROL EVENT ZONE                        #
'#                                                                #
'##################################################################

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

Private Sub cmdFind_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not OnCmdOrgClick(mskOrgCode, txtOrgName, mCOrg, ONLY_CENTER_ORG) Then GoTo BEFORE_EXIT

BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFind_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'######################## SEARCH BUTTON ########################

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   MainMode = Initial
   Call SetLocalMode(MainMode)

   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not LoadData Then GoTo BEFORE_EXIT
   
   MainMode = Ready
   Call SetLocalMode(MainMode)
   
BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearch_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub GetData_FromGrid()
On Error GoTo ErrHandle
   
   mDocID = mCArray(grdData.RowIndex(grdData.row), COL.C_DOC_ID)
   mDocReqType = mCArray(grdData.RowIndex(grdData.row), COL.C_DOC_REQ_TYPE)
   mE11_F128_1_ID = mCArray(grdData.RowIndex(grdData.row), COL.C_E11_F128_1_ID)
   
   mSelected = True
   Call DoExit

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetData_FromGrid")
   Err.Raise gErrhandler.LastErrNo, "GetData_FromGrid", gErrhandler.LastErrMsg
End Sub

Private Sub cmdChoose_Click()
On Error GoTo ErrHandle

   Call GetData_FromGrid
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
   
   If grdData.ItemCount = 0 Then GoTo BEFORE_EXIT
   
   Call GetData_FromGrid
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

Private Sub mskDate_Change(Index As Integer)
On Error GoTo ErrHandle

   MainMode = Initial
   Call ClearGrid
   Call SetLocalMode(MainMode)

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

Private Sub mskOrgCode_Change()
On Error GoTo ErrHandle

   txtOrgName.text = ""
   
   MainMode = Initial
   Call ClearGrid
   Call SetLocalMode(MainMode)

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

   If Not KeyAscii = 13 Then GoTo BEFORE_EXIT
   If mskOrgCode.text = gConstOrgAddressFormat Then GoTo BEFORE_EXIT
   
   If gUser.ORG_CENTER = "Y" Then
      If Not GetOrg_Acc(mCOrg, mskOrgCode, ONLY_CENTER_ORG) Then
         mLock.UnlockUI
         mskOrgCode.text = gConstOrgAddressFormat
         If mskOrgCode.Visible And mskOrgCode.Enabled Then
            mskOrgCode.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   Else
      If Not GetOrg_Acc(mCOrg, mskOrgCode, ONLY_NOT_CENTER_ORG) Then
         mLock.UnlockUI
         mskOrgCode.text = gConstOrgAddressFormat
         If mskOrgCode.Visible And mskOrgCode.Enabled Then
            mskOrgCode.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   txtOrgName.text = mCOrg.Org_Name

BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCalen_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClickCalendar(mskDate(Index))
   If Not mLock Is Nothing Then mLock.UnlockUI
   If mskDate(Index).Enabled Then mskDate(Index).SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCalen_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'##################################################################
'#                                                                #
'#                       FORM EVENT ZONE                          #
'#                                                                #
'##################################################################

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   Set mCOrg = New clsOrg
   
   Me.tag = SCREEN_ID
   Me.Caption = SetFormCaption(TITLE_NAME, SCREEN_ID)

   Call InitForm_Style(Me, True, True)
   Call initGrid
   Call InitCtrlProperty
   cmdChoose.Enabled = False
   Call LoadP2PicCalen(cmdCalen(IDX.I_FR), cmdCalen(IDX.I_TO))
   
   If mOrgCode = "" Then
      mskOrgCode.text = Format_OrgAddress(gUser.ORG_FULLCODE)
   Else
      mskOrgCode.text = mOrgCode
   End If

   If Not GetOrg_Acc(mCOrg, mskOrgCode, ALL_ORG) Then GoTo BEFORE_EXIT
   txtOrgName.text = mCOrg.Org_Name
   
   txtBudgetYear.text = mBudgetYear
   
   If blckOrg Then
      cmdFind.Enabled = False
      mskOrgCode.Enabled = False
      txtOrgName.Enabled = False
   End If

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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCGridEX = Nothing
   Set mCArray = Nothing
   Set frmACCS190_1 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocNo_Change()
On Error GoTo ErrHandle

   MainMode = Initial
   Call ClearGrid
   Call SetLocalMode(MainMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtReqNo_Change()
On Error GoTo ErrHandle

   MainMode = Initial
   Call ClearGrid
   Call SetLocalMode(MainMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtReqNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
