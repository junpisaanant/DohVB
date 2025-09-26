VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS141 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาข้อมูลใบสำคัญจ่าย [frmACCS141]"
   ClientHeight    =   6630
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   9570
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6630
   ScaleWidth      =   9570
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   6135
      Left            =   40
      TabIndex        =   0
      Top             =   0
      Width           =   9495
      Begin VB.Frame Frame1 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   1870
         Left            =   30
         TabIndex        =   1
         Top             =   120
         Width           =   9450
         Begin VB.CommandButton cmdClearCon 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   375
            Left            =   7860
            TabIndex        =   13
            Top             =   720
            Width           =   1335
         End
         Begin VB.CommandButton cmdCalen 
            Height          =   315
            Index           =   0
            Left            =   2760
            Picture         =   "frmACCS141.frx":0000
            Style           =   1  'Graphical
            TabIndex        =   7
            TabStop         =   0   'False
            Top             =   1060
            Width           =   375
         End
         Begin VB.CommandButton cmdCalen 
            Height          =   315
            Index           =   1
            Left            =   5250
            Picture         =   "frmACCS141.frx":0700
            Style           =   1  'Graphical
            TabIndex        =   9
            TabStop         =   0   'False
            Top             =   1060
            Width           =   375
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   375
            Left            =   7860
            TabIndex        =   12
            Top             =   315
            Width           =   1335
         End
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   315
            Left            =   2360
            TabIndex        =   3
            TabStop         =   0   'False
            Top             =   315
            Width           =   375
         End
         Begin EMS.SmartTextBox txtDocNo 
            Height          =   315
            Left            =   1600
            TabIndex        =   4
            Top             =   690
            Width           =   1750
            _ExtentX        =   3096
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
            Left            =   1600
            TabIndex        =   6
            Top             =   1060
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
            Left            =   4110
            TabIndex        =   8
            Top             =   1060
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
            Left            =   2760
            TabIndex        =   15
            TabStop         =   0   'False
            Top             =   315
            Width           =   4740
            _ExtentX        =   8361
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
            Left            =   1600
            TabIndex        =   2
            Top             =   315
            Width           =   720
            _ExtentX        =   1270
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtAmtFr 
            Height          =   315
            Left            =   1600
            TabIndex        =   10
            Top             =   1440
            Width           =   1750
            _ExtentX        =   3096
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            InputStyle      =   2
            MaxLength       =   16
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
         Begin EMS.SmartTextBox txtAmtTo 
            Height          =   315
            Left            =   4110
            TabIndex        =   11
            Top             =   1440
            Width           =   1750
            _ExtentX        =   3096
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            InputStyle      =   2
            MaxLength       =   16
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
         Begin EMS.SmartTextBox txtPayee 
            Height          =   315
            Left            =   4110
            TabIndex        =   5
            Top             =   690
            Width           =   3390
            _ExtentX        =   5980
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
         Begin VB.Label lblAmtTo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3845
            TabIndex        =   24
            Top             =   1500
            Width           =   180
         End
         Begin VB.Label lblAmtFr 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวนเงิน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   780
            TabIndex        =   23
            Top             =   1500
            Width           =   765
         End
         Begin VB.Label lblDocDateFr 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ใบสำคัญจ่าย"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   360
            TabIndex        =   22
            Top             =   1120
            Width           =   1185
         End
         Begin VB.Label lblDocDateTo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3845
            TabIndex        =   21
            Top             =   1120
            Width           =   180
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่ใบสำคัญจ่าย"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   315
            TabIndex        =   20
            Top             =   750
            Width           =   1230
         End
         Begin VB.Label lblOrg 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หน่วยงาน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   855
            TabIndex        =   19
            Top             =   375
            Width           =   690
         End
         Begin VB.Label lblPayee 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "จ่ายให้"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3560
            TabIndex        =   17
            Top             =   750
            Width           =   465
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   4065
         Left            =   30
         TabIndex        =   14
         Top             =   2010
         Width           =   9450
         _ExtentX        =   16669
         _ExtentY        =   7170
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
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmACCS141.frx":0E00
         FormatStyle(2)  =   "frmACCS141.frx":0F5C
         FormatStyle(3)  =   "frmACCS141.frx":100C
         FormatStyle(4)  =   "frmACCS141.frx":10C0
         FormatStyle(5)  =   "frmACCS141.frx":1198
         FormatStyle(6)  =   "frmACCS141.frx":1250
         ImageCount      =   0
         PrinterProperties=   "frmACCS141.frx":1330
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   8200
      TabIndex        =   18
      Top             =   6190
      Width           =   1335
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   90
      TabIndex        =   16
      Top             =   6190
      Width           =   1335
   End
End
Attribute VB_Name = "frmACCS141"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS141"
Private Const SCREEN_ID = "ACCS141"
Private Const TITLE_NAME = "ค้นหาข้อมูลใบสำคัญจ่าย"

Private Enum GCOL
   C_REF_TYPE = 0
   C_DOC_DATE
   C_DOC_NO
   C_PAYEE
   C_DOC_AMT
   C_DOC_REQ_TYPE
   C_PV_ID
   C_F128_ID
   C_E6_F128_ID
   C_E10_F128_ID
   C_RESERVE_ID
   C_PV_TYPE
   C_ORG_CENTER_FLAG
   C_COUNT
End Enum

Private mCGridEX As CGridEX
Private mCArray As CgrdArray

Dim blnEOF As Boolean

Dim mSelected As Boolean

Private mPVType As String

Private mBudgetYear As String
Private mRefDocType As String
Private mRefDocNo As String
Private mRefDocID As String
Private mRefDocDate As String
Private mRefDocAmt As String
Private mDocReqType As String
Private mReserveID As String
Private mOrgCenterFlag As String
Private mReserveFlag As String
Private mPayType As String

Private MainMode As Enum_ScrMode

Private mOrgCode As String

Private blckOrg As Boolean

Private mCOrg As clsOrg

Public Property Get P_DOC_NO() As String
   P_DOC_NO = mRefDocNo
End Property

Public Property Get P_DOC_TYPE() As String
   P_DOC_TYPE = mRefDocType
End Property

Public Property Get P_DOC_DATE() As String
   P_DOC_DATE = mRefDocDate
End Property

Public Property Get P_DOC_ID() As String
   P_DOC_ID = mRefDocID
End Property

Public Property Get P_DOC_AMT() As String
   P_DOC_AMT = mRefDocAmt
End Property

Public Property Get P_DOC_REQ_TYPE() As String
   P_DOC_REQ_TYPE = mDocReqType
End Property

Public Property Get P_PAY_TYPE() As String
   P_PAY_TYPE = mPayType
End Property

Public Property Get P_RESERVE_ID() As String
   P_RESERVE_ID = mReserveID
End Property

Public Property Get P_SELECTED() As Boolean
   P_SELECTED = mSelected
End Property

Public Property Get P_ORG_CENTER_FLAG() As String
   P_ORG_CENTER_FLAG = mOrgCenterFlag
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

Public Property Let P_RESERVE_FLAG(val As String)
   mReserveFlag = val
End Property

Public Property Get P_PV_TYPE() As String
   P_PV_TYPE = mPVType
End Property

Public Property Let P_BUDGET_YEAR(sBudgetYear As String)
   mBudgetYear = sBudgetYear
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
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบสำคัญจ่าย", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จ่ายให้", 9, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 3, jgexAlignRight)
   
   m_TotalWidth = 19
   
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, GRID_ROW_HEADER_WIDTH)
   Call mCArray.init(GCOL.C_COUNT)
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
Dim rowCount As Long
Dim pData() As String
Dim sServiceName As String
Dim i As Long

Dim sDocNo As String
Dim sDocDateFr As String
Dim sDocDateTo As String
Dim sTotalAmtFr As String
Dim sTotalAmtTo As String

Dim cls As clsPipeData

LoadData = False
mCArray.Clear
mCGridEX.Rebind

   sServiceName = "A1_LstForDebitMoney"
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   sDocNo = Trim$(txtDocNo.text)
   sDocDateFr = Trim$(DateDMY2YMD(mskDate(IDX.I_FR).text))
   sDocDateTo = Trim$(DateDMY2YMD(mskDate(IDX.I_TO).text))
   sTotalAmtFr = UnFormat_Number(txtAmtFr.text)
   sTotalAmtTo = UnFormat_Number(txtAmtTo.text)

   If Not SASDAddVar(gSaSc, pSASD, "SRH_OPTION", gSRH_PV) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mCOrg.ORG_ID) Then GoTo BEFORE_EXIT
   If mBudgetYear <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
   End If
   
   If Not sDocNo = "" Then
      If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", sDocNo) Then GoTo BEFORE_EXIT
   End If
   
   If sDocDateFr <> "" Then
         If Not SASDAddVar(gSaSc, pSASD, "DOC_DATE_FR", sDocDateFr) Then GoTo BEFORE_EXIT
   End If
   
   If sDocDateTo <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "DOC_DATE_TO", sDocDateTo) Then GoTo BEFORE_EXIT
   End If
   
   If Not sTotalAmtFr <= 0 Then
      If Not SASDAddVar(gSaSc, pSASD, "TOTAL_AMT_FR", sTotalAmtFr) Then GoTo BEFORE_EXIT
   End If
   
   If Not sTotalAmtTo <= 0 Then
      If Not SASDAddVar(gSaSc, pSASD, "TOTAL_AMT_TO", sTotalAmtTo) Then GoTo BEFORE_EXIT
   End If
   
   If Not txtPayee.text = "" Then
      If Not SASDAddVar(gSaSc, pSASD, "PAYEE1", txtPayee.text) Then GoTo BEFORE_EXIT
   End If
   
   If mReserveFlag <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "RESERVE_FLAG", mReserveFlag) Then GoTo BEFORE_EXIT
   End If
   
   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   rowCount = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT"))
   
   Set cls = New clsPipeData
   Call cls.init(gSaSc, ColumnPipe, rowCount, GCOL.C_COUNT, rcode)
   
   Call cls.SetValue(GCOL.C_REF_TYPE, "REF_TYPE")
   Call cls.SetValue(GCOL.C_DOC_NO, "DOC_NO")
   Call cls.SetValue(GCOL.C_DOC_REQ_TYPE, "REQ_DOC_TYPE")
   Call cls.SetValue(GCOL.C_DOC_DATE, "DOC_DATE")
   Call cls.SetValue(GCOL.C_PAYEE, "PAYEE")
   Call cls.SetValue(GCOL.C_DOC_AMT, "DOC_AMT")
   Call cls.SetValue(GCOL.C_PV_ID, "PV_ID")
   Call cls.SetValue(GCOL.C_F128_ID, "F128_ID")
   Call cls.SetValue(GCOL.C_E6_F128_ID, "E6_F128_ID")
   Call cls.SetValue(GCOL.C_E10_F128_ID, "E10_F128_ID")
   Call cls.SetValue(GCOL.C_RESERVE_ID, "RESERVE_ID")
   Call cls.SetValue(GCOL.C_PV_TYPE, "PV_TYPE")
   Call cls.SetValue(GCOL.C_ORG_CENTER_FLAG, "ORG_CENTER_FLAG")
   
   ReDim pData(GCOL.C_COUNT) As String
   
   For i = 0 To rowCount - 1
      pData(GCOL.C_REF_TYPE) = cls.GetValue(GCOL.C_REF_TYPE)
      pData(GCOL.C_DOC_NO) = cls.GetValue(GCOL.C_DOC_NO)
      pData(GCOL.C_DOC_DATE) = ThaiDate(cls.GetValue(GCOL.C_DOC_DATE))
      pData(GCOL.C_PAYEE) = cls.GetValue(GCOL.C_PAYEE)
      pData(GCOL.C_DOC_AMT) = Format_Number(cls.GetValue(GCOL.C_DOC_AMT))
      pData(GCOL.C_PV_ID) = cls.GetValue(GCOL.C_PV_ID)
      pData(GCOL.C_F128_ID) = cls.GetValue(GCOL.C_F128_ID)
      pData(GCOL.C_E6_F128_ID) = cls.GetValue(GCOL.C_E6_F128_ID)
      pData(GCOL.C_E10_F128_ID) = cls.GetValue(GCOL.C_E10_F128_ID)
      pData(GCOL.C_DOC_REQ_TYPE) = cls.GetValue(GCOL.C_DOC_REQ_TYPE)
      pData(GCOL.C_RESERVE_ID) = cls.GetValue(GCOL.C_RESERVE_ID)
      pData(GCOL.C_PV_TYPE) = cls.GetValue(GCOL.C_PV_TYPE)
      pData(GCOL.C_ORG_CENTER_FLAG) = cls.GetValue(GCOL.C_ORG_CENTER_FLAG)
      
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

   If mskOrgCode.text <> gConstOrgAddressFormat Then
   
      If gUser.ORG_CENTER = "Y" Then
         If Not GetOrg_Acc(mCOrg, mskOrgCode, ONLY_CENTER_ORG) Then
            mLock.UnlockUI
            If mskOrgCode.Visible And mskOrgCode.Enabled Then
               mskOrgCode.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      Else
         If Not GetOrg_Acc(mCOrg, mskOrgCode, ONLY_NOT_CENTER_ORG) Then
            mLock.UnlockUI
            If mskOrgCode.Visible And mskOrgCode.Enabled Then
               mskOrgCode.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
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
   
   If Not AccValidate_TextBox_FromTo(txtAmtFr, txtAmtTo, , , False, False, TextBoxStyle_Number, WhichError) Then
      Select Case WhichError
         Case Enum_ErrorType.ERR_TYPE_FROM
            If txtAmtFr.Visible And txtAmtFr.Enabled Then
               txtAmtFr.SetFocus
            End If
         Case Enum_ErrorType.ERR_TYPE_TO
            If txtAmtTo.Visible And txtAmtTo.Enabled Then
               txtAmtTo.SetFocus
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

'   For Each ctl In Me.Controls
'      If ctl.Enabled And Not ctl.Name = "mskOrgCode" Then
'         If TypeOf ctl Is SmartTextBox Then
'            ctl.text = ""
'         ElseIf TypeOf ctl Is MaskEdBox Then
'            ctl.text = gConstMskDate
'         End If
'      End If
'   Next ctl

   If gUser.ORG_CENTER = "Y" Then
      mskOrgCode.text = gConstOrgAddressFormat
      mCOrg.ORG_ID = gUser.ORG_ID
      txtOrgName.text = ""
   End If
   
   txtDocNo.text = ""
   
   mskDate(0).text = gConstMskDate
   mskDate(1).text = gConstMskDate
   
   txtPayee.text = ""
   
   txtAmtFr.text = ""
   txtAmtTo.text = ""
   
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
   Call SetSmartTextBoxProperty(txtPayee, TabIndex, , , gMaxLengthName)
   
   Call SetCtrlProperty(mskDate(IDX.I_FR), TabIndex)
   Call SetCtrlProperty(cmdCalen(IDX.I_FR), TabIndex)
   
   Call SetCtrlProperty(mskDate(IDX.I_TO), TabIndex)
   Call SetCtrlProperty(cmdCalen(IDX.I_TO), TabIndex)
   
   Call SetSmartTextBoxProperty(txtAmtFr, TabIndex, , TextBoxStyle_Number)
   Call SetSmartTextBoxProperty(txtAmtTo, TabIndex, , TextBoxStyle_Number)
   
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
Dim sRefDocType As String
Dim sRefDocNO As String
Dim sRefDocID As String
Dim sRefDocAmt As String
Dim sDocReqType As String
Dim sReserveID As String
Dim sPVType As String

   sRefDocType = IIf(mCArray(grdData.RowIndex(grdData.row), GCOL.C_REF_TYPE) = gREF_DOC_TYPE_TEXT_F128, gREF_DOC_TYPE_F128, gREF_DOC_TYPE_PV)
   sRefDocNO = mCArray(grdData.RowIndex(grdData.row), GCOL.C_DOC_NO)
   
   If sRefDocType = gREF_DOC_TYPE_PV Then
      sRefDocID = mCArray(grdData.RowIndex(grdData.row), GCOL.C_PV_ID)
   ElseIf sRefDocType = gREF_DOC_TYPE_F128 Then
      If mCArray(grdData.RowIndex(grdData.row), GCOL.C_DOC_REQ_TYPE) = gDOC_REQ_TYPE_A1 Then
         sRefDocID = mCArray(grdData.RowIndex(grdData.row), GCOL.C_F128_ID)
      ElseIf mCArray(grdData.RowIndex(grdData.row), GCOL.C_E6_F128_ID) = gDOC_REQ_TYPE_E6 Then
         sRefDocID = mCArray(grdData.RowIndex(grdData.row), GCOL.C_E6_F128_ID)
      ElseIf mCArray(grdData.RowIndex(grdData.row), GCOL.C_E10_F128_ID) = gDOC_REQ_TYPE_E10 Then
         sRefDocID = mCArray(grdData.RowIndex(grdData.row), GCOL.C_E10_F128_ID)
      End If
   End If
   
   sPVType = mCArray(grdData.RowIndex(grdData.row), GCOL.C_PV_TYPE)
   
   sDocReqType = mCArray(grdData.RowIndex(grdData.row), GCOL.C_DOC_REQ_TYPE)
   sReserveID = mCArray(grdData.RowIndex(grdData.row), GCOL.C_RESERVE_ID)
   sRefDocAmt = UnFormat_Number(mCArray(grdData.RowIndex(grdData.row), GCOL.C_DOC_AMT))
   mRefDocDate = DateDMY2YMD(mCArray(grdData.RowIndex(grdData.row), GCOL.C_DOC_DATE))
   mPayType = "N"
   
   mRefDocID = sRefDocID
   mRefDocNo = sRefDocNO
   mRefDocType = sRefDocType
   mRefDocAmt = sRefDocAmt
   mDocReqType = sDocReqType
   mReserveID = sReserveID
   mPVType = sPVType
   mOrgCenterFlag = mCArray(grdData.row, GCOL.C_ORG_CENTER_FLAG)
   
   mOrgCode = mskOrgCode.text
   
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

Private Sub mskDate_Change(index As Integer)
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

Private Sub mskDate_GotFocus(index As Integer)
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskDate(index))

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

Private Sub cmdCalen_Click(index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClickCalendar(mskDate(index))
   If Not mLock Is Nothing Then mLock.UnlockUI
   If mskDate(index).Enabled Then mskDate(index).SetFocus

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
   Set frmACCS141 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAmtFr_Change()
On Error GoTo ErrHandle

   MainMode = Initial
   Call ClearGrid
   Call SetLocalMode(MainMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAmtFr_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAmtTo_Change()
On Error GoTo ErrHandle

   MainMode = Initial
   Call ClearGrid
   Call SetLocalMode(MainMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAmtTo_Click")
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

Private Sub txtPayee_Change()
On Error GoTo ErrHandle

   MainMode = Initial
   Call ClearGrid
   Call SetLocalMode(MainMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPayee_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
