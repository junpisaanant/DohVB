VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS140 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาข้อมูลใบสั่งซื้อ/ใบสั่งจ้าง (พ.1-28) [ACCS140]"
   ClientHeight    =   6585
   ClientLeft      =   45
   ClientTop       =   540
   ClientWidth     =   9105
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6585
   ScaleWidth      =   9105
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   120
      TabIndex        =   15
      Top             =   6180
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   7755
      TabIndex        =   16
      Top             =   6180
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   6160
      Left            =   90
      TabIndex        =   0
      Top             =   0
      Width           =   9000
      Begin VB.Frame Frame1 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   2205
         Left            =   0
         TabIndex        =   10
         Top             =   100
         Width           =   8985
         Begin VB.CommandButton cmdSrhCus 
            Caption         =   "..."
            Height          =   315
            Left            =   2535
            TabIndex        =   26
            Top             =   990
            Width           =   375
         End
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   315
            Left            =   2535
            TabIndex        =   2
            Top             =   630
            Width           =   375
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   375
            Left            =   7500
            TabIndex        =   13
            Top             =   270
            Width           =   1335
         End
         Begin VB.CommandButton cmdCalen 
            Height          =   315
            Index           =   1
            Left            =   5180
            Picture         =   "frmACCS140.frx":0000
            Style           =   1  'Graphical
            TabIndex        =   8
            Top             =   1350
            Width           =   375
         End
         Begin VB.CommandButton cmdCalen 
            Height          =   315
            Index           =   0
            Left            =   2955
            Picture         =   "frmACCS140.frx":0700
            Style           =   1  'Graphical
            TabIndex        =   6
            Top             =   1350
            Width           =   375
         End
         Begin VB.CommandButton cmdClearCon 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   375
            Left            =   7500
            TabIndex        =   14
            Top             =   660
            Width           =   1335
         End
         Begin EMS.SmartTextBox txtDocNo 
            Height          =   315
            Left            =   4000
            TabIndex        =   4
            Top             =   270
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            MaxLength       =   20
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
            Left            =   1785
            TabIndex        =   5
            Top             =   1350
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
            Left            =   4000
            TabIndex        =   7
            Top             =   1350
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
            Left            =   2955
            TabIndex        =   3
            Top             =   630
            Width           =   4260
            _ExtentX        =   7514
            _ExtentY        =   556
            BackColor       =   14737632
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
         Begin MSMask.MaskEdBox mskOrgCode 
            Height          =   315
            Left            =   1785
            TabIndex        =   1
            Top             =   630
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
            Left            =   1785
            TabIndex        =   11
            Top             =   1710
            Width           =   1575
            _ExtentX        =   2778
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
            Left            =   4000
            TabIndex        =   12
            Top             =   1740
            Width           =   1575
            _ExtentX        =   2778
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
         Begin EMS.SmartTextBox txtSupplierName 
            Height          =   315
            Left            =   2955
            TabIndex        =   24
            TabStop         =   0   'False
            Top             =   990
            Width           =   4260
            _ExtentX        =   7514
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
         Begin EMS.SmartTextBox txtSupplierCode 
            Height          =   315
            Left            =   1785
            TabIndex        =   9
            Top             =   990
            Width           =   720
            _ExtentX        =   1270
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
         Begin EMS.SmartTextBox txtBudgetYear 
            Height          =   315
            Left            =   1785
            TabIndex        =   27
            Top             =   270
            Width           =   735
            _ExtentX        =   1296
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            InputStyle      =   1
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
         Begin VB.Label lblBudgetYear 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ปีงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   820
            TabIndex        =   28
            Top             =   330
            Width           =   870
         End
         Begin VB.Label lblCus 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ขาย"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1315
            TabIndex        =   25
            Top             =   1050
            Width           =   375
         End
         Begin VB.Label lblOrg 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หน่วยงาน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1000
            TabIndex        =   22
            Top             =   690
            Width           =   690
         End
         Begin VB.Label lblF128No 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่ พ.1-28"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3040
            TabIndex        =   21
            Top             =   330
            Width           =   870
         End
         Begin VB.Label lblDocDateTo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3730
            TabIndex        =   20
            Top             =   1410
            Width           =   180
         End
         Begin VB.Label lblDocDateFr 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ พ.1-28"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   865
            TabIndex        =   19
            Top             =   1410
            Width           =   825
         End
         Begin VB.Label lblAmtFr 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวนเงิน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   930
            TabIndex        =   18
            Top             =   1800
            Width           =   765
         End
         Begin VB.Label lblAmtTo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3730
            TabIndex        =   17
            Top             =   1800
            Width           =   180
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   3735
         Left            =   0
         TabIndex        =   23
         Top             =   2355
         Width           =   8970
         _ExtentX        =   15822
         _ExtentY        =   6588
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
         FormatStyle(1)  =   "frmACCS140.frx":0E00
         FormatStyle(2)  =   "frmACCS140.frx":0F5C
         FormatStyle(3)  =   "frmACCS140.frx":100C
         FormatStyle(4)  =   "frmACCS140.frx":10C0
         FormatStyle(5)  =   "frmACCS140.frx":1198
         FormatStyle(6)  =   "frmACCS140.frx":1250
         ImageCount      =   0
         PrinterProperties=   "frmACCS140.frx":1330
      End
   End
End
Attribute VB_Name = "frmACCS140"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS140"
Private Const SCREEN_ID = "ACCS140"
Private Const TITLE_NAME = "ค้นหาข้อมูลใบสั่งซื้อ/ใบสั่งจ้าง (พ.1-28)"

Private Const RESERVE_FLAG_S = "S" ' Inc E11 data in LstForDebitMoney

Private Enum COL
   C_CHECK_BOX = 0
   C_REF_TYPE
   C_DOC_DATE
   C_DOC_NO_DISP
   C_PAYEE
   C_DOC_AMT_DISP
   C_DOC_REQ_TYPE
   'Hidden Field
   C_DOC_NO
   C_PV_ID
   C_F128_ID
   C_E6_F128_ID
   C_E10_F128_ID
   C_E11_F128_1_ID
   C_E11_F109_ID
   C_E11_F128_ID
   C_RESERVE_ID
   C_DEBIT_ID
   C_DEBIT_DATE
   C_ORG_CENTER_FLAG
   C_PAY_PERIOD_NO
   C_PAY_TYPE
   C_DOC_AMT
   C_PAY_TYPE_P_AMT
   C_F128_1_PAY_AMT
   C_MAP_ACC_CODE
   C_BUDGET_YEAR
   C_COUNT
End Enum

Private Enum COLDEL
   C_DEBIT_ID = 0
   C_PAY_PERIOD_NO
   C_DOC_NO
   C_DOC_DATE
   C_PAYEE
   C_TOTAL_AMT
   C_NO
   C_REQ_TYPE
   C_F128_ID
   C_E6_F128_ID
   C_E10_F128_ID
   C_E11_F128_1_ID
   C_E11_F109_ID
   C_E11_F128_ID
   C_DEBIT_DATE
   C_DEBIT_AMT
   C_COUNT
End Enum

Private Enum COL_REFDOC
   C_REF_DOC_TYPE
   C_REF_DOC_NO
   C_REF_DOC_NO_TYPE_P
   C_REF_DOC_ID
   C_REF_E11_F109_ID
   C_REF_E11_F128_ID
   C_ORG_CODE
   C_DOC_REQ_TYPE
   C_REF_DOC_AMT
   C_RESERVE_ID
   C_PAYEE
   C_REF_DOC_DATE
   C_PAY_PERIOD_NO
   C_PAY_TYPE
   C_PAY_TYPE_P_AMT
   C_F128_1_PAY_AMT
   C_DEBIT_ID
   C_DEBIT_DATE
   C_ORG_CENTER_FLAG
   C_MAP_ACC_CODE
   C_BUDGET_YEAR
   C_COUNT
End Enum

Private mCGridEX As CGridEX
Private mCArray As CgrdArray

Private MainMode As Enum_ScrMode

Dim mSelected As Boolean

Private mPayEE As String
Private mOrgCode As String
Private mRefDocType As String
Private mRefDocNo As String
Private mRefDocID As String
Private mRef109ID As String  ' E11
Private mRef128ID As String  ' E11
Private mRefDocAmt As String
Private mDocReqType As String
Private mReserveID As String
Private mRefDocDate As String
Private mBudgetYear As String
Private mOrgCenterFlag As String

Private mPayPeriodNo As String
Private mPayTypePAmt As String
Private mPayType As String

Private mOrgID As String
Private mOrgFullCode As String
Private mOrgName As String

Private mFromPV As Boolean
Private blckOrg As Boolean
Private mPvID As String

Private mMainA1_F128 As Integer
Private mMainE6_F128 As Integer
Private mMainE10_F128 As Integer

Private mMainDebitID_ColPos As Integer
Private mMainPayee_ColPos As Integer
Private mMainMapACCCode_ColPos As Integer
Private mMainBudgetYear_ColPos As Integer

Private mDebitID As String
Private mDebitDate As String

Private tmpArray As CgrdArray
Private tmpArrayDel As CgrdArray

Private mCOrg As clsOrg

Private mRefDocData As clsDebitRefDoc
Private mDialogResult As VbMsgBoxResult

Private mMultiSelect As Boolean
Private mProcessCheckBox As Boolean
Private mCArrayRefDoc As CgrdArray
Private mData() As String
Private mTmpData() As String

Public Property Let P_LOCK_ORG(lck_org As Boolean)
   blckOrg = lck_org
End Property

Public Property Let P_FROM_PV(sFromPV As Boolean)
   mFromPV = sFromPV
End Property

Public Property Let P_PV_ID(P_PV_ID As String)
   mPvID = P_PV_ID
End Property

Public Property Let P_ORG_FULLCODE(P_ORG_FULLCODE As String)
   mOrgFullCode = P_ORG_FULLCODE
End Property

Public Property Let P_ORG_NAME(P_ORG_NAME As String)
   mOrgName = P_ORG_NAME
End Property

Public Property Let P_ORG_ID(P_ORG_ID As String)
   mOrgID = P_ORG_ID
End Property

Public Property Let P_BUDGET_YEAR(sBudgetYear As String)
   mBudgetYear = sBudgetYear
End Property

Public Property Let P_MAIN_ARRAY(sCArray As CgrdArray)
   Set tmpArray = sCArray
End Property

Public Property Let P_DEL_ARRAY(sCArray As CgrdArray)
On Error GoTo ErrHandle

   If Not CloneCGridArray(sCArray, tmpArrayDel) Then GoTo BEFORE_EXIT
   
BEFORE_EXIT:
     Exit Property
ErrHandle:
     Call gErrhandler.LogError(MODULE_NAME, "PropLet_P_DEL_ARRAY")
     Err.Raise gErrhandler.LastErrNo, "PropLet_P_DEL_ARRAY", gErrhandler.LastErrMsg
End Property

Public Property Let P_CONST_DEBIT_ID_COLUMN_NO(pCol As Integer)
   mMainDebitID_ColPos = pCol
End Property

Public Property Let P_CONST_PAYEE_COLUMN_NO(pCol As Integer)
   mMainPayee_ColPos = pCol
End Property

Public Property Let P_CONST_MAP_ACC_CODE_COLUMN_NO(pCol As Integer)
   mMainMapACCCode_ColPos = pCol
End Property

Public Property Let P_CONST_BUDGET_YEAR_COLUMN_NO(pCol As Integer)
   mMainBudgetYear_ColPos = pCol
End Property

'ข้อมูลทุกเกี่ยวกับการหักเงิน ถูกเก็บไว้ใน Class clsDebitRefDoc
Public Property Get P_DEBIT_REF_DOC() As clsDebitRefDoc
   Set P_DEBIT_REF_DOC = mRefDocData
End Property

Public Property Get P_ORG_CODE() As String
   P_ORG_CODE = mOrgCode
End Property

Public Property Let P_ORG_CODE(sOrgCode As String)
   mOrgCode = sOrgCode
End Property

Public Property Get P_DIALOG_RESULT() As VbMsgBoxResult
   P_DIALOG_RESULT = mDialogResult
End Property

Public Function P_CONST_COL_POS(A1_F128 As Integer, E6_F128 As Integer, E10_F128 As Integer)
   mMainA1_F128 = A1_F128
   mMainE6_F128 = E6_F128
   mMainE10_F128 = E10_F128
End Function

Public Property Let P_MULTI_SELECT(value As Boolean)
   mMultiSelect = value
End Property

Public Property Get P_CARRAY_REF_DOC() As CgrdArray
   Set P_CARRAY_REF_DOC = mCArrayRefDoc
End Property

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

Private Sub DoExit()
On Error GoTo ErrHandle

   Me.Hide

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub InitCtrlProperty()
On Error GoTo ErrHandle
Dim tabIndex As Integer

   Call SetSmartTextBoxProperty(txtBudgetYear, tabIndex, True, eNumberOnly, gMaxLengthBudgetYear)
   Call SetSmartTextBoxProperty(txtDocNo, tabIndex)

   Call SetCtrlProperty(mskOrgCode, tabIndex)
   Call SetCtrlProperty(cmdFind, tabIndex)
   Call SetSmartTextBoxProperty(txtOrgName, tabIndex, True)
      
   Call SetSmartTextBoxProperty(txtSupplierCode, tabIndex, , , gMaxLengthSupplierCode)
   Call SetCtrlProperty(cmdSrhCus, tabIndex)
   Call SetSmartTextBoxProperty(txtSupplierName, tabIndex, True)
   
   Call SetCtrlProperty(mskDate(IDX.I_FR), tabIndex)
   Call SetCtrlProperty(cmdCalen(IDX.I_FR), tabIndex)
   Call SetCtrlProperty(mskDate(IDX.I_TO), tabIndex)
   Call SetCtrlProperty(cmdCalen(IDX.I_TO), tabIndex)
      
   Call SetCtrlProperty(txtAmtFr, tabIndex)
   Call SetCtrlProperty(txtAmtTo, tabIndex)
   
   Call SetCtrlProperty(cmdSearch, tabIndex)
   Call SetCtrlProperty(cmdClearCon, tabIndex)
   Call SetCtrlProperty(grdData, tabIndex)
   Call SetCtrlProperty(cmdChoose, tabIndex)
   Call SetCtrlProperty(cmdExit, tabIndex)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitCtrlProperty")
   Err.Raise gErrhandler.LastErrNo, "InitCtrlProperty", gErrhandler.LastErrMsg
End Sub

Private Function ListSupplier() As Boolean
On Error GoTo ErrHandle

   Dim sServiceName As String
   Dim lngSin As Long
   Dim lngSout As Long
   
   ListSupplier = False

   sServiceName = "A1_LstSupplier"
   
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", mCOrg.ORG_ID) Then GoTo BEFORE_EXIT
   
   If txtSupplierCode.text <> "" Then
      If Not SASDAddVar(gSaSc, lngSin, "SUPPLIER_CODE", Trim$(txtSupplierCode.text)) Then GoTo BEFORE_EXIT
   End If
   
   If Not modUtil.CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout, , , , "ผู้ขาย") Then GoTo BEFORE_EXIT
   
   txtSupplierCode.text = GetParam(SASDGetValue(gSaSc, lngSout, "SUPPLIER_CODE"), 1, False)
   txtSupplierCode.tag = GetParam(SASDGetValue(gSaSc, lngSout, "SUPPLIER_ID"), 1, False)
   txtSupplierName.text = GetParam(SASDGetValue(gSaSc, lngSout, "SUPPLIER_NAME"), 1, False)

   ListSupplier = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ListSupplier")
   Err.Raise gErrhandler.LastErrNo, "ListSupplier", gErrhandler.LastErrMsg
End Function

Private Function LoadData() As Boolean
   On Error GoTo ErrHandle
   Dim lngSin As Long
   Dim lngSout As Long
   Dim Rowcount As Long
   Dim pData() As String
   Dim sServiceName As String
   Dim i As Long

   Dim sDocNo As String
   Dim sDocDateFr As String
   Dim sDocDateTo As String
   Dim sTotalAmtFr As String
   Dim sTotalAmtTo As String
   Dim sBudgetYear As String

   Dim cls As clsPipeData

   LoadData = False
   mCArray.Clear
   mCGridEX.Rebind

   sServiceName = "A1_LstForDebitMoney"
   
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   sDocNo = Trim$(txtDocNo.text)
   sDocDateFr = Trim$(DateDMY2YMD(mskDate(IDX.I_FR).text))
   sDocDateTo = Trim$(DateDMY2YMD(mskDate(IDX.I_TO).text))
   sTotalAmtFr = UnFormat_Number(txtAmtFr.text)
   sTotalAmtTo = UnFormat_Number(txtAmtTo.text)
   sBudgetYear = Trim$(txtBudgetYear.text)

   If Not SASDAddVar(gSaSc, lngSin, "SRH_OPTION", gSRH_F128) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", mCOrg.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_YEAR", sBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "RESERVE_FLAG", RESERVE_FLAG_S) Then GoTo BEFORE_EXIT
   
   If Not sDocNo = "" Then If Not SASDAddVar(gSaSc, lngSin, "DOC_NO", sDocNo) Then GoTo BEFORE_EXIT
     
   If sDocDateFr <> "" Then
      If Not SASDAddVar(gSaSc, lngSin, "DOC_DATE_FR", sDocDateFr) Then GoTo BEFORE_EXIT
   End If
   
   If sDocDateTo <> "" Then
      If Not SASDAddVar(gSaSc, lngSin, "DOC_DATE_TO", sDocDateTo) Then GoTo BEFORE_EXIT
   End If
   
   If Not sTotalAmtFr <= 0 Then
      If Not SASDAddVar(gSaSc, lngSin, "TOTAL_AMT_FR", sTotalAmtFr) Then GoTo BEFORE_EXIT
   End If
   
   If Not sTotalAmtTo <= 0 Then
      If Not SASDAddVar(gSaSc, lngSin, "TOTAL_AMT_TO", sTotalAmtTo) Then GoTo BEFORE_EXIT
   End If
   
   If Not txtSupplierCode.tag = "" Then
      If Not SASDAddVar(gSaSc, lngSin, "SUPPLIER_ID", txtSupplierCode.tag) Then GoTo BEFORE_EXIT
   End If
   
   If mPvID <> "" Then
      If Not SASDAddVar(gSaSc, lngSin, "PV_ID", mPvID) Then GoTo BEFORE_EXIT
   End If
   
   If mFromPV Then
      If Not SASDAddVar(gSaSc, lngSin, "SERVICE_OPTION", "P") Then GoTo BEFORE_EXIT
   End If
   
   If Not modUtil.CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
'   If Not tmpArrayDel Is Nothing Then
'      If tmpArrayDel.ItemCount <= 0 Then
'         If Not SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT
'      Else
'         If Not SASDShow_Return_Get(gSaSc, lngSout, , , False) Then GoTo INSERT_DEL
'      End If
'   Else
'      If Not SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT
'   End If
   If Not SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT
    
   Rowcount = val(SASDGetValue(gSaSc, lngSout, "ROW_COUNT"))
   
   Set cls = New clsPipeData
   With cls
   
      Call .init(gSaSc, columnpipe, Rowcount, COL.C_COUNT, lngSout)
   
      Call .SetValue(COL.C_REF_TYPE, "REF_TYPE")
      Call .SetValue(COL.C_DOC_NO, "DOC_NO")
      Call .SetValue(COL.C_DOC_DATE, "DOC_DATE")
      Call .SetValue(COL.C_PAYEE, "PAYEE")
      Call .SetValue(COL.C_DOC_AMT, "DOC_AMT")
      Call .SetValue(COL.C_DOC_REQ_TYPE, "REQ_DOC_TYPE")
      Call .SetValue(COL.C_PV_ID, "PV_ID")
      Call .SetValue(COL.C_F128_ID, "F128_ID")
      Call .SetValue(COL.C_E6_F128_ID, "E6_F128_ID")
      Call .SetValue(COL.C_E10_F128_ID, "E10_F128_ID")
      Call .SetValue(COL.C_E11_F128_1_ID, "E11_F128_1_ID")
      Call .SetValue(COL.C_E11_F109_ID, "E11_F109_ID")
      Call .SetValue(COL.C_E11_F128_ID, "E11_F128_ID")
      Call .SetValue(COL.C_RESERVE_ID, "RESERVE_ID")
      Call .SetValue(COL.C_ORG_CENTER_FLAG, "ORG_CENTER_FLAG")
      Call .SetValue(COL.C_PAY_PERIOD_NO, "PAY_PERIOD_NO")
      Call .SetValue(COL.C_PAY_TYPE, "PAY_TYPE")
      Call .SetValue(COL.C_PAY_TYPE_P_AMT, "PAY_TYPE_P_AMT")
      Call .SetValue(COL.C_F128_1_PAY_AMT, "F128_1_PAY_AMT")
      Call .SetValue(COL.C_DEBIT_ID, "DEBIT_ID")
      Call .SetValue(COL.C_DEBIT_DATE, "DEBIT_DATE")
      Call .SetValue(COL.C_MAP_ACC_CODE, "MAP_ACC_CODE")
      Call .SetValue(COL.C_BUDGET_YEAR, "BUDGET_YEAR")
      ReDim pData(COL.C_COUNT) As String
   
      For i = 0 To Rowcount - 1
         pData(COL.C_REF_TYPE) = .GetValue(COL.C_REF_TYPE)
         pData(COL.C_DOC_NO) = .GetValue(COL.C_DOC_NO)
         pData(COL.C_DOC_DATE) = ThaiDate(.GetValue(COL.C_DOC_DATE))
         pData(COL.C_PAYEE) = .GetValue(COL.C_PAYEE)
         pData(COL.C_DOC_REQ_TYPE) = .GetValue(COL.C_DOC_REQ_TYPE)
         pData(COL.C_PV_ID) = .GetValue(COL.C_PV_ID)
         pData(COL.C_F128_ID) = .GetValue(COL.C_F128_ID)
         pData(COL.C_E6_F128_ID) = .GetValue(COL.C_E6_F128_ID)
         pData(COL.C_E10_F128_ID) = .GetValue(COL.C_E10_F128_ID)
         pData(COL.C_E11_F128_1_ID) = .GetValue(COL.C_E11_F128_1_ID)
         pData(COL.C_E11_F109_ID) = .GetValue(COL.C_E11_F109_ID)
         pData(COL.C_E11_F128_ID) = .GetValue(COL.C_E11_F128_ID)
         pData(COL.C_RESERVE_ID) = .GetValue(COL.C_RESERVE_ID)
         pData(COL.C_ORG_CENTER_FLAG) = .GetValue(COL.C_ORG_CENTER_FLAG)
         pData(COL.C_PAY_PERIOD_NO) = .GetValue(COL.C_PAY_PERIOD_NO)
         pData(COL.C_PAY_TYPE) = .GetValue(COL.C_PAY_TYPE)
         pData(COL.C_F128_1_PAY_AMT) = .GetValue(COL.C_F128_1_PAY_AMT)
         pData(COL.C_DOC_AMT) = .GetValue(COL.C_DOC_AMT)
         pData(COL.C_DOC_AMT_DISP) = Format_Number(pData(COL.C_DOC_AMT))
         pData(COL.C_PAY_TYPE_P_AMT) = .GetValue(COL.C_PAY_TYPE_P_AMT)
      
         '------------------------------------------------------------------
         'About Doc No
         pData(COL.C_DOC_NO_DISP) = pData(COL.C_DOC_NO)
         If pData(COL.C_PAY_TYPE) = CONST_PAY_TYPE_P Then
            pData(COL.C_DOC_NO_DISP) = pData(COL.C_DOC_NO_DISP) & " (งวดที่ " & pData(COL.C_PAY_PERIOD_NO) & ")"
         End If

         'About Amount
         If mFromPV Then
            pData(COL.C_DOC_AMT_DISP) = Format_Number(pData(COL.C_PAY_TYPE_P_AMT))
            pData(COL.C_DOC_AMT) = Format_Number(pData(COL.C_PAY_TYPE_P_AMT))
         Else
            If Not pData(COL.C_DOC_REQ_TYPE) = gDOC_REQ_TYPE_E11 Then
               If pData(COL.C_PAY_TYPE) = CONST_PAY_TYPE_P Then
                  pData(COL.C_DOC_AMT_DISP) = Format_Number(pData(COL.C_PAY_TYPE_P_AMT))
               End If
            Else
               pData(COL.C_DOC_AMT_DISP) = Format_Number(pData(COL.C_F128_1_PAY_AMT))
               'pData(COL.C_DOC_AMT) = Format_Number(pData(COL.C_F128_1_PAY_AMT))
            End If
         End If
      
         pData(COL.C_DEBIT_ID) = .GetValue(COL.C_DEBIT_ID)
         pData(COL.C_DEBIT_DATE) = .GetValue(COL.C_DEBIT_DATE)
         pData(COL.C_MAP_ACC_CODE) = .GetValue(COL.C_MAP_ACC_CODE)
         pData(COL.C_BUDGET_YEAR) = .GetValue(COL.C_BUDGET_YEAR)

         If Not tmpArray Is Nothing Then
            If tmpArray.FindItem(mMainDebitID_ColPos, pData(COL.C_DEBIT_ID)) = 0 Then
               mCArray.Add pData
            End If
         Else
            mCArray.Add pData
         End If
      Next i
   
   End With
   
'INSERT_DEL:
'   If Not tmpArrayDel Is Nothing Then
'      ReDim pData(COL.C_COUNT) As String
'      For i = 1 To tmpArrayDel.ItemCount
'         pData(COL.C_REF_TYPE) = gREF_DOC_TYPE_F128 'เฉพาะกรณี พ.128
'
'         pData(COL.C_DOC_NO) = tmpArrayDel(i, COLDEL.C_DOC_NO)
'         pData(COL.C_DOC_NO_DISP) = tmpArrayDel(i, COLDEL.C_DOC_NO)
'         pData(COL.C_DOC_DATE) = tmpArrayDel(i, COLDEL.C_DOC_DATE)
'         pData(COL.C_PAYEE) = tmpArrayDel(i, COLDEL.C_PAYEE)
'         pData(COL.C_DOC_AMT) = tmpArrayDel(i, COLDEL.C_TOTAL_AMT)
'         pData(COL.C_DOC_REQ_TYPE) = tmpArrayDel(i, COLDEL.C_REQ_TYPE)
'         pData(COL.C_PV_ID) = ""
'         pData(COL.C_F128_ID) = tmpArrayDel(i, COLDEL.C_F128_ID)
'         pData(COL.C_E6_F128_ID) = tmpArrayDel(i, COLDEL.C_E6_F128_ID)
'         pData(COL.C_E10_F128_ID) = tmpArrayDel(i, COLDEL.C_E10_F128_ID)
'         pData(COL.C_E11_F128_1_ID) = tmpArrayDel(i, COLDEL.C_E11_F128_1_ID)
'         pData(COL.C_E11_F109_ID) = tmpArrayDel(i, COLDEL.C_E11_F109_ID)
'         pData(COL.C_E11_F128_ID) = tmpArrayDel(i, COLDEL.C_E11_F128_ID)
'         pData(COL.C_RESERVE_ID) = ""
'         pData(COL.C_ORG_CENTER_FLAG) = ""
'         pData(COL.C_DEBIT_ID) = tmpArrayDel(i, COLDEL.C_DEBIT_ID)
'
'         If mCArray.FindItem(COL.C_DEBIT_ID, pData(COL.C_DEBIT_ID)) = 0 Then
'            mCArray.Add pData
'         End If
'
'      Next i
'   End If
   mCGridEX.Rebind
   
   LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub SetLocalMode(ScrMode As Enum_ScrMode)
On Error GoTo ErrHandle

   Select Case ScrMode
      Case Initial
         grdData.Enabled = False
         cmdChoose.Enabled = False
      Case Ready
         grdData.Enabled = True
         If Not mMultiSelect Then cmdChoose.Enabled = True
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
Dim WhichError As Enum_ErrorType
ValidateData = False
   
   If txtBudgetYear.text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblBudgetYear.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtBudgetYear.Visible = True And txtBudgetYear.Enabled = True Then
         txtBudgetYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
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
         Case Enum_ErrorType.ERR_TYPE_FROM
            If mskDate(IDX.I_FR).Visible And mskDate(IDX.I_FR).Enabled Then
               mskDate(IDX.I_FR).SetFocus
            End If
         Case Enum_ErrorType.ERR_TYPE_TO
            If mskDate(IDX.I_TO).Visible And mskDate(IDX.I_TO).Enabled Then
               mskDate(IDX.I_TO).SetFocus
            End If
      End Select
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_TextBox_FromTo(txtAmtFr, txtAmtTo, lblAmtFr.Caption, lblAmtFr.Caption & "(ถึง)", False, False, TextBoxStyle_Number, WhichError) Then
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
   
   If Not txtSupplierCode.text = "" Then
      If Not ListSupplier Then
         mLock.UnlockUI
         If txtSupplierCode.Enabled And txtSupplierCode.Visible Then
            txtSupplierCode.SetFocus
         End If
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

Private Function ValidateForSearchSupplier() As Boolean
On Error GoTo ErrHandle
   
   ValidateForSearchSupplier = False
   
   If Not AccValidate_Org_Ex(mskOrgCode, txtOrgName, lblOrg.Caption, True, mCOrg) Then
      mLock.UnlockUI
      If mskOrgCode.Enabled And mskOrgCode.Visible Then
         mskOrgCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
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
   
   ValidateForSearchSupplier = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateForSearchSupplier")
   Err.Raise gErrhandler.LastErrNo, "ValidateForSearchSupplier", gErrhandler.LastErrMsg
End Function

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
   
   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditCheckBox, "เลือก", 15, jgexAlignCenter, , , mMultiSelect)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "TYPE", 1, jgexAlignCenter, , , False)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่", 25, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ พ.1-28", 40, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้ขาย", 85, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 25, jgexAlignRight)
   
   m_TotalWidth = 190
   
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, GRID_ROW_HEADER_WIDTH)
   Call mCArray.init(COL.C_COUNT)
   Call mCGridEX.InitObject(grdData, mCArray, , False)

   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True
   grdData.AllowEdit = mMultiSelect

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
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

   Set mCArrayRefDoc = New CgrdArray
   Call mCArrayRefDoc.init(COL_REFDOC.C_COUNT)

   mDialogResult = vbCancel
   
   txtBudgetYear.text = mBudgetYear
   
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
   
   cmdChoose.Enabled = False
   grdData.Enabled = False
   
   If mFromPV Then txtBudgetYear.Enabled = True
   
   txtBudgetYear.text = mBudgetYear
   
   MainMode = Initial
   Call SetLocalMode(MainMode)
   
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

   If Not tmpArray Is Nothing Then Set tmpArray = Nothing
   If Not tmpArrayDel Is Nothing Then Set tmpArrayDel = Nothing

   If Not mRefDocData Is Nothing Then Set mRefDocData = Nothing
   If Not mLock Is Nothing Then Set mLock = Nothing
   If Not mCGridEX Is Nothing Then Set mCGridEX = Nothing
   If Not mCArray Is Nothing Then Set mCArray = Nothing
   If Not frmACCS140 Is Nothing Then Set frmACCS140 = Nothing
   If Not mCArrayRefDoc Is Nothing Then Set mCArrayRefDoc = Nothing
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function SelectData() As Boolean
On Error GoTo ErrHandle
   Dim sRefDocType As String
   Dim sRefDocNO As String
   Dim sRefDocID As String
   Dim sRef109ID As String
   Dim sRef128ID As String
   Dim sRefDocAmt As String
   Dim sDocReqType As String
   Dim sReserveID As String
   Dim sPayee As String
   Dim sDocDate As String

   Dim sTotReserveRemainAmt As String
   Dim iRow As Long
   Dim f As Long

   SelectData = False

   Set mRefDocData = New clsDebitRefDoc
   mCArrayRefDoc.Clear
   If mMultiSelect Then
      For iRow = 1 To mCArray.ItemCount
         If mCArray(iRow, COL.C_CHECK_BOX) = "1" Or mCArray(iRow, COL.C_CHECK_BOX) = "-1" Then
            If tmpArray.ItemCount > 0 Then
               'Validate รายการเดิมเทียบกับรายการใหม่
               If Not ValidateDataSelect(tmpArray, mMainDebitID_ColPos, "DEBIT_ID", iRow) Then GoTo BEFORE_EXIT
               If Not ValidateDataSelect(tmpArray, mMainPayee_ColPos, "PAYEE", iRow) Then GoTo BEFORE_EXIT
               If Not ValidateDataSelect(tmpArray, mMainMapACCCode_ColPos, "MAP_ACC_CODE", iRow) Then GoTo BEFORE_EXIT
               If Not ValidateDataSelect(tmpArray, mMainBudgetYear_ColPos, "BUDGET_YEAR", iRow) Then GoTo BEFORE_EXIT
            End If

            If mCArrayRefDoc.ItemCount > 0 Then
               'Validate รายการใหม่แต่ละรายการ
               If Not ValidateDataSelect(mCArrayRefDoc, COL_REFDOC.C_DEBIT_ID, "DEBIT_ID", iRow) Then GoTo BEFORE_EXIT
               If Not ValidateDataSelect(mCArrayRefDoc, COL_REFDOC.C_PAYEE, "PAYEE", iRow) Then GoTo BEFORE_EXIT
               If Not ValidateDataSelect(mCArrayRefDoc, COL_REFDOC.C_MAP_ACC_CODE, "MAP_ACC_CODE", iRow) Then GoTo BEFORE_EXIT
               If Not ValidateDataSelect(mCArrayRefDoc, COL_REFDOC.C_BUDGET_YEAR, "BUDGET_YEAR", iRow) Then GoTo BEFORE_EXIT
            End If

            SetData (iRow)
            If Not mCArrayRefDoc.Add(mData) Then GoTo BEFORE_EXIT
         End If
      Next iRow
   Else
      iRow = grdData.RowIndex(grdData.row)
      SetData (iRow)
   End If

   SelectData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectData")
   Err.Raise gErrhandler.LastErrNo, "SelectData", gErrhandler.LastErrMsg
End Function

Private Sub SetData(iRow As Integer)
On Error GoTo ErrHandle
   Set mRefDocData = New clsDebitRefDoc

   mRefDocData.REF_DOC_TYPE = mCArray(iRow, COL.C_REF_TYPE)
   mRefDocData.REF_DOC_NO = mCArray(iRow, COL.C_DOC_NO)
   mRefDocData.REF_DOC_NO_TYPE_P = mCArray(iRow, COL.C_DOC_NO_DISP)

   If mRefDocData.REF_DOC_TYPE = gREF_DOC_TYPE_PV Then
      mRefDocData.REF_DOC_ID = mCArray(iRow, COL.C_PV_ID)
   ElseIf mRefDocData.REF_DOC_TYPE = gREF_DOC_TYPE_F128 Then
      If mCArray(iRow, COL.C_DOC_REQ_TYPE) = gDOC_REQ_TYPE_A1 Then
         mRefDocData.REF_DOC_ID = mCArray(iRow, COL.C_F128_ID)
      ElseIf mCArray(iRow, COL.C_DOC_REQ_TYPE) = gDOC_REQ_TYPE_E6 Then
         mRefDocData.REF_DOC_ID = mCArray(iRow, COL.C_E6_F128_ID)
      ElseIf mCArray(iRow, COL.C_DOC_REQ_TYPE) = gDOC_REQ_TYPE_E10 Then
         mRefDocData.REF_DOC_ID = mCArray(iRow, COL.C_E10_F128_ID)
      ElseIf mCArray(iRow, COL.C_DOC_REQ_TYPE) = gDOC_REQ_TYPE_E11 Then
         mRefDocData.REF_DOC_ID = mCArray(iRow, COL.C_E11_F128_1_ID)
         mRefDocData.REF_E11_F109_ID = mCArray(iRow, COL.C_E11_F109_ID)
         mRefDocData.REF_E11_F128_ID = mCArray(iRow, COL.C_E11_F128_ID)
      End If
   End If

   mRefDocData.Org_Code = mskOrgCode.text
   mRefDocData.DOC_REQ_TYPE = mCArray(iRow, COL.C_DOC_REQ_TYPE)
   mRefDocData.REF_DOC_AMT = UnFormat_Number(mCArray(iRow, COL.C_DOC_AMT))
   mRefDocData.RESERVE_ID = mCArray(iRow, COL.C_RESERVE_ID)
   mRefDocData.PAYEE = mCArray(iRow, COL.C_PAYEE)
   mRefDocData.REF_DOC_DATE = DateDMY2YMD(mCArray(iRow, COL.C_DOC_DATE))

   mRefDocData.PAY_PERIOD_NO = mCArray(iRow, COL.C_PAY_PERIOD_NO)
   mRefDocData.PAY_TYPE = mCArray(iRow, COL.C_PAY_TYPE)
   mRefDocData.PAY_TYPE_P_AMT = mCArray(iRow, COL.C_PAY_TYPE_P_AMT)

   mRefDocData.F128_1_PAY_AMT = mCArray(iRow, COL.C_F128_1_PAY_AMT)

   mRefDocData.DEBID_ID = mCArray(iRow, COL.C_DEBIT_ID)
   mRefDocData.DEBIT_DATE = mCArray(iRow, COL.C_DEBIT_DATE)

   mOrgCenterFlag = mCArray(iRow, COL.C_ORG_CENTER_FLAG)
   mRefDocData.MAP_ACC_CODE = mCArray(iRow, COL.C_MAP_ACC_CODE)
   mRefDocData.BUDGET_YEAR = mCArray(iRow, COL.C_BUDGET_YEAR)
   
      'เพื่อไม่ให้กระทบกับของเก่า จึงทิ้งส่วนที่ ต้อง Passing ทาง Class's Property
   '   mOrgCode = mRefDocData.ORG_CODE
   '   mDocReqType = mRefDocData.DOC_REQ_TYPE
   '   mRefDocAmt = mRefDocData.REF_DOC_AMT
   '   mReserveID = mRefDocData.RESERVE_ID
   '
   '   mRefDocDate = mRefDocData.REF_DOC_DATE
   '   mPayPeriodNo = mRefDocData.PAY_PERIOD_NO
   '   mPayType = mRefDocData.PAY_TYPE
   '   mPayTypePAmt = mRefDocData.PAY_TYPE_P_AMT
   '
   '   mPayee = mRefDocData.PAYEE
   '   mDocReqType = mRefDocData.DOC_REQ_TYPE
   '   mRefDocID = mRefDocData.REF_DOC_ID
   '   mRefDocNo = mRefDocData.REF_DOC_NO
   '   mRefDocAmt = mRefDocData.REF_DOC_AMT
   '   mRefDocDate = mRefDocData.REF_DOC_DATE
   '   mDebitID = mRefDocData.DEBID_ID
   '   mDebitDate = mRefDocData.DEBIT_DATE
   '   mPayPeriodNo = mRefDocData.PAY_PERIOD_NO

   ReDim mData(COL_REFDOC.C_COUNT) As String
   mData(COL_REFDOC.C_REF_DOC_TYPE) = mRefDocData.REF_DOC_TYPE
   mData(COL_REFDOC.C_REF_DOC_NO) = mRefDocData.REF_DOC_NO
   mData(COL_REFDOC.C_REF_DOC_NO_TYPE_P) = mRefDocData.REF_DOC_NO_TYPE_P
   mData(COL_REFDOC.C_REF_DOC_ID) = mRefDocData.REF_DOC_ID
   mData(COL_REFDOC.C_REF_E11_F109_ID) = mRefDocData.REF_E11_F109_ID
   mData(COL_REFDOC.C_REF_E11_F128_ID) = mRefDocData.REF_E11_F128_ID
   mData(COL_REFDOC.C_ORG_CODE) = mRefDocData.Org_Code
   mData(COL_REFDOC.C_DOC_REQ_TYPE) = mRefDocData.DOC_REQ_TYPE
   mData(COL_REFDOC.C_REF_DOC_AMT) = mRefDocData.REF_DOC_AMT
   mData(COL_REFDOC.C_RESERVE_ID) = mRefDocData.RESERVE_ID
   mData(COL_REFDOC.C_PAYEE) = mRefDocData.PAYEE
   mData(COL_REFDOC.C_REF_DOC_DATE) = mRefDocData.REF_DOC_DATE
   mData(COL_REFDOC.C_PAY_PERIOD_NO) = mRefDocData.PAY_PERIOD_NO
   mData(COL_REFDOC.C_PAY_TYPE) = mRefDocData.PAY_TYPE
   mData(COL_REFDOC.C_PAY_TYPE_P_AMT) = mRefDocData.PAY_TYPE_P_AMT
   mData(COL_REFDOC.C_F128_1_PAY_AMT) = mRefDocData.F128_1_PAY_AMT
   mData(COL_REFDOC.C_DEBIT_ID) = mRefDocData.DEBID_ID
   mData(COL_REFDOC.C_DEBIT_DATE) = mRefDocData.DEBIT_DATE
   mData(COL_REFDOC.C_ORG_CENTER_FLAG) = mCArray(iRow, COL.C_ORG_CENTER_FLAG)
   mData(COL_REFDOC.C_MAP_ACC_CODE) = mRefDocData.MAP_ACC_CODE
   mData(COL_REFDOC.C_BUDGET_YEAR) = mRefDocData.BUDGET_YEAR
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetData")
   Err.Raise gErrhandler.LastErrNo, "SetData", gErrhandler.LastErrMsg
End Sub

Private Sub cmdCalen_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClickCalendar(mskDate(Index))
   If Not mLock Is Nothing Then mLock.UnlockUI
   mLock.UnlockUI
   With mskDate(Index)
     If .Visible And .Enabled Then .SetFocus
   End With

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

Private Sub cmdChoose_Click()
On Error GoTo ErrHandle
   If Not SelectData Then
      GoTo BEFORE_EXIT
   End If

   mDialogResult = vbOK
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

'##################################################################
'#                                                                #
'#                      CONTROL EVENT ZONE                        #
'#                                                                #
'##################################################################

Private Sub cmdClearCon_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If gUser.ORG_CENTER = "Y" And Not mFromPV Then
      mskOrgCode.text = gConstOrgAddressFormat
      txtOrgName.text = ""
   End If
   
   txtDocNo.text = ""
   
   mskDate(IDX.I_FR).text = gConstMskDate
   mskDate(IDX.I_TO).text = gConstMskDate
   
   txtSupplierCode.text = ""
   txtSupplierName.text = ""
   
   txtAmtFr.text = ""
   txtAmtTo.text = ""
   
   If mFromPV Then txtBudgetYear.text = ""
   
   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
   If mCArray.ItemCount > 0 Then
      cmdChoose.Enabled = True
      grdData.Enabled = True
   Else
      cmdChoose.Enabled = False
      grdData.Enabled = False
   End If
   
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

   If Not OnCmdOrgClick(mskOrgCode, txtOrgName, mCOrg) Then GoTo BEFORE_EXIT

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFind_Click")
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
   
   MainMode = Initial
   Call SetLocalMode(MainMode)

   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not LoadData Then GoTo BEFORE_EXIT

   MainMode = Ready
   Call SetLocalMode(MainMode)
   
   mLock.UnlockUI
   With grdData
     If .Visible And .Enabled Then .SetFocus
   End With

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

Private Sub cmdSrhCus_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim frm As frmACCS142
   
   If Not ValidateForSearchSupplier Then
      GoTo BEFORE_EXIT
   End If
   
   Set frm = New frmACCS142
   frm.g_Org_ID = mCOrg.ORG_ID
   frm.Show vbModal

   If Not frm.P_SELECTED Then
      GoTo BEFORE_EXIT
   End If
   
   txtSupplierCode.text = frm.P_SUPPLIER_CODE
   txtSupplierCode.tag = frm.P_SUPPLIER_ID
   txtSupplierName.text = frm.P_SUPPLIER_NAME
   
   mLock.UnlockUI
   If txtSupplierCode.Enabled Then txtSupplierCode.SetFocus
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSrhCus_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_Click()
On Error GoTo ErrHandle

   If grdData.ItemCount <= 0 Then GoTo BEFORE_EXIT

   If grdData.COL <> COL.C_CHECK_BOX + 1 Then
      GoTo BEFORE_EXIT
   End If

   mCArray(grdData.row, COL.C_CHECK_BOX) = grdData.value(COL.C_CHECK_BOX + 1)
   
   If (mCArray(grdData.row, COL.C_CHECK_BOX) = "1" Or mCArray(grdData.row, COL.C_CHECK_BOX) = "-1") Then
      mProcessCheckBox = True
   Else
      mProcessCheckBox = False
   End If

   Call ProcessGrdCheckbox

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_DblClick()
On Error GoTo ErrHandle

   If grdData.ItemCount <= 0 Then GoTo BEFORE_EXIT
   If mMultiSelect Then
      If (mCArray(grdData.row, COL.C_CHECK_BOX) = "1" Or mCArray(grdData.row, COL.C_CHECK_BOX) = "-1") Then
         grdData.value(COL.C_CHECK_BOX + 1) = "0"
      Else
         grdData.value(COL.C_CHECK_BOX + 1) = "1"
      End If

      mCArray(grdData.row, COL.C_CHECK_BOX) = grdData.value(COL.C_CHECK_BOX + 1)
      If (mCArray(grdData.row, COL.C_CHECK_BOX) = "1" Or mCArray(grdData.row, COL.C_CHECK_BOX) = "-1") Then
         mProcessCheckBox = True
      Else
         mProcessCheckBox = False
      End If
   
      Call ProcessGrdCheckbox
   Else
      Call SelectData
      mDialogResult = vbOK
      Call DoExit
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If grdData.ItemCount <= 0 Then GoTo BEFORE_EXIT
   If Not KeyCode = vbKeyReturn Then GoTo BEFORE_EXIT
   If mMultiSelect Then
      If (mCArray(grdData.row, COL.C_CHECK_BOX) = "1" Or mCArray(grdData.row, COL.C_CHECK_BOX) = "-1") Then
         grdData.value(COL.C_CHECK_BOX + 1) = "0"
      Else
         grdData.value(COL.C_CHECK_BOX + 1) = "1"
      End If

      mCArray(grdData.row, COL.C_CHECK_BOX) = grdData.value(COL.C_CHECK_BOX + 1)
      If (mCArray(grdData.row, COL.C_CHECK_BOX) = "1" Or mCArray(grdData.row, COL.C_CHECK_BOX) = "-1") Then
         mProcessCheckBox = True
      Else
         mProcessCheckBox = False
      End If
   
      Call ProcessGrdCheckbox
   Else
      Call SelectData
      mDialogResult = vbOK
      Call DoExit
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_KeyDown")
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
   Set mCOrg = New clsOrg
   
   txtSupplierCode.text = ""
   txtSupplierCode.tag = ""
   txtSupplierName.text = ""
   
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

Private Sub txtAmtFr_Change()
On Error GoTo ErrHandle

   MainMode = Initial
   Call ClearGrid
   Call SetLocalMode(MainMode)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAmtFr_Change")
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
   Call gErrhandler.LogError(MODULE_NAME, "txtAmtFr_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtBudgetYear_Change()
On Error GoTo ErrHandle

   If mFromPV Then
      MainMode = Initial
      Call ClearGrid
      Call SetLocalMode(MainMode)
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBudgetYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocNo_Change()
On Error GoTo ErrHandle

   mCArray.Clear
   mCGridEX.Rebind

   cmdChoose.Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocNo_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtDocNo)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtSupplierCode_Change()
On Error GoTo ErrHandle

   txtSupplierCode.tag = ""
   txtSupplierName.text = ""
   
   MainMode = Initial
   Call ClearGrid
   Call SetLocalMode(MainMode)
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtSupplierCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtSupplierCode_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtSupplierCode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtSupplierCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtSupplierCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   If Len(txtSupplierCode.text) = 0 Then GoTo BEFORE_EXIT
   
   If Not ValidateForSearchSupplier Then
      GoTo BEFORE_EXIT
   End If
   
   If Not ListSupplier Then
      txtSupplierCode.text = ""
      txtSupplierName.text = ""
      GoTo BEFORE_EXIT
   End If

   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtSupplierCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ProcessGrdCheckbox()
On Error GoTo ErrHandle

   Dim i As Integer
   Dim iRow As Integer
   Dim blnCheclAtLeastOne As Boolean

   blnCheclAtLeastOne = False
   For i = 1 To mCArray.ItemCount
      If mCArray(i, COL.C_CHECK_BOX) = "1" Or mCArray(i, COL.C_CHECK_BOX) = "-1" Then
         blnCheclAtLeastOne = True
      End If
   Next i

   cmdChoose.Enabled = blnCheclAtLeastOne

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ProcessGrdCheckbox")
   Err.Raise gErrhandler.LastErrNo, "ProcessGrdCheckbox", gErrhandler.LastErrMsg
End Sub

Private Function ValidateDataSelect(ByVal pArray As CgrdArray, ByVal pColPos As Long, ByVal pColName As String, pRow As Long) As Boolean
On Error GoTo ErrHandle

   ValidateDataSelect = False

   If pColName = "DEBIT_ID" Then
      If pArray.FindItem(pColPos, mCArray(pRow, COL.C_DEBIT_ID)) <> 0 Then
         Call GetResMsg(0, GetMsg(Duplicate_Data, lblF128No.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
   End If

   If pColName = "PAYEE" Then
      If pArray.FindItem(pColPos, mCArray(pRow, COL.C_PAYEE)) = 0 Then
         Call GetResMsg(0, "รวม พ.1-28 เป็นใบสำคัญจ่าย ต้องเป็นผู้ขายเดียวกัน", , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
   End If

   If pColName = "MAP_ACC_CODE" Then
      If pArray.FindItem(pColPos, mCArray(pRow, COL.C_MAP_ACC_CODE)) = 0 Then
         Call GetResMsg(0, "รวม พ.1-28 เป็นใบสำคัญจ่าย ต้องมีการตั้งเจ้าหนี้ใบสำคัญจ่ายที่รหัสบัญชีเดียวกัน", , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
   End If

   If pColName = "BUDGET_YEAR" Then
      If pArray.FindItem(pColPos, mCArray(pRow, COL.C_BUDGET_YEAR)) = 0 Then
         Call GetResMsg(0, "รวม พ.1-28 เป็นใบสำคัญจ่าย ต้องเป็น\nปีงบประมาณเดียวกัน", , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
   End If

   ValidateDataSelect = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateDetail")
   Err.Raise gErrhandler.LastErrNo, "ValidateDetail", gErrhandler.LastErrMsg
End Function
