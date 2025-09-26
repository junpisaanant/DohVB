VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS105 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7305
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11925
   LinkTopic       =   "Form1"
   ScaleHeight     =   7305
   ScaleWidth      =   11925
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdExport 
      Caption         =   "นำลง File"
      Height          =   375
      Left            =   1410
      TabIndex        =   21
      Top             =   6740
      Width           =   1300
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   3
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdDebitMoney 
      Caption         =   "หักเงิน"
      Enabled         =   0   'False
      Height          =   375
      Left            =   0
      TabIndex        =   2
      Top             =   6740
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6795
      Left            =   0
      TabIndex        =   0
      Top             =   -90
      Width           =   11715
      Begin VB.Frame Frame1 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   1605
         Left            =   90
         TabIndex        =   4
         Top             =   150
         Width           =   11535
         Begin VB.CommandButton cmdClearCon 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   300
            Left            =   10020
            TabIndex        =   18
            Top             =   720
            Width           =   1335
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   300
            Left            =   10020
            TabIndex        =   17
            Top             =   345
            Width           =   1335
         End
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   315
            Left            =   2430
            TabIndex        =   13
            TabStop         =   0   'False
            Top             =   315
            Width           =   375
         End
         Begin VB.CommandButton cmdCalen 
            Height          =   315
            Index           =   1
            Left            =   5340
            Style           =   1  'Graphical
            TabIndex        =   6
            TabStop         =   0   'False
            Top             =   1065
            Width           =   375
         End
         Begin VB.CommandButton cmdCalen 
            Height          =   315
            Index           =   0
            Left            =   2820
            Style           =   1  'Graphical
            TabIndex        =   5
            TabStop         =   0   'False
            Top             =   1065
            Width           =   375
         End
         Begin EMS.SmartTextBox txtDocNo 
            Height          =   315
            Left            =   1680
            TabIndex        =   7
            Top             =   690
            Width           =   1515
            _ExtentX        =   2672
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
            Left            =   1680
            TabIndex        =   8
            Top             =   1065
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
            Left            =   4200
            TabIndex        =   9
            Top             =   1065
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
            Left            =   2835
            TabIndex        =   14
            Top             =   315
            Width           =   4770
            _ExtentX        =   8414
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
            Left            =   1680
            TabIndex        =   15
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
         Begin VB.Label Label8 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "(วันที่เอกสาร พ.1-28, ใบสำคัญจ่าย)"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5850
            TabIndex        =   20
            Top             =   1125
            Width           =   2400
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "(เลขที่ พ.1-28, เลขที่ใบสำคัญจ่าย)"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3570
            TabIndex        =   19
            Top             =   750
            Width           =   2280
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หน่วยงาน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   930
            TabIndex        =   16
            Top             =   375
            Width           =   690
         End
         Begin VB.Label lblDocNoFr 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่เอกสาร"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   735
            TabIndex        =   12
            Top             =   750
            Width           =   885
         End
         Begin VB.Label lblDocDateTo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ถึงวันที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3570
            TabIndex        =   11
            Top             =   1125
            Width           =   495
         End
         Begin VB.Label lblDocDateFr 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่เอกสาร"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   780
            TabIndex        =   10
            Top             =   1125
            Width           =   840
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   4905
         Left            =   90
         TabIndex        =   1
         Top             =   1800
         Width           =   11535
         _ExtentX        =   20346
         _ExtentY        =   8652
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
         FormatStyle(1)  =   "frmACCS105.frx":0000
         FormatStyle(2)  =   "frmACCS105.frx":015C
         FormatStyle(3)  =   "frmACCS105.frx":020C
         FormatStyle(4)  =   "frmACCS105.frx":02C0
         FormatStyle(5)  =   "frmACCS105.frx":0398
         FormatStyle(6)  =   "frmACCS105.frx":0450
         FormatStyle(7)  =   "frmACCS105.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS105.frx":0550
      End
   End
End
Attribute VB_Name = "frmACCS105"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS105"
Private Const SCREEN_ID = "ACCS105"
Private Const TITLE_NAME = "สืบค้นใบสำคัญเพื่อหักเงิน"

Private Const RESERVE_FLAG_S = "S" ' Inc E11 data in LstForDebitMoney

Private Enum GCOL
   C_REF_TYPE = 0
   
   C_DOC_NO_DISP

   C_DOC_DATE
   C_PAYEE
   C_DOC_AMT
   
   C_DOC_REQ_TYPE
   C_PAY_TYPE
   
   'Hidden Data
   C_PV_ID
   C_F128_ID
   C_E6_F128_ID
   C_E10_F128_ID
   C_E11_F128_1_ID
   C_E11_F128_1_NO
   C_E11_F128_ID
   C_E11_F109_ID
   
   C_DOC_NO
   
   C_RESERVE_ID
   C_BUDGET_YEAR
   
   C_PV_TYPE
   C_ORG_CENTER_FLAG
   
   C_DEBIT_ID
   C_DEBIT_DATE
   
   C_PAY_TYPE_P_AMT
   C_PAY_PERIOD_NO
   C_F128_1_PAY_AMT
   
   C_COUNT
End Enum

Private iMode As Enum_ScrMode
Private WithEvents frmDebitMoney As frmACCS107
Attribute frmDebitMoney.VB_VarHelpID = -1

Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Private mCOrg As clsOrg
Private mErrCode As Long
Private mCondition As String

Public Function LoadData(Optional ByVal ShowMsgDataNotFound As Boolean = True) As Boolean
   On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim pData() As Variant
   Dim i As Long
   Dim sServiceName As String
   Dim clsPipe As clsPipeData

   LoadData = False

   mCArray.Clear
   mCGridEX.Rebind

   sServiceName = "A1_LstForDebitMoney"
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "SRH_OPTION", gSRH_ALL) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RESERVE_FLAG", RESERVE_FLAG_S) Then GoTo BEFORE_EXIT
   
   If Not mCOrg.ORG_ID = "" Then
      If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mCOrg.ORG_ID) Then GoTo BEFORE_EXIT
   End If
   
   If txtDocNo.text <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", txtDocNo.text) Then GoTo BEFORE_EXIT
   End If
   
   If mskDate(IDX.I_FR) <> gConstMskDate Then
      If Not SASDAddVar(gSaSc, pSASD, "DOC_DATE_FR", DateDMY2YMD(mskDate(IDX.I_FR))) Then GoTo BEFORE_EXIT
   End If
   
   If mskDate(IDX.I_TO) <> gConstMskDate Then
      If Not SASDAddVar(gSaSc, pSASD, "DOC_DATE_TO", DateDMY2YMD(mskDate(IDX.I_TO))) Then GoTo BEFORE_EXIT
   End If
   
   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode, , , ShowMsgDataNotFound) Then GoTo BEFORE_EXIT

   Rowcount = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT"))
   Set clsPipe = New clsPipeData
   With clsPipe
   
      Call .init(gSaSc, columnpipe, Rowcount, GCOL.C_COUNT, rcode)

      Call .SetValue(GCOL.C_REF_TYPE, "REF_TYPE")
      Call .SetValue(GCOL.C_DOC_NO, "DOC_NO")
   
      Call .SetValue(GCOL.C_DOC_DATE, "DOC_DATE")
      Call .SetValue(GCOL.C_PAYEE, "PAYEE")
      Call .SetValue(GCOL.C_DOC_AMT, "DOC_AMT")
   
      Call .SetValue(GCOL.C_RESERVE_ID, "RESERVE_ID")
      Call .SetValue(GCOL.C_PV_ID, "PV_ID")
      Call .SetValue(GCOL.C_F128_ID, "F128_ID")
      Call .SetValue(GCOL.C_E6_F128_ID, "E6_F128_ID")
      Call .SetValue(GCOL.C_E10_F128_ID, "E10_F128_ID")
      Call .SetValue(GCOL.C_E11_F128_1_ID, "E11_F128_1_ID")
      Call .SetValue(GCOL.C_E11_F128_1_NO, "E11_F128_1_NO")
      Call .SetValue(GCOL.C_E11_F128_ID, "E11_F128_ID")
      Call .SetValue(GCOL.C_E11_F109_ID, "E11_F109_ID")
   
      Call .SetValue(GCOL.C_DEBIT_ID, "DEBIT_ID")
      Call .SetValue(GCOL.C_DEBIT_DATE, "DEBIT_DATE")
   
      Call .SetValue(GCOL.C_PAY_TYPE_P_AMT, "PAY_TYPE_P_AMT")
      Call .SetValue(GCOL.C_PAY_PERIOD_NO, "PAY_PERIOD_NO")
      Call .SetValue(GCOL.C_PAY_TYPE, "PAY_TYPE")
      Call .SetValue(GCOL.C_PV_TYPE, "PV_TYPE")
      Call .SetValue(GCOL.C_DOC_REQ_TYPE, "REQ_DOC_TYPE")
   
      Call .SetValue(GCOL.C_ORG_CENTER_FLAG, "ORG_CENTER_FLAG")
      Call .SetValue(GCOL.C_BUDGET_YEAR, "BUDGET_YEAR")
   
      Call .SetValue(GCOL.C_F128_1_PAY_AMT, "F128_1_PAY_AMT")
   
      ReDim pData(GCOL.C_COUNT) As Variant
      For i = 0 To Rowcount - 1
         pData(GCOL.C_REF_TYPE) = .GetValue(GCOL.C_REF_TYPE)
         
         pData(GCOL.C_DOC_NO) = .GetValue(GCOL.C_DOC_NO)
      
         pData(GCOL.C_DOC_DATE) = ThaiDate(.GetValue(GCOL.C_DOC_DATE))
         pData(GCOL.C_PAYEE) = .GetValue(GCOL.C_PAYEE)
         pData(GCOL.C_DOC_AMT) = .GetValue(GCOL.C_DOC_AMT)
      
         pData(GCOL.C_RESERVE_ID) = .GetValue(GCOL.C_RESERVE_ID)
         pData(GCOL.C_PV_ID) = .GetValue(GCOL.C_PV_ID)
         pData(GCOL.C_F128_ID) = .GetValue(GCOL.C_F128_ID)
         pData(GCOL.C_E6_F128_ID) = .GetValue(GCOL.C_E6_F128_ID)
         pData(GCOL.C_E10_F128_ID) = .GetValue(GCOL.C_E10_F128_ID)
         pData(GCOL.C_E11_F128_1_ID) = .GetValue(GCOL.C_E11_F128_1_ID)
         pData(GCOL.C_E11_F128_1_NO) = .GetValue(GCOL.C_E11_F128_1_NO)
         pData(GCOL.C_E11_F128_ID) = .GetValue(GCOL.C_E11_F128_ID)
         pData(GCOL.C_E11_F109_ID) = .GetValue(GCOL.C_E11_F109_ID)
      
         pData(GCOL.C_DEBIT_ID) = .GetValue(GCOL.C_DEBIT_ID)
         pData(GCOL.C_DEBIT_DATE) = .GetValue(GCOL.C_DEBIT_DATE)
      
         pData(GCOL.C_PAY_TYPE_P_AMT) = .GetValue(GCOL.C_PAY_TYPE_P_AMT)
         pData(GCOL.C_PAY_PERIOD_NO) = .GetValue(GCOL.C_PAY_PERIOD_NO)
         pData(GCOL.C_PAY_TYPE) = .GetValue(GCOL.C_PAY_TYPE)
         pData(GCOL.C_PV_TYPE) = .GetValue(GCOL.C_PV_TYPE)
      
         pData(GCOL.C_DOC_REQ_TYPE) = .GetValue(GCOL.C_DOC_REQ_TYPE)
      
         pData(GCOL.C_ORG_CENTER_FLAG) = .GetValue(GCOL.C_ORG_CENTER_FLAG)
         pData(GCOL.C_BUDGET_YEAR) = .GetValue(GCOL.C_BUDGET_YEAR)
      
         pData(GCOL.C_F128_1_PAY_AMT) = .GetValue(GCOL.C_F128_1_PAY_AMT)
         
         'Transformation Zone
         Select Case pData(GCOL.C_REF_TYPE)
            Case gREF_DOC_TYPE_F128
               pData(GCOL.C_REF_TYPE) = gREF_DOC_TYPE_TEXT_F128 & "/สัญญาซื้อ/จ้าง"
            Case gREF_DOC_TYPE_PV
               pData(GCOL.C_REF_TYPE) = gREF_DOC_TYPE_TEXT_PV
         End Select
         
         pData(GCOL.C_DOC_NO_DISP) = pData(GCOL.C_DOC_NO)
         Select Case pData(GCOL.C_PAY_TYPE)
            Case CONST_PAY_TYPE_P
               If pData(GCOL.C_DOC_REQ_TYPE) = gDOC_REQ_TYPE_A1 Then
                  If IsNumeric(pData(GCOL.C_PAY_PERIOD_NO)) Then
                     pData(GCOL.C_DOC_NO_DISP) = pData(GCOL.C_DOC_NO_DISP) & " (งวดที่ " & pData(GCOL.C_PAY_PERIOD_NO) & ")"
                  End If
               Else
                  pData(GCOL.C_DOC_NO_DISP) = pData(GCOL.C_DOC_NO_DISP) & " (งวดที่ " & pData(GCOL.C_PAY_PERIOD_NO) & ")"
               End If
            Case CONST_PAY_TYPE_N
               ' Do Nothing
            Case Else
               ' Do Nothing
         End Select
         
         Select Case pData(GCOL.C_DOC_REQ_TYPE)
            Case gDOC_REQ_TYPE_E11
               pData(GCOL.C_DOC_AMT) = Format_Number(pData(GCOL.C_F128_1_PAY_AMT))
            Case Else
               pData(GCOL.C_DOC_AMT) = Format_Number(pData(GCOL.C_DOC_AMT))
         End Select
      
         mCArray.Add pData
      Next i
   End With
   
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

Private Sub BatchSetNothing(ParamArray generalClass() As Variant)
On Error GoTo ErrHandle

   'Experimental Function
   Dim i As Integer
   For i = LBound(generalClass) To UBound(generalClass)
      If Not generalClass(i) Is Nothing Then Set generalClass(i) = Nothing
   Next i

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetNothing")
   Err.Raise gErrhandler.LastErrNo, "SetNothing", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid()
   On Error GoTo ErrHandle

   mCArray.Clear
   mCGridEX.Rebind
   mCondition = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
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

Private Sub InitCtrlProperty()
   On Error GoTo ErrHandle
   Dim TabIndex As Integer

   Call SetCtrlProperty(mskOrgCode, TabIndex)
   Call SetCtrlProperty(cmdFind, TabIndex)
   Call SetSmartTextBoxProperty(txtOrgName, TabIndex, True)
   
   Call SetSmartTextBoxProperty(txtDocNo, TabIndex, , , gMaxLengthDocNo)
   Call SetCtrlProperty(mskDate(0), TabIndex)
   Call SetCtrlProperty(cmdCalen(0), TabIndex)
   Call SetCtrlProperty(mskDate(1), TabIndex)
   Call SetCtrlProperty(cmdCalen(1), TabIndex)
   
   Call SetCtrlProperty(cmdSearch, TabIndex)
   Call SetCtrlProperty(cmdClearCon, TabIndex)
   Call SetCtrlProperty(grdData, TabIndex)
   
   Call SetCtrlProperty(cmdDebitMoney, TabIndex)
   Call SetCtrlProperty(cmdExit, TabIndex)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitCtrlProperty")
   Err.Raise gErrhandler.LastErrNo, "InitCtrlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub SetLocalMode(ScrMode As Enum_ScrMode)
   On Error GoTo ErrHandle

   Select Case ScrMode
      Case Initial
         cmdDebitMoney.Enabled = False
         cmdExport.Enabled = False
         grdData.Enabled = False
      Case Ready
         cmdDebitMoney.Enabled = True
         cmdExport.Enabled = True
         grdData.Enabled = True
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
   On Error GoTo ErrHandle
   Dim eErrType As Enum_ErrorType

   ValidateData = False

   If mskOrgCode.text <> gConstOrgAddressFormat Then
      If Not GetOrg_Acc(mCOrg, mskOrgCode, ALL_ORG) Then GoTo BEFORE_EXIT
      txtOrgName.text = mCOrg.Org_Name
   Else
      Call GetResMsg(0, GetMsg(Missing_Data, " หน่วยงาน "), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If mskOrgCode.Visible = True And mskOrgCode.Enabled = True Then
         mskOrgCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
      
   If Not AccValidate_Date_FromTo_Ex(mskDate(0), mskDate(1), lblDocDateFr.Caption, lblDocDateTo.Caption, , , False, eErrType) Then
      mLock.UnlockUI
      If eErrType = ERR_TYPE_FROM Then
         If mskDate(0).Visible = True And mskDate(0).Enabled = True Then
            mskDate(0).SetFocus
         End If
      Else
         If mskDate(1).Visible = True And mskDate(1).Enabled = True Then
            mskDate(1).SetFocus
         End If
      End If
      
      GoTo BEFORE_EXIT
   End If
   
   ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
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

   Call Grid_Init_Default(grdData, True, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เอกสาร", 5, jgexAlignLeft)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่", 7, jgexAlignLeft)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เพื่อจ่ายให้", 14, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 5, jgexAlignRight)
     
   m_TotalWidth = 35
   
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, GRID_ROW_HEADER_WIDTH)
   Call mCArray.init(GCOL.C_COUNT)
   Call mCGridEX.InitObject(grdData, mCArray, , False)
   
   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True
   
   With grdData.Columns
      .Item(1).Width = 2025
      .Item(2).Width = 1890
      .Item(3).Width = 1260
      .Item(4).Width = 4215
      .Item(5).Width = 1605
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub cmdExport_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim mSmtis As clsSmtis
   Dim frm As frmACCS102_1
   Dim fName As String
   Dim fPath As String
   Set frm = New frmACCS102_1

   frm.ENABLE_CHKBOX = False
   frm.fromSCREEN = SCREEN_ID
   Load frm
   frm.Show vbModal

   If Not frm.isConFirm Then GoTo BEFORE_EXIT
   If Not frm.isChkBox Then GoTo BEFORE_EXIT

   Dim cls As clsPrintGrid
   Set cls = New clsPrintGrid
   Load frmPreview

   Set cls.VSPrinter = frmPreview.mSVSP
   Set cls.initGrid = mCGridEX
   cls.set_SCREEN_ID = SCREEN_ID
   cls.set_TITLE_NAME = TITLE_NAME
   cls.SET_ORIENTATION = orPortrait
   cls.set_CONDITION = mCondition
   cls.ColumnFormat = "5|3|5|5|3"

   If Not ValidateFileName(Trim$(frm.FileName)) Then Unload frmPreview: GoTo BEFORE_EXIT
   frmPreview.mSVSP.SaveFile = True
   frmPreview.mSVSP.FileName = Trim$(frm.FileName)
   Call frmPreview.mSVSP.OpenSaveFile

   If cls.Previews(mErrCode) Then
      MsgBox "นำลงไฟล์ข้อมูลเรียบร้อยแล้ว", vbOKOnly, MSG_TITLE_INFORMATION
   Else
      GoTo BEFORE_EXIT
   End If
'   Call Openform_Child(frmPreview, frmMain.hWnd, True)

BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExport_Click")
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

Private Sub Form_Activate()
   On Error GoTo ErrHandle

   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = SCREEN_ID
  
BEFORE_EXIT:
   Exit Sub
ErrHandle:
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
   
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   Set mCOrg = New clsOrg
   
   Me.tag = SCREEN_ID
   cmdSearch.tag = "SEARCH"
   cmdDebitMoney.tag = "CUTOFF_MONEY"

   Call InitForm_Style(Me, True, True)
   Call InitCtrlProperty
   Call initGrid
      
   Call LoadP2PicCalen(cmdCalen(0), cmdCalen(1))
   mskOrgCode.text = Format_OrgAddress(gUser.ORG_FULLCODE)
   txtOrgName.text = gUser.Org_Name
      
   If gUser.ORG_CENTER <> "Y" Then
      cmdFind.Enabled = False
      mskOrgCode.Enabled = False
      txtOrgName.Enabled = False
   End If
   
   iMode = Initial
   Call SetLocalMode(iMode)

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

   'Order is Important !!!
   Call BatchSetNothing(mLock, mCGridEX, mCArray, mCOrg, frmACCS101)
'
'   If Not mLock Is Nothing Then Set mLock = Nothing
'   If Not mCGridEX Is Nothing Then Set mCGridEX = Nothing
'   If Not mCArray Is Nothing Then Set mCArray = Nothing
'   If Not mCOrg Is Nothing Then Set mCOrg = Nothing
'   If Not frmACCS101 Is Nothing Then Set frmACCS101 = Nothing
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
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
   With mskDate(index)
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

Private Sub cmdClearCon_Click()
   On Error GoTo ErrHandle

   If gUser.ORG_CENTER = "Y" Then
      Set mCOrg = New clsOrg
      mskOrgCode.text = gConstOrgAddressFormat
      txtOrgName.text = ""
   End If
   
   mskDate(0).text = gConstMskDate
   mskDate(1).text = gConstMskDate
   
   txtDocNo.text = ""

   Call ClearGrid
   iMode = Initial
   Call SetLocalMode(iMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClearCon_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDebitMoney_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not CheckScreenPermission(gA1_FORM_MENU_TAB0_CODE, gA1_FORM_DEBIT_MONEY_CODE) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CheckScreenPermission(gA1_FORM_DEBIT_MONEY_CODE, SERVICE_CODE_ADD, "เพิ่ม") Then
      GoTo BEFORE_EXIT
   End If

   Set frmDebitMoney = New frmACCS107
   Dim clsRefDocData As clsDebitRefDoc
   Set clsRefDocData = New clsDebitRefDoc
   
   Dim iRow As Integer
   
   Dim sRefDocType As String
   Dim sRefDocNO As String
   Dim sRefDocID As String
   Dim sRef109ID As String
   Dim sRef128ID As String
   Dim sDocReqType As String
   Dim sReserveID As String
   Dim sBudgetYear As String
   
   Dim sPayTypePAmt As String
   Dim sPayType As String
   
   sRef109ID = ""
   sRef128ID = ""
   
   iRow = grdData.RowIndex(grdData.row)
      
   frmDebitMoney.P_FRM_SRH_DEBIT = True
   sRefDocType = IIf(mCArray(iRow, GCOL.C_REF_TYPE) = gREF_DOC_TYPE_TEXT_PV, gREF_DOC_TYPE_PV, gREF_DOC_TYPE_F128)
                                                                              
   sRefDocNO = mCArray(iRow, GCOL.C_DOC_NO)
   sBudgetYear = mCArray(iRow, GCOL.C_BUDGET_YEAR)
   sDocReqType = mCArray(iRow, GCOL.C_DOC_REQ_TYPE)
   
   If sRefDocType = gREF_DOC_TYPE_PV Then
      sRefDocID = mCArray(iRow, GCOL.C_PV_ID)
      sDocReqType = gDOC_REQ_TYPE_PV
      
   ElseIf sRefDocType = gREF_DOC_TYPE_F128 Then
      If mCArray(iRow, GCOL.C_F128_ID) <> "" Then
         sRefDocID = mCArray(iRow, GCOL.C_F128_ID)
         sDocReqType = gDOC_REQ_TYPE_A1
         
      ElseIf mCArray(iRow, GCOL.C_E6_F128_ID) <> "" Then
         sRefDocID = mCArray(iRow, GCOL.C_E6_F128_ID)
         sDocReqType = gDOC_REQ_TYPE_E6
         
      ElseIf mCArray(iRow, GCOL.C_E10_F128_ID) <> "" Then
         sRefDocID = mCArray(iRow, GCOL.C_E10_F128_ID)
         sDocReqType = gDOC_REQ_TYPE_E10
      
      ElseIf mCArray(iRow, GCOL.C_E11_F128_1_ID) <> "" Then
         sRefDocID = mCArray(iRow, GCOL.C_E11_F128_1_ID)
         sRef109ID = mCArray(iRow, GCOL.C_E11_F109_ID)
         sRef128ID = mCArray(iRow, GCOL.C_E11_F128_ID)
         sDocReqType = gDOC_REQ_TYPE_E11
      End If
   End If
   
   sPayTypePAmt = mCArray(iRow, GCOL.C_PAY_TYPE_P_AMT)
   sPayType = mCArray(iRow, GCOL.C_PAY_TYPE)
   
   sReserveID = mCArray(iRow, GCOL.C_RESERVE_ID)
   
   clsRefDocData.ORG_ID = mCOrg.ORG_ID
   clsRefDocData.Org_Code = mCOrg.ORG_FULLCODE
   clsRefDocData.Org_Name = mCOrg.Org_Name

   clsRefDocData.PAY_TYPE_P_AMT = sPayTypePAmt
   clsRefDocData.PAY_TYPE = sPayType
   
   clsRefDocData.F128_1_PAY_AMT = mCArray(iRow, GCOL.C_F128_1_PAY_AMT)
   clsRefDocData.PAY_PERIOD_NO = mCArray(iRow, GCOL.C_PAY_PERIOD_NO)
   
   clsRefDocData.REF_DOC_TYPE = sRefDocType
   clsRefDocData.REF_DOC_NO = sRefDocNO
   clsRefDocData.REF_DOC_DATE = DateDMY2YMD(mCArray(iRow, GCOL.C_DOC_DATE))
   clsRefDocData.REF_DOC_ID = sRefDocID
   clsRefDocData.REF_E11_F109_ID = sRef109ID
   clsRefDocData.REF_E11_F128_ID = sRef128ID
   clsRefDocData.DOC_REQ_TYPE = sDocReqType
   clsRefDocData.RESERVE_ID = sReserveID
   clsRefDocData.BUDGET_YEAR = sBudgetYear
   
   frmDebitMoney.P_REF_DOC_DATA = clsRefDocData

   Load frmDebitMoney
   If Not frmDebitMoney.Prepare_ForDebitMoney() Then GoTo BEFORE_EXIT
   
   Me.Hide ' อย่าลืมสั่ง Me.Show หลังออกจาก frmDebitMoney ด้วย
   Call Openform_Child(frmDebitMoney, frmMain.hWnd, True)

BEFORE_EXIT:
   If Not clsRefDocData Is Nothing Then Set clsRefDocData = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not clsRefDocData Is Nothing Then Set clsRefDocData = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDebitMoney_Click")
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

   If Not OnCmdOrgClick(mskOrgCode, txtOrgName) Then GoTo BEFORE_EXIT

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

'##################################################################
'#                                                                #
'#                      CONTROL EVENT ZONE                        #
'#                                                                #
'##################################################################

Private Sub cmdSearch_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   iMode = Initial
   Call SetLocalMode(iMode)

   If Not ValidateData Then GoTo BEFORE_EXIT
   cmdDebitMoney.Enabled = False
   cmdExport.Enabled = False

   If Not LoadData Then GoTo BEFORE_EXIT
   
   grdData.Enabled = True
   cmdExport.Enabled = True
   Call SetPrintCondition

   If (gUser.ORG_CENTER = "Y" And mCOrg.ORG_CENTER = "Y") Or (gUser.ORG_ID = mCOrg.ORG_ID) Then
      cmdDebitMoney.Enabled = cBoolTag(cmdDebitMoney.tag)
   End If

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

Private Sub frmDebitMoney_UnloadForm()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frmDebitMoney = Nothing
   Me.Show
   Call Form_Activate

   grdData.Enabled = False
   cmdDebitMoney.Enabled = False
   cmdExport.Enabled = False

   If Not LoadData(False) Then GoTo BEFORE_EXIT
   
   If (gUser.ORG_CENTER = "Y" And mCOrg.ORG_CENTER = "Y") Or (gUser.ORG_ID = mCOrg.ORG_ID) Then
      grdData.Enabled = True
      cmdDebitMoney.Enabled = cBoolTag(cmdDebitMoney.tag)
      cmdExport.Enabled = True
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "frmDebitMoney_UnloadForm")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_Change(index As Integer)
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearGrid
   
   iMode = Initial
   Call SetLocalMode(iMode)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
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
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If gUser.ORG_CENTER = "Y" Then
      Set mCOrg = New clsOrg
      txtOrgName.text = ""
   End If
   
   Call ClearGrid
   
   iMode = Initial
   Call SetLocalMode(iMode)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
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

   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   
   If Not GetOrg_Acc(mCOrg, mskOrgCode, ALL_ORG) Then GoTo BEFORE_EXIT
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

Private Sub txtDocNo_Change()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearGrid
   iMode = Initial
   Call SetLocalMode(iMode)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetPrintCondition()
On Error GoTo ErrHandle
   Dim separateChar As String
   Dim strTemp As String

   mCondition = ""
   separateChar = ""

   If Not mskOrgCode.text = gConstOrgAddressFormat Then
      mCondition = mCondition & separateChar & Label5.Caption & " " & mskOrgCode.text & " : " & txtOrgName.text
      separateChar = ", "
   End If

   If Not Trim$(txtDocNo.text) = "" Then
      mCondition = mCondition & separateChar & lblDocNoFr.Caption & " : " & txtDocNo.text
      separateChar = ", "
   End If

   If Not mskDate(0).text = gConstMskDate Then
      mCondition = mCondition & separateChar & lblDocDateFr.Caption & " : " & mskDate(0).text
      If Not mskDate(1).text = gConstMskDate Then
         separateChar = " "
         mCondition = mCondition & separateChar & lblDocDateTo.Caption & " : " & mskDate(1).text
      End If
      separateChar = ", "
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetPrintCondition")
   Err.Raise gErrhandler.LastErrNo, "SetPrintCondition", gErrhandler.LastErrMsg
End Sub
