VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS312s 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "ข้อมูลการโอนเงิน"
   ClientHeight    =   6030
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   8985
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6030
   ScaleWidth      =   8985
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdExit 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   7605
      TabIndex        =   24
      Top             =   5610
      Width           =   1335
   End
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   0
      TabIndex        =   23
      Top             =   5610
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1725
      Left            =   10
      TabIndex        =   0
      Top             =   10
      Width           =   8925
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   2
         Left            =   3345
         Style           =   1  'Graphical
         TabIndex        =   18
         TabStop         =   0   'False
         Top             =   1250
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   3
         Left            =   6525
         Style           =   1  'Graphical
         TabIndex        =   17
         TabStop         =   0   'False
         Top             =   1250
         Width           =   375
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   345
         Left            =   7500
         TabIndex        =   7
         Top             =   180
         Width           =   1215
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   345
         Left            =   7500
         TabIndex        =   6
         Top             =   570
         Width           =   1215
      End
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   1
         Left            =   6525
         Style           =   1  'Graphical
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   900
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   0
         Left            =   3345
         Style           =   1  'Graphical
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   900
         Width           =   375
      End
      Begin VB.CommandButton cmdOrg 
         Caption         =   "..."
         Height          =   315
         Left            =   2970
         TabIndex        =   3
         Top             =   180
         Width           =   375
      End
      Begin MSMask.MaskEdBox mskOrgCode 
         Height          =   315
         Left            =   2235
         TabIndex        =   1
         Top             =   180
         Width           =   720
         _ExtentX        =   1270
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Left            =   3375
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   180
         Width           =   3525
         _ExtentX        =   6218
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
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
         Height          =   315
         Index           =   0
         Left            =   2235
         TabIndex        =   8
         Top             =   900
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         AllowPrompt     =   -1  'True
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Index           =   1
         Left            =   5355
         TabIndex        =   9
         Top             =   900
         Width           =   1155
         _ExtentX        =   2037
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         AllowPrompt     =   -1  'True
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtCusRef 
         Height          =   315
         Left            =   2235
         TabIndex        =   10
         Top             =   540
         Width           =   1905
         _ExtentX        =   3360
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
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
      Begin EMS.SmartTextBox txtReqNo 
         Height          =   315
         Left            =   5355
         TabIndex        =   15
         Top             =   540
         Width           =   1545
         _ExtentX        =   2725
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Index           =   2
         Left            =   2235
         TabIndex        =   19
         Top             =   1245
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         AllowPrompt     =   -1  'True
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Index           =   3
         Left            =   5355
         TabIndex        =   20
         Top             =   1245
         Width           =   1155
         _ExtentX        =   2037
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         AllowPrompt     =   -1  'True
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "วันที่โอนเงิน (Debit Date)"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   375
         TabIndex        =   22
         Top             =   1305
         Width           =   1770
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   5100
         TabIndex        =   21
         Top             =   1305
         Width           =   180
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลขที่ฎีกา"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   4635
         TabIndex        =   16
         Top             =   600
         Width           =   645
      End
      Begin VB.Label lblOrg 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "หน่วยงาน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1455
         TabIndex        =   14
         Top             =   240
         Width           =   690
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   5100
         TabIndex        =   13
         Top             =   960
         Width           =   180
      End
      Begin VB.Label lblRefDocDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "วันที่จัดทำ (Reference Date)"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   180
         TabIndex        =   12
         Top             =   960
         Width           =   1965
      End
      Begin VB.Label lblCusRef 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลขที่อ้างอิง (Customer Ref.)"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   240
         TabIndex        =   11
         Top             =   600
         Width           =   1905
      End
   End
   Begin GridEX20.GridEX grdData 
      Height          =   3780
      Left            =   15
      TabIndex        =   25
      Top             =   1800
      Width           =   8925
      _ExtentX        =   15743
      _ExtentY        =   6668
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
      FormatStyle(1)  =   "frmACCS312s.frx":0000
      FormatStyle(2)  =   "frmACCS312s.frx":015C
      FormatStyle(3)  =   "frmACCS312s.frx":020C
      FormatStyle(4)  =   "frmACCS312s.frx":02C0
      FormatStyle(5)  =   "frmACCS312s.frx":0398
      FormatStyle(6)  =   "frmACCS312s.frx":0450
      FormatStyle(7)  =   "frmACCS312s.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmACCS312s.frx":0550
   End
End
Attribute VB_Name = "frmACCS312s"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "frmACCS312s"
Private Const SCREEN_ID As String = "ACCS312s"
Private Const TITLE_NAME As String = "ข้อมูลการโอนเงิน"
Private mLock As clsLockUI

Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Private mCOrg As clsOrg
Private MainMode As Enum_ScrMode

Private mSelected As Boolean
Private mCustomerRef As String
Private mOrgId As String

Private Enum GCOL
   C_ORDER_NO = 0
   C_CUSTOMER_REF
   C_REFER_DATE
   C_DEBIT_DATE
   C_REQ_NO
   C_TOT_TRANS_AMT
   C_COUNT
End Enum

Public Property Get P_SELECTED() As Boolean
   P_SELECTED = mSelected
End Property

Public Property Get P_CUSTOMER_REF() As String
   P_CUSTOMER_REF = mCustomerRef
End Property

Public Property Get P_ORG_ID() As String
   P_ORG_ID = mOrgId
End Property

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, True, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่อ้างอิง", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จัดทำ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่โอนเงิน", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ฎีกา", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่โอน", 3, jgexAlignRight)
   
   m_TotalWidth = 18
   
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, GRID_ROW_HEADER_WIDTH)
   Call mCArray.Init(GCOL.C_COUNT)
   Call mCGridEX.InitObject(grdData, mCArray, , False)

   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "initGrid")
   Err.Raise gErrhandler.LastErrNo, "initGrid", gErrhandler.LastErrMsg
End Sub

Private Function LoadData() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String

   Dim i As Integer
   Dim lngRowCount As Long
   Dim lngColCount As Long
   Dim strData() As String
   Dim cls As clsPipeData

   LoadData = False

   strServiceName = "A3_LstBankOnline"

   mCArray.Clear
   mCGridEX.Rebind

   lngSin = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", mskOrgCode.tag) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSaSc, lngSin, "CUSTOMER_REF", txtCusRef.Text) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSaSc, lngSin, "REQ_NO", txtReqNo.Text) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSaSc, lngSin, "REFER_DATE_FR", DateDMY2YMD(mskDate(0).Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "REFER_DATE_TO", DateDMY2YMD(mskDate(1).Text)) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSaSc, lngSin, "DEBIT_DATE_FR", DateDMY2YMD(mskDate(2).Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "DEBIT_DATE_TO", DateDMY2YMD(mskDate(3).Text)) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Get(gSaSc, lngSout, lngRetCode, strRetMsg, True) Then
      GoTo BEFORE_EXIT
   End If

   lngRowCount = val(SASDGetValue(gSaSc, lngSout, "ROW_COUNT"))
   lngColCount = val(SASDGetValue(gSaSc, lngSout, "COL_COUNT"))
   ReDim strData(GCOL.C_COUNT) As String
   Set cls = New clsPipeData

   With cls
      If Not .Init(gSaSc, columnpipe, lngRowCount, GCOL.C_COUNT, lngSout) Then
         GoTo BEFORE_EXIT
      End If

      Call .SetValue(GCOL.C_CUSTOMER_REF, "CUSTOMER_REF")
      Call .SetValue(GCOL.C_REFER_DATE, "REFER_DATE")
      Call .SetValue(GCOL.C_DEBIT_DATE, "DEBIT_DATE")
      Call .SetValue(GCOL.C_REQ_NO, "REQ_NO")
      Call .SetValue(GCOL.C_TOT_TRANS_AMT, "TOT_TRANS_AMT")

      For i = 1 To lngRowCount
         strData(GCOL.C_ORDER_NO) = i
         strData(GCOL.C_CUSTOMER_REF) = .GetValue(GCOL.C_CUSTOMER_REF)
         strData(GCOL.C_REFER_DATE) = ThaiDate(.GetValue(GCOL.C_REFER_DATE))
         strData(GCOL.C_DEBIT_DATE) = ThaiDate(.GetValue(GCOL.C_DEBIT_DATE))
         strData(GCOL.C_REQ_NO) = .GetValue(GCOL.C_REQ_NO)
         strData(GCOL.C_TOT_TRANS_AMT) = Format_Number(.GetValue(GCOL.C_TOT_TRANS_AMT))

         If Not mCArray.Add(strData) Then GoTo BEFORE_EXIT
      Next i
   End With

   mCGridEX.Rebind

   mOrgId = mskOrgCode.tag

   LoadData = True

BEFORE_EXIT:
   mCGridEX.Rebind
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub InitCtrlProperty()
On Error GoTo ErrHandle
Dim tabIndex As Integer
      
   Call SetMskEdBoxProperty(mskOrgCode, tabIndex, gConstOrg)
   Call SetCtrlProperty(cmdOrg, tabIndex)
   
   Call SetSmartTextBoxProperty(txtCusRef, tabIndex, , , txtCusRef.maxLength)
   Call SetSmartTextBoxProperty(txtReqNo, tabIndex, , , 10)
   
   Call SetMskEdBoxProperty(mskDate(0), tabIndex, gConstMskDateFormat)
   Call SetCtrlProperty(cmdDate(0), tabIndex)
   
   Call SetMskEdBoxProperty(mskDate(1), tabIndex, gConstMskDateFormat)
   Call SetCtrlProperty(cmdDate(1), tabIndex)
   
   Call SetMskEdBoxProperty(mskDate(2), tabIndex, gConstMskDateFormat)
   Call SetCtrlProperty(cmdDate(2), tabIndex)
   
   Call SetMskEdBoxProperty(mskDate(3), tabIndex, gConstMskDateFormat)
   Call SetCtrlProperty(cmdDate(3), tabIndex)
      
   Call SetCtrlProperty(cmdSearch, tabIndex)
   Call SetCtrlProperty(cmdClear, tabIndex)
   
   Call SetCtrlProperty(grdData, tabIndex)
   
   Call SetCtrlProperty(cmdSelect, tabIndex)
   Call SetCtrlProperty(cmdExit, tabIndex)
      
   cmdSelect.Enabled = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitCtrlProperty")
   Err.Raise gErrhandler.LastErrNo, "InitCtrlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle

   mskOrgCode.tag = gUser.ORG_ID
   mskOrgCode.Text = Format_Org(gUser.ORG_FULLCODE)
   txtOrgName.Text = gUser.ORG_NAME
   txtCusRef.Text = ""
   txtReqNo.Text = ""
   mskDate(0).Text = gConstMskDate
   mskDate(1).Text = gConstMskDate
   mskDate(2).Text = gConstMskDate
   mskDate(3).Text = gConstMskDate
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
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

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

    ValidateData = False
   Dim errType As Enum_ErrorType

   If Not AccValidate_Org_Ex(mskOrgCode, txtOrgName, lblOrg.Caption, True) Then
      mLock.UnlockUI
      If mskOrgCode.Enabled Then
         mskOrgCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   If Not AccValidate_Date_FromTo_Ex(mskDate(0), mskDate(1), "วันที่จัดทำ (Reference Date)", "ถึง", , , , errType) Then
      mLock.UnlockUI
      If errType = ERR_TYPE_FROM Then
         mskDate(0).SetFocus
      Else
         mskDate(1).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   If Not AccValidate_Date_FromTo_Ex(mskDate(2), mskDate(3), "วันที่โอนเงิน (Debit Date)", "ถึง", , , , errType) Then
      mLock.UnlockUI
      If errType = ERR_TYPE_FROM Then
         mskDate(0).SetFocus
      Else
         mskDate(1).SetFocus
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

Private Sub SetLocalMode(ScrMode As Enum_ScrMode)
On Error GoTo ErrHandle

   Select Case (ScrMode)
      Case Initial
         grdData.Enabled = False
         cmdSelect.Enabled = False
      Case Ready
         grdData.Enabled = True
         cmdSelect.Enabled = True
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Sub cmdClear_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearField
   Call ClearGrid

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

Private Sub cmdDate_Click(Index As Integer)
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
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Click")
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

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   MainMode = Initial
   Call SetLocalMode(MainMode)
   cmdSelect.Enabled = False
   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not LoadData Then GoTo BEFORE_EXIT
   
   cmdSelect.Enabled = True
   MainMode = Ready
   Call SetLocalMode(MainMode)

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

Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub SelectData()
On Error GoTo ErrHandle
   mSelected = True
   mCustomerRef = mCArray(grdData.Row, GCOL.C_CUSTOMER_REF)

   Call DoExit

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectData")
   Err.Raise gErrhandler.LastErrNo, "SelectData", gErrhandler.LastErrMsg
End Sub

Private Sub cmdSelect_Click()
On Error GoTo ErrHandle
   
   Call SelectData
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSelect_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   MainMode = Initial
   Call SetLocalMode(MainMode)
   Call InitForm_Style(Me)
   Call InitCtrlProperty
   Call initGrid
   
   Me.Caption = TITLE_NAME & "[" & SCREEN_ID & "]"
   
   If gUser.ORG_CENTER = "Y" Then
      mskOrgCode.Enabled = True
      cmdOrg.Enabled = True
   Else
      mskOrgCode.Enabled = False
      cmdOrg.Enabled = False
   End If

   mskOrgCode.Text = Format_Org(gUser.ORG_FULLCODE)
   txtOrgName.Text = gUser.ORG_NAME
   mskOrgCode.tag = gUser.ORG_ID
   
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
   Set mCGridEX = Nothing
   Set mCArray = Nothing
   
   Set mCOrg = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_DblClick()
On Error GoTo ErrHandle

   Call SelectData
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_DblClick")
   Err.Raise gErrhandler.LastErrNo, "grdData_DblClick", gErrhandler.LastErrMsg
End Sub

Private Sub mskDate_Change(Index As Integer)
On Error GoTo ErrHandle

   Call ClearGrid

   MainMode = Initial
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

Private Sub mskOrgCode_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
      txtOrgName.Text = ""
      mskOrgCode.tag = ""
      
   Call ClearGrid
      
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
   Set mCOrg = New clsOrg
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   If Not Trim$(mskOrgCode.Text) = gConstOrgFormat Then
      If GetOrg_Acc(mCOrg, mskOrgCode) Then
         txtOrgName.Text = mCOrg.ORG_NAME
         mskOrgCode.Text = mCOrg.ORG_FULLCODE
         mskOrgCode.tag = mCOrg.ORG_ID
      End If
   End If
   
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

Private Sub txtCusRef_Change()
On Error GoTo ErrHandle

   Call ClearGrid
   
   MainMode = Initial
   Call SetLocalMode(MainMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCusRef_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtReqNo_Change()
On Error GoTo ErrHandle

   Call ClearGrid
   
   MainMode = Initial
   Call SetLocalMode(MainMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRefDocNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


