VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS306_4 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ข้อมูลเช็ค [frmACCS306_4]"
   ClientHeight    =   7065
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   10290
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7065
   ScaleWidth      =   10290
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame fraCondition 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   2625
      Left            =   57
      TabIndex        =   2
      Top             =   30
      Width           =   10155
      Begin VB.OptionButton optRefChequeFlag 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เช็คที่จัดทำขึ้นเอง"
         Height          =   315
         Index           =   1
         Left            =   1455
         TabIndex        =   9
         Top             =   1050
         Width           =   1665
      End
      Begin VB.OptionButton optRefChequeFlag 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เช็คจากการรับชำระ"
         Height          =   315
         Index           =   0
         Left            =   1440
         TabIndex        =   8
         Top             =   660
         Width           =   1695
      End
      Begin VB.CommandButton cmdOrg 
         Caption         =   "..."
         Height          =   315
         Left            =   2145
         TabIndex        =   7
         TabStop         =   0   'False
         Top             =   270
         Width           =   375
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   315
         Left            =   8430
         TabIndex        =   6
         Top             =   285
         Width           =   1500
      End
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   1
         Left            =   4620
         Style           =   1  'Graphical
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   1410
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   0
         Left            =   2580
         Style           =   1  'Graphical
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   1410
         Width           =   375
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   315
         Left            =   8430
         TabIndex        =   3
         Top             =   630
         Width           =   1500
      End
      Begin EMS.SmartTextBox txtRcpNo 
         Height          =   315
         Left            =   4755
         TabIndex        =   10
         Top             =   660
         Width           =   2055
         _ExtentX        =   3625
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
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
         Left            =   1455
         TabIndex        =   11
         Top             =   1410
         Width           =   1100
         _ExtentX        =   1931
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
         Left            =   3495
         TabIndex        =   12
         Top             =   1410
         Width           =   1100
         _ExtentX        =   1931
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Left            =   2550
         TabIndex        =   13
         TabStop         =   0   'False
         Top             =   270
         Width           =   4260
         _ExtentX        =   7514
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
      Begin MSMask.MaskEdBox mskOrgCode 
         Height          =   315
         Left            =   1455
         TabIndex        =   14
         Top             =   285
         Width           =   660
         _ExtentX        =   1164
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtReqNo 
         Height          =   315
         Left            =   4755
         TabIndex        =   15
         Top             =   1035
         Width           =   2055
         _ExtentX        =   3625
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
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
      Begin EMS.SmartTextBox txtChequeNoFrom 
         Height          =   315
         Left            =   1455
         TabIndex        =   16
         Top             =   1785
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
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
      Begin EMS.SmartTextBox txtChequeNoTo 
         Height          =   315
         Left            =   3495
         TabIndex        =   17
         Top             =   1785
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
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
      Begin EMS.SmartTextBox txtChequeAmtFrom 
         Height          =   315
         Left            =   1455
         TabIndex        =   18
         Top             =   2160
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   556
         Alignment       =   1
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
      Begin EMS.SmartTextBox txtChequeAmtTo 
         Height          =   315
         Left            =   3495
         TabIndex        =   19
         Top             =   2160
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   556
         Alignment       =   1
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
      Begin VB.Label lblChequeNoFrom 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลขที่เช็ค"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   690
         TabIndex        =   29
         Top             =   1785
         Width           =   645
      End
      Begin VB.Label lblRefChequeFlag 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ประเภท"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   780
         TabIndex        =   28
         Top             =   870
         Width           =   555
      End
      Begin VB.Label lblOrg 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "หน่วยงาน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   645
         TabIndex        =   27
         Top             =   330
         Width           =   690
      End
      Begin VB.Label lblRcpNo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลขที่ใบเสร็จรับเงิน"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3300
         TabIndex        =   26
         Top             =   720
         Width           =   1365
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   1
         Left            =   3195
         TabIndex        =   25
         Top             =   1410
         Width           =   180
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่เช็ค"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   0
         Left            =   735
         TabIndex        =   24
         Top             =   1410
         Width           =   600
      End
      Begin VB.Label lblReqNo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลขที่ฎีกา"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   4020
         TabIndex        =   23
         Top             =   1050
         Width           =   645
      End
      Begin VB.Label lblChequeNoTo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3195
         TabIndex        =   22
         Top             =   1785
         Width           =   180
      End
      Begin VB.Label lblChequeAmtFrom 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "จำนวนเงิน"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   570
         TabIndex        =   21
         Top             =   2160
         Width           =   765
      End
      Begin VB.Label lblChequeAmtTo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3180
         TabIndex        =   20
         Top             =   2160
         Width           =   180
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   8915
      TabIndex        =   1
      Top             =   6630
      Width           =   1300
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   60
      TabIndex        =   0
      Top             =   6630
      Width           =   1300
   End
   Begin GridEX20.GridEX grdData 
      Height          =   3840
      Left            =   60
      TabIndex        =   30
      Top             =   2730
      Width           =   10155
      _ExtentX        =   17912
      _ExtentY        =   6773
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
      FormatStyle(1)  =   "frmACCS306_4.frx":0000
      FormatStyle(2)  =   "frmACCS306_4.frx":015C
      FormatStyle(3)  =   "frmACCS306_4.frx":020C
      FormatStyle(4)  =   "frmACCS306_4.frx":02C0
      FormatStyle(5)  =   "frmACCS306_4.frx":0398
      FormatStyle(6)  =   "frmACCS306_4.frx":0450
      FormatStyle(7)  =   "frmACCS306_4.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmACCS306_4.frx":0550
   End
End
Attribute VB_Name = "frmACCS306_4"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS306_4"
Private Const SCREEN_ID = "ACCS306_4"
Private Const TITLE_NAME = "ข้อมูลเช็คทดแทนเช็คเดิม / เช็คจากการรับชำระ"

Private Enum GCOL
   C_CHEQUE_DATE
   C_CHEQUE_NO
   C_PAYEE
   C_CHEQUE_AMT
   C_REQ_NO
   C_RCP_NO
   C_CHEQUE_ID
   C_RV_CHEQUE_ID
   C_STATUS
   C_REF_CHEQUE_FLAG
   C_REF_REQ_FLAG
   C_BOOK_BANK_ID
   C_COUNT
End Enum

Private Const CA_REF_CHEQUE_FLAG_RCP = 0
Private Const CA_REF_CHEQUE_FLAG_REQ = 1
Private Const CA_CHEQUE_DATE_FROM = 0
Private Const CA_CHEQUE_DATE_TO = 1

Private mCArray As CgrdArray
Private mCGridEX As CGridEX

Private mRefChequeFlag As String
Private mRefReqFlag As String
Private mSelected As Boolean
Private mChequeID As String
Private mChequeNo As String
Private mChequeAmt As String
Private mPayee As String
Private mRvChequeID As String
Private mBookBankId As String

'###############################################
'##                                              Property                                                    ##
'###############################################

Public Property Let P_REF_CHEQUE_FLAG(value As String)
   mRefChequeFlag = value
End Property

Public Property Get P_SELECTED() As Boolean
   P_SELECTED = mSelected
End Property

Public Property Get P_CHEQUE_ID() As String
   P_CHEQUE_ID = mChequeID
End Property

Public Property Get P_CHEQUE_NO() As String
   P_CHEQUE_NO = mChequeNo
End Property

Public Property Get P_CHEQUE_AMT() As String
   P_CHEQUE_AMT = mChequeAmt
End Property

Public Property Get P_PAYEE() As String
   P_PAYEE = mPayee
End Property

Public Property Get P_RV_CHEQUE_ID() As String
   P_RV_CHEQUE_ID = mRvChequeID
End Property

Public Property Get P_REF_CHEQUE_FLAG() As String
   P_REF_CHEQUE_FLAG = mRefChequeFlag
End Property

Public Property Get P_REF_REQ_FLAG() As String
   P_REF_REQ_FLAG = mRefReqFlag
End Property
Public Property Get P_BOOK_BANK_ID() As String
   P_BOOK_BANK_ID = mBookBankId
End Property

'###############################################
'##                                          Form Event                                                  ##
'###############################################

Private Sub Form_Load()
On Error GoTo ErrHandle
    
   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   
   Call InitForm_Style(Me, blnSetGrid:=True)
   Call InitialGrid
   Call SetControlProperty
   Call SetTabIndex
   Call InitialData

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   Err.Raise gErrhandler.LastErrNo, "Form_Load", gErrhandler.LastErrMsg
End Sub

'###############################################
'##                                Command Button Event                                    ##
'###############################################

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If Not ValidateCondition Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SearchChequeEx Then
      GoTo BEFORE_EXIT
   End If
   
   cmdChoose.Enabled = True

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

Private Sub cmdClear_Click()
On Error GoTo ErrHandle
   
   Call ClearCondition
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdChoose_Click()
On Error GoTo ErrHandle
   
   Call ChooseClick
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdChoose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   
   mSelected = False
   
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

Private Sub cmdDate_Click(index As Integer)
On Error GoTo ErrHandle
   
   Call ClickCalendar(mskDate(index))
   
   mLock.UnlockUI
   If mskDate(index).Enabled Then
      mskDate(index).SetFocus
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Click")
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

'###############################################
'##                                     Common Event                                               ##
'###############################################

Private Sub grdData_DblClick()
On Error GoTo ErrHandle
   
   Call ChooseClick
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_Change(index As Integer)
On Error GoTo ErrHandle
   
   Call ClearGrid
   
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
   
   Call ClearGrid
   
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

Private Sub optRefChequeFlag_Click(index As Integer)
On Error GoTo ErrHandle
   
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optRefChequeFlag_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtChequeAmtFrom_Change()
On Error GoTo ErrHandle
   
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtChequeAmtFrom_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtChequeAmtFrom_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtChequeAmtFrom)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtChequeAmtFrom_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtChequeAmtTo_Change()
On Error GoTo ErrHandle
   
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtChequeAmtTo_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtChequeAmtTo_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtChequeAmtTo)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtChequeAmtTo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtChequeNoFrom_Change()
On Error GoTo ErrHandle
   
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtChequeNoFrom_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtChequeNoFrom_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtChequeNoFrom)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtChequeNoFrom_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtChequeNoTo_Change()
On Error GoTo ErrHandle
   
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtChequeNoTo_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtChequeNoTo_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtChequeNoTo)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtChequeNoTo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRcpNo_Change()
On Error GoTo ErrHandle

   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRcpNo_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRcpNo_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtRcpNo)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRcpNo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtReqNo_Change()
On Error GoTo ErrHandle
   
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtReqNo_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtReqNo_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtReqNo)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtReqNo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'###############################################
'##                                         Sub & Function                                            ##
'###############################################

Private Sub InitialGrid()
On Error GoTo ErrHandle
   
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, True, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่เช็ค", 12, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เช็ค", 12, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สั่งจ่าย", 30, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 18, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "อ้างอิงฎีกา", 14, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "อ้างอิงใบเสร็จฯ", 14, jgexAlignLeft)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "CHEQUE_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "RV_CHEQUE_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "STATUS", 0, jgexAlignCenter, , , False)

   m_TotalWidth = 100

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.Init(GCOL.C_COUNT)
   Call mCGridEX.InitObject(grdData, mCArray, , False)

   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InititalGrid")
   Err.Raise gErrhandler.LastErrNo, "InititalGrid", gErrhandler.LastErrMsg
End Sub

Private Sub SetControlProperty()
On Error GoTo ErrHandle
   
   Dim i As Integer
   
   Call ResetControlProperty(Me)
   
   For i = 0 To cmdDate.count - 1
      cmdDate(i).Picture = LoadResPicture("CALENDAR", 0)
   Next i
   
   txtRcpNo.maxLength = 20
   txtReqNo.maxLength = 20
   txtChequeNoFrom.maxLength = 8
   txtChequeNoTo.maxLength = 8
   
   txtChequeNoFrom.InputStyle = eNumberOnly
   txtChequeNoTo.InputStyle = eNumberOnly
   txtChequeAmtFrom.InputStyle = eCurrency
   txtChequeAmtTo.InputStyle = eCurrency
   
   txtChequeNoFrom.alignment = vbLeftJustify
   txtChequeNoTo.alignment = vbLeftJustify
   txtChequeAmtFrom.alignment = vbRightJustify
   txtChequeAmtTo.alignment = vbRightJustify
   
   txtChequeAmtFrom.MaxValue = 9999999999999.99
   txtChequeAmtTo.MaxValue = 9999999999999.99
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetControlProperty")
   Err.Raise gErrhandler.LastErrNo, "SetControlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle
   
   Dim index As Integer
   
   index = 0
   mskOrgCode.tabIndex = index
   index = index + 1
   cmdOrg.tabIndex = index
   index = index + 1
   optRefChequeFlag(CA_REF_CHEQUE_FLAG_RCP).tabIndex = index
   index = index + 1
   txtRcpNo.tabIndex = index
   index = index + 1
   optRefChequeFlag(CA_REF_CHEQUE_FLAG_REQ).tabIndex = index
   index = index + 1
   txtReqNo.tabIndex = index
   index = index + 1
   mskDate(CA_CHEQUE_DATE_FROM).tabIndex = index
   index = index + 1
   cmdDate(CA_CHEQUE_DATE_FROM).tabIndex = index
   index = index + 1
   mskDate(CA_CHEQUE_DATE_TO).tabIndex = index
   index = index + 1
   cmdDate(CA_CHEQUE_DATE_TO).tabIndex = index
   index = index + 1
   txtChequeNoFrom.tabIndex = index
   index = index + 1
   txtChequeNoTo.tabIndex = index
   index = index + 1
   txtChequeAmtFrom.tabIndex = index
   index = index + 1
   txtChequeAmtTo.tabIndex = index
   index = index + 1
   cmdSearch.tabIndex = index
   index = index + 1
   cmdClear.tabIndex = index
   index = index + 1
   grdData.tabIndex = index
   index = index + 1
   cmdChoose.tabIndex = index
   index = index + 1
   cmdExit.tabIndex = index
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   Err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub InitialData()
On Error GoTo ErrHandle
   
   Me.Caption = TITLE_NAME & " [" & SCREEN_ID & "]"
   Screen.MousePointer = vbDefault
   
   mSelected = False
   mskOrgCode.Enabled = False
   cmdOrg.Enabled = False
   cmdChoose.Enabled = False
   
   mskOrgCode.Text = Format_Org(gUser.ORG_FULLCODE)
   txtOrgName.Text = gUser.ORG_NAME
   mskOrgCode.tag = gUser.ORG_ID
   
   Select Case mRefChequeFlag
      Case REF_CHEQUE_FLAG_1
         optRefChequeFlag(CA_REF_CHEQUE_FLAG_REQ).value = True
         
         optRefChequeFlag(CA_REF_CHEQUE_FLAG_RCP).Enabled = False
         optRefChequeFlag(CA_REF_CHEQUE_FLAG_REQ).Enabled = True
         txtRcpNo.Enabled = False
         txtReqNo.Enabled = True
         
      Case REF_CHEQUE_FLAG_2
         optRefChequeFlag(CA_REF_CHEQUE_FLAG_RCP).value = True
         
         optRefChequeFlag(CA_REF_CHEQUE_FLAG_RCP).Enabled = True
         optRefChequeFlag(CA_REF_CHEQUE_FLAG_REQ).Enabled = False
         txtRcpNo.Enabled = True
         txtReqNo.Enabled = False
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitialData")
   Err.Raise gErrhandler.LastErrNo, "InitialData", gErrhandler.LastErrMsg
End Sub

Private Sub ClearCondition()
On Error GoTo ErrHandle
   
   Dim obj As control
   
   For Each obj In Me
      
      If TypeOf obj Is SmartTextBox Then
         If obj.name = txtOrgName.name And mskOrgCode.Enabled = False Then
            ' Do Nothing
         Else
            obj.Text = ""
            obj.tag = ""
         End If
      ElseIf TypeOf obj Is MaskEdBox Then
         If obj.name = mskOrgCode.name And mskOrgCode.Enabled = False Then
            ' Do Nothing
         Else
            obj.Text = ClearMskEd(obj)
            obj.tag = ""
         End If
      ElseIf TypeOf obj Is ComboBox Then
         obj.listindex = -1
      End If
   Next
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearCondition")
   Err.Raise gErrhandler.LastErrNo, "ClearCondition", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle
   
   If mCArray.ItemCount = 0 Then
      GoTo BEFORE_EXIT
   End If
   
   mCArray.Clear
   mCGridEX.Rebind
   
   cmdChoose.Enabled = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Sub ChooseClick()
On Error GoTo ErrHandle
   
   If mCArray.ItemCount <= 0 Then
      GoTo BEFORE_EXIT
   End If
   
   mSelected = True
   mChequeID = mCArray(grdData.Row, GCOL.C_CHEQUE_ID)
   mChequeNo = mCArray(grdData.Row, GCOL.C_CHEQUE_NO)
   mPayee = mCArray(grdData.Row, GCOL.C_PAYEE)
   mChequeAmt = Format_Number(mCArray(grdData.Row, GCOL.C_CHEQUE_AMT))
   mRvChequeID = mCArray(grdData.Row, GCOL.C_RV_CHEQUE_ID)
   mRefChequeFlag = mCArray(grdData.Row, GCOL.C_REF_CHEQUE_FLAG)
   mRefReqFlag = mCArray(grdData.Row, GCOL.C_REF_REQ_FLAG)
   mBookBankId = mCArray(grdData.Row, GCOL.C_BOOK_BANK_ID)
   
   Unload Me
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChooseClick")
   Err.Raise gErrhandler.LastErrNo, "ChooseClick", gErrhandler.LastErrMsg
End Sub

Private Function ValidateCondition() As Boolean
On Error GoTo ErrHandle
   
   Dim eErrType As Enum_ErrorType
   
   ValidateCondition = False
   
   If mskOrgCode.Text = gConstOrgFormat _
   And Len(txtRcpNo.Text) = 0 _
   And Len(txtReqNo.Text) = 0 _
   And mskDate(CA_CHEQUE_DATE_FROM).Text = gConstMskDate _
   And mskDate(CA_CHEQUE_DATE_TO).Text = gConstMskDate _
   And Len(txtChequeNoFrom.Text) = 0 _
   And Len(txtChequeNoTo.Text) = 0 _
   And Len(txtChequeAmtFrom.Text) = 0 _
   And Len(txtChequeAmtTo.Text) = 0 Then
      MsgBox GetMsg(Require_Condition), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If mskOrgCode.Enabled Then
         mskOrgCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Org_Ex(mskOrgCode, txtOrgName, lblOrg.Caption, True) Then
      mLock.UnlockUI
      If mskOrgCode.Enabled Then
         mskOrgCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If optRefChequeFlag(CA_REF_CHEQUE_FLAG_RCP).value = False And optRefChequeFlag(CA_REF_CHEQUE_FLAG_REQ).value = False Then
      MsgBox GetMsg(Reguire_optionButton, lblRefChequeFlag.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If optRefChequeFlag(CA_REF_CHEQUE_FLAG_RCP).Enabled Then
         optRefChequeFlag(CA_REF_CHEQUE_FLAG_RCP).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date_FromTo_Ex(mskDate(CA_CHEQUE_DATE_FROM), mskDate(CA_CHEQUE_DATE_TO), "วันที่เช็ค (จาก)", "วันที่เช็ค (ถึง)", False, False, False, eErrType) Then
      mLock.UnlockUI
      Select Case eErrType
         Case ERR_TYPE_FROM
            If mskDate(CA_CHEQUE_DATE_FROM).Enabled Then
               mskDate(CA_CHEQUE_DATE_FROM).SetFocus
            End If
         Case ERR_TYPE_TO
            If mskDate(CA_CHEQUE_DATE_TO).Enabled Then
               mskDate(CA_CHEQUE_DATE_TO).SetFocus
            End If
      End Select
      GoTo BEFORE_EXIT
   End If
   
  If Not AccValidate_Lengh(txtChequeNoFrom.Text, "เลขที่เช็ค (จาก) ", 7, 8, False, True) Then
      mLock.UnlockUI
      If txtChequeNoFrom.Enabled Then
         txtChequeNoFrom.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Number(txtChequeNoFrom.Text, "เลขที่เช็ค (จาก) ", False, True) Then
      mLock.UnlockUI
      If txtChequeNoFrom.Enabled Then
         txtChequeNoFrom.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
  If Not AccValidate_Lengh(txtChequeNoTo.Text, "เลขที่เช็ค (ถึง) ", 7, 8, False, True) Then
      mLock.UnlockUI
      If txtChequeNoTo.Enabled Then
         txtChequeNoTo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Number(txtChequeNoTo.Text, "เลขที่เช็ค (ถึง) ", False, True) Then
      mLock.UnlockUI
      If txtChequeNoTo.Enabled Then
         txtChequeNoTo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_TextBox_FromTo(txtChequeNoFrom, txtChequeNoTo, "เลขที่เช็ค (จาก) ", "เลขที่เช็ค (ถึง) ", False, False, TextBoxStyle_String, eErrType) Then
      mLock.UnlockUI
      Select Case eErrType
         Case ERR_TYPE_FROM
            If txtChequeNoFrom.Enabled Then
               txtChequeNoFrom.SetFocus
            End If
         Case ERR_TYPE_TO
            If txtChequeNoTo.Enabled Then
               txtChequeNoTo.SetFocus
            End If
      End Select
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_TextBox_FromTo(txtChequeAmtFrom, txtChequeAmtTo, "จำนวนเงิน (จาก) ", "จำนวนเงิน (ถึง) ", False, False, TextBoxStyle_Number, eErrType) Then
      mLock.UnlockUI
      Select Case eErrType
         Case ERR_TYPE_FROM
            If txtChequeAmtFrom.Enabled Then
               txtChequeAmtFrom.SetFocus
            End If
         Case ERR_TYPE_TO
            If txtChequeAmtTo.Enabled Then
               txtChequeAmtTo.SetFocus
            End If
      End Select
      GoTo BEFORE_EXIT
   End If
   
   ValidateCondition = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateCondition")
   Err.Raise gErrhandler.LastErrNo, "ValidateCondition", gErrhandler.LastErrMsg
End Function

Private Function SearchChequeEx() As Boolean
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
   
   Dim strOrgID As String
   Dim strRefChequeFlag
   Dim strRcpNo As String
   Dim strReqNo As String
   Dim strFromChequeDate As String
   Dim strToChequeDate As String
   Dim strFromChequeNo As String
   Dim strToChequeNo As String
   Dim strFromChequeAmt As String
   Dim strToChequeAmt As String

   SearchChequeEx = False
   
   strServiceName = "A3_SrhChequeEx"
   
   mCArray.Clear
   mCGridEX.Rebind

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strOrgID = mskOrgCode.tag
   strRefChequeFlag = IIf(optRefChequeFlag(CA_REF_CHEQUE_FLAG_RCP).value, REF_CHEQUE_FLAG_2, IIf(optRefChequeFlag(CA_REF_CHEQUE_FLAG_REQ).value, REF_CHEQUE_FLAG_1, ""))
   strRcpNo = txtRcpNo.Text
   strReqNo = txtReqNo.Text
   strFromChequeDate = DateDMY2YMD(mskDate(CA_CHEQUE_DATE_FROM).Text)
   strToChequeDate = DateDMY2YMD(mskDate(CA_CHEQUE_DATE_TO).Text)
   strFromChequeNo = txtChequeNoFrom.Text
   strToChequeNo = txtChequeNoTo.Text
   strFromChequeAmt = IIf(Len(txtChequeAmtFrom.Text) = 0, "", Format_Number(txtChequeAmtFrom.Text, 2, False))
   strToChequeAmt = IIf(Len(txtChequeAmtTo.Text) = 0, "", Format_Number(txtChequeAmtTo.Text, 2, False))
   
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", strOrgID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "REF_CHEQUE_FLAG", strRefChequeFlag) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "RCP_NO", strRcpNo) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "REQ_NO", strReqNo) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "FROM_CHEQUE_DATE", strFromChequeDate) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "TO_CHEQUE_DATE", strToChequeDate) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "FROM_CHEQUE_NO", strFromChequeNo) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "TO_CHEQUE_NO", strToChequeNo) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "FROM_CHEQUE_AMT", strFromChequeAmt) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "TO_CHEQUE_AMT", strToChequeAmt) Then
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
      
      Call .SetValue(GCOL.C_CHEQUE_ID, "CHEQUE_ID")
      Call .SetValue(GCOL.C_RV_CHEQUE_ID, "RV_CHEQUE_ID")
      Call .SetValue(GCOL.C_CHEQUE_NO, "CHEQUE_NO")
      Call .SetValue(GCOL.C_CHEQUE_DATE, "CHEQUE_DATE")
      Call .SetValue(GCOL.C_REQ_NO, "REQ_NO")
      Call .SetValue(GCOL.C_RCP_NO, "RCP_NO")
      Call .SetValue(GCOL.C_PAYEE, "PAYEE")
      Call .SetValue(GCOL.C_CHEQUE_AMT, "CHEQUE_AMT")
      Call .SetValue(GCOL.C_STATUS, "STATUS")
      Call .SetValue(GCOL.C_REF_CHEQUE_FLAG, "REF_CHEQUE_FLAG ")
      Call .SetValue(GCOL.C_REF_REQ_FLAG, "REF_REQ_FLAG")
      Call .SetValue(GCOL.C_REF_REQ_FLAG, "REF_REQ_FLAG")
      Call .SetValue(GCOL.C_BOOK_BANK_ID, "BOOK_BANK_ID")
      
      For i = 1 To lngRowCount
         strData(GCOL.C_CHEQUE_DATE) = ThaiDate(.GetValue(GCOL.C_CHEQUE_DATE))
         strData(GCOL.C_CHEQUE_NO) = .GetValue(GCOL.C_CHEQUE_NO)
         strData(GCOL.C_PAYEE) = .GetValue(GCOL.C_PAYEE)
         strData(GCOL.C_CHEQUE_AMT) = Format_Number(.GetValue(GCOL.C_CHEQUE_AMT))
         strData(GCOL.C_REQ_NO) = .GetValue(GCOL.C_REQ_NO)
         strData(GCOL.C_RCP_NO) = .GetValue(GCOL.C_RCP_NO)
         strData(GCOL.C_CHEQUE_ID) = .GetValue(GCOL.C_CHEQUE_ID)
         strData(GCOL.C_RV_CHEQUE_ID) = .GetValue(GCOL.C_RV_CHEQUE_ID)
         strData(GCOL.C_STATUS) = .GetValue(GCOL.C_STATUS)
         strData(GCOL.C_REF_CHEQUE_FLAG) = .GetValue(GCOL.C_REF_CHEQUE_FLAG)
         strData(GCOL.C_REF_REQ_FLAG) = .GetValue(GCOL.C_REF_REQ_FLAG)
         strData(GCOL.C_BOOK_BANK_ID) = .GetValue(GCOL.C_BOOK_BANK_ID)
         
         If Not mCArray.Add(strData) Then
            GoTo BEFORE_EXIT
         End If
      Next i
   End With
   
   mCGridEX.Rebind
   
   SearchChequeEx = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "SearchChequeEx")
   Err.Raise gErrhandler.LastErrNo, "SearchChequeEx", gErrhandler.LastErrMsg
End Function
