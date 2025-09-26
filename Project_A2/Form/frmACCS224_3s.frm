VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS224_3s 
   BackColor       =   &H80000014&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ข้อมูลลูกหนี้อุบัติเหต"
   ClientHeight    =   6720
   ClientLeft      =   105
   ClientTop       =   675
   ClientWidth     =   9780
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6720
   ScaleWidth      =   9780
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1845
      Left            =   30
      TabIndex        =   6
      Top             =   30
      Width           =   9675
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   1
         Left            =   7200
         Style           =   1  'Graphical
         TabIndex        =   20
         TabStop         =   0   'False
         Top             =   1410
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   0
         Left            =   2895
         Style           =   1  'Graphical
         TabIndex        =   0
         TabStop         =   0   'False
         Top             =   1410
         Width           =   375
      End
      Begin MSMask.MaskEdBox mskCardId 
         Height          =   315
         Left            =   6060
         TabIndex        =   19
         Top             =   690
         Width           =   1425
         _ExtentX        =   2514
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   17
         Mask            =   "#-####-#####-##-#"
         PromptChar      =   "_"
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   375
         Left            =   8250
         TabIndex        =   7
         Top             =   780
         Width           =   1275
      End
      Begin EMS.SmartTextBox txtDebtorName 
         Height          =   315
         Left            =   1800
         TabIndex        =   9
         Top             =   690
         Width           =   2505
         _ExtentX        =   4419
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
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Left            =   2580
         TabIndex        =   12
         Top             =   330
         Width           =   5505
         _ExtentX        =   9710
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
      Begin EMS.SmartTextBox txtOrgCode 
         Height          =   315
         Left            =   1800
         TabIndex        =   13
         TabStop         =   0   'False
         Top             =   330
         Width           =   735
         _ExtentX        =   1296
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
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   375
         Left            =   8250
         TabIndex        =   8
         Top             =   330
         Width           =   1275
      End
      Begin EMS.SmartTextBox txtOweDocNo 
         Height          =   315
         Left            =   1800
         TabIndex        =   14
         Top             =   1050
         Width           =   2505
         _ExtentX        =   4419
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
      Begin EMS.SmartTextBox txtInstalmentDocNo 
         Height          =   315
         Left            =   6060
         TabIndex        =   16
         Top             =   1050
         Width           =   1995
         _ExtentX        =   3519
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
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   0
         Left            =   1785
         TabIndex        =   2
         Top             =   1410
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
         Left            =   6060
         TabIndex        =   1
         Top             =   1410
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
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "วันที่เริ่มผ่อนชำระ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   495
         TabIndex        =   22
         Top             =   1455
         Width           =   1245
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึงวันที่"
         Height          =   195
         Left            =   5505
         TabIndex        =   21
         Top             =   1455
         Width           =   495
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลขที่สัญญาผ่อนชำระ"
         Height          =   195
         Left            =   4545
         TabIndex        =   18
         Top             =   1050
         Width           =   1455
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลขประจำตัวประชาชน"
         Height          =   195
         Left            =   4440
         TabIndex        =   17
         Top             =   690
         Width           =   1560
      End
      Begin VB.Label lblName 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลขที่หนังสือรับสภาพหนี้"
         Height          =   195
         Left            =   90
         TabIndex        =   15
         Top             =   1050
         Width           =   1650
      End
      Begin VB.Label lblLocation 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ลูกหนี้ของหน่วยงาน"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   375
         TabIndex        =   11
         Top             =   330
         Width           =   1365
      End
      Begin VB.Label lblDoc_NO 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ชื่อลูกหนี้"
         Height          =   195
         Left            =   1125
         TabIndex        =   10
         Top             =   690
         Width           =   615
      End
   End
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   30
      TabIndex        =   4
      Top             =   6300
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   8370
      TabIndex        =   3
      Top             =   6300
      Width           =   1335
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4335
      Left            =   30
      TabIndex        =   5
      Top             =   1890
      Width           =   9675
      _ExtentX        =   17066
      _ExtentY        =   7646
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
      FormatStyle(1)  =   "frmACCS224_3s.frx":0000
      FormatStyle(2)  =   "frmACCS224_3s.frx":00E0
      FormatStyle(3)  =   "frmACCS224_3s.frx":023C
      FormatStyle(4)  =   "frmACCS224_3s.frx":02EC
      FormatStyle(5)  =   "frmACCS224_3s.frx":03A0
      FormatStyle(6)  =   "frmACCS224_3s.frx":0478
      FormatStyle(7)  =   "frmACCS224_3s.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmACCS224_3s.frx":0550
   End
End
Attribute VB_Name = "frmACCS224_3s"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmACCS224_3s"
Private Const SCREEN_ID = "ACCS224_3s"
Private Const TITLE_NAME = "ข้อมูลลูกหนี้อุบัติเหตุ"


'Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ตั้งหนี้", 2, jgexAlignCenter)
'Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อลูกหนี้", 4, jgexAlignLeft)
'Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขประจำตัวประชาชนลูกหนี้", 4, jgexAlignCenter)
'Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่หนังสือรับสภาพหนี้", 4, jgexAlignLeft)
'Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่สัญญาผ่อนชำระ", 4, jgexAlignLeft)
'Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ตั้งหนี้", 3, jgexAlignRight)
'Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ชำระแล้ว", 3, jgexAlignRight)
'Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "คงเหลือ", 3, jgexAlignRight)


Private Enum col
   INDEBTED_DATE
   DEBTOR_NAME
   Card_ID
   OWE_DOC_NO
   INSTALMENT_DOC_NO
   OWE_AMT
   MAX_PAY_AMT
   REMAIN_AMT
   DEBTOR_ID
   count
End Enum

Private mcGridEX As CGridEX
Private mCArray As CgrdArray
Private mLock As ClsLockUI
Private bFromLoad As Boolean
Private mDebtorName As String
Private mDebtorId As String
Private mCancel As Boolean
Private mRevenueTypeId As String
Private mCardId As String

Public Property Get pDebtorName() As String
   pDebtorName = mDebtorName
End Property
Public Property Get pDebtorId() As String
   pDebtorId = mDebtorId
End Property
Public Property Get pCardId() As String
   pCardId = mCardId
End Property
Public Property Let pRevenueTypeId(sVal As String)
   mRevenueTypeId = sVal
End Property
Public Property Get pCancel() As Boolean
   pCancel = mCancel
End Property

'================================= Sub Program =================================

Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub


Private Sub InitGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mcGridEX = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ตั้งหนี้", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อลูกหนี้", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขประจำตัวประชาชนลูกหนี้", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่หนังสือรับสภาพหนี้", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่สัญญาผ่อนชำระ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ตั้งหนี้", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ชำระแล้ว", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "คงเหลือ", 3, jgexAlignRight)
      
      
   m_TotalWidth = 18
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   
   Call mCArray.Init(col.count)
     
   Call mcGridEX.InitObject(grdData, mCArray, , False)

   mcGridEX.AutoSortColumn = False
   mcGridEX.NotColumnResize = True


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub



Private Sub cmdClear_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClearField
   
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

Private Sub ClearGrid()
On Error GoTo ErrHandle
   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mcGridEX.Rebind
   End If
   cmdSelect.Enabled = False
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub
Private Sub ClearField()
On Error GoTo ErrHandle
Dim ctrl As control
   
   For Each ctrl In Me.Controls
      Call ClearControlData(ctrl)
   Next ctrl
   
   Call ClearGrid
   Call SetDefaultControl
   cmdSelect.Enabled = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub
Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
   Dim errType As Enum_ErrorType
   

   If Not AccValidate_Lengh(txtDebtorName.Text, "ชื่อลูกหนี้", 1, 100) Then
      mLock.UnlockUI
      txtDebtorName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_CardID(mskCardId.Text, "เลขประจำตัวประชาชน") Then
      mLock.UnlockUI
      mskCardId.SetFocus
      GoTo BEFORE_EXIT
   End If
      
   If Not AccValidate_Lengh(txtOweDocNo.Text, "เลขที่หนังสือรับสภาพหนี้", 1, 50) Then
      mLock.UnlockUI
      txtOweDocNo.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not AccValidate_Lengh(txtInstalmentDocNo.Text, "เลขที่สัญญาผ่อนชำระ", 1, 50) Then
      mLock.UnlockUI
      txtInstalmentDocNo.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not AccValidate_Date_FromTo(mskDate(0).Text, mskDate(1).Text, "วันที่เอกสาร", "ถึงวันที่", , , , errType) Then
      mLock.UnlockUI
      If errType = ERR_TYPE_FROM Then
         If ChkSetFocus(mskDate(0)) Then mskDate(0).SetFocus
      Else
         If ChkSetFocus(mskDate(1)) Then mskDate(1).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   ValidateData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub cmdDate_Click(index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If


   Call ClickCalendar(mskDate(index))
   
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

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not ValidateData Then GoTo BEFORE_EXIT
   cmdSelect.Enabled = A2_LstFatalityDebtorForRcp
   
   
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

Private Sub cmdSelect_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call SelectData
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSelect_Click")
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
   Call InitForm_Style(Me, True, True, True)
   Me.Caption = TITLE_NAME & " [" & SCREEN_ID & "]"


   Call CenterForm(Me)
   Call SetUI
   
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

Private Sub SetUI()
On Error GoTo ErrHandle
   
   Dim i As Integer
   Set mcGridEX = New CGridEX
   Set mCArray = New CgrdArray
   
   mCancel = True
   
   For i = 0 To cmdDate.count - 1
      cmdDate(i).Picture = LoadResPicture("CALENDAR", 0)
   Next
   
   Call InitGrid
   i = 0
   
   Call SetSmartTextBoxProperty(txtOrgCode, i, True, , , Align_Center)
   Call SetSmartTextBoxProperty(txtOrgName, i, True)
   Call SetSmartTextBoxProperty(txtDebtorName, i, , , 100)
   Call SetCtrlProperty(mskCardId, i)
   Call SetSmartTextBoxProperty(txtOweDocNo, i, , , 50)
   Call SetSmartTextBoxProperty(txtInstalmentDocNo, i, , , 50)
   Call SetCtrlProperty(mskDate(0), i)
   Call SetCtrlProperty(cmdDate(0), i)
   Call SetCtrlProperty(mskDate(1), i)
   Call SetCtrlProperty(cmdDate(1), i)
   
   Call SetCtrlProperty(cmdSearch, i)
   Call SetCtrlProperty(cmdClear, i)
   Call SetCtrlProperty(grdData, i)
   Call SetCtrlProperty(cmdSelect, i)
   Call SetCtrlProperty(cmdExit, i)
   
   Call SetDefaultControl
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetUI")
   err.Raise gErrhandler.LastErrNo, "SetUI", gErrhandler.LastErrMsg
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


Private Sub grdData_DblClick()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call SelectData
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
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




Private Sub txtBidderName_Change()
On Error GoTo ErrHandle
   
   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBidderName_Change")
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

Private Sub txtDebtorName_Change()
On Error GoTo ErrHandle
   
   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDebtorName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SelectData()
On Error GoTo ErrHandle
   Dim row As Long
   
   row = grdData.row
   
   If row < 1 Or mCArray.ItemCount <= 0 Then GoTo BEFORE_EXIT
   mDebtorName = mCArray(row, col.DEBTOR_NAME)
   mDebtorId = mCArray(row, col.DEBTOR_ID)
   mCardId = mCArray(row, col.Card_ID)
   mCancel = False
   Me.Hide
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectData")
   err.Raise gErrhandler.LastErrNo, "SelectData", gErrhandler.LastErrMsg
End Sub




Private Function A2_LstFatalityDebtorForRcp() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim rowcount As Long
   Dim sData As String
   Dim i As Long
   Dim pCode As String
   Dim cls As clsPipeData
   Dim pData() As String
   
   
   A2_LstFatalityDebtorForRcp = False
   pSASD = gSaSc.SASDAlloc
   mCArray.Clear
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A2_LstFatalityDebtorForRcp", pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then
      mLock.UnlockUI
      If txtDebtorName.Enabled Then txtDebtorName.SetFocus
      GoTo BEFORE_EXIT
   End If

   rowcount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))
   Set cls = New clsPipeData


   Call cls.Init(gSaSc, columnpipe, rowcount, col.count, rcode)
      
  
   Call cls.SetValue(col.INDEBTED_DATE, "INDEBTED_DATE")
   Call cls.SetValue(col.Card_ID, "CARD_ID")
   Call cls.SetValue(col.DEBTOR_NAME, "DEBTOR_NAME")
   Call cls.SetValue(col.OWE_DOC_NO, "OWE_DOC_NO")
   Call cls.SetValue(col.INSTALMENT_DOC_NO, "INSTALMENT_DOC_NO")
   Call cls.SetValue(col.OWE_AMT, "OWE_AMT")
   Call cls.SetValue(col.MAX_PAY_AMT, "MAX_PAY_AMT")
   Call cls.SetValue(col.REMAIN_AMT, "REMAIN_AMT")
   Call cls.SetValue(col.DEBTOR_ID, "DEBTOR_ID")
   
   For i = 0 To rowcount - 1
      ReDim pData(0 To col.count) As String
      pData(col.INDEBTED_DATE) = ThaiDate(cls.GetValue(col.INDEBTED_DATE))
      pData(col.Card_ID) = Format_CardID(cls.GetValue(col.Card_ID))
      pData(col.DEBTOR_NAME) = cls.GetValue(col.DEBTOR_NAME)
      pData(col.OWE_DOC_NO) = cls.GetValue(col.OWE_DOC_NO)
      pData(col.INSTALMENT_DOC_NO) = cls.GetValue(col.INSTALMENT_DOC_NO)
      pData(col.OWE_AMT) = Format_Money(cls.GetValue(col.OWE_AMT))
      pData(col.MAX_PAY_AMT) = Format_Money(cls.GetValue(col.MAX_PAY_AMT))
      pData(col.REMAIN_AMT) = Format_Money(cls.GetValue(col.REMAIN_AMT))
      pData(col.DEBTOR_ID) = cls.GetValue(col.DEBTOR_ID)
      
      mCArray.Add pData
   Next i
   
   
   A2_LstFatalityDebtorForRcp = True
BEFORE_EXIT:
   mcGridEX.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_LstFatalityDebtorForRcp")
   err.Raise gErrhandler.LastErrNo, "A2_LstFatalityDebtorForRcp", gErrhandler.LastErrMsg
End Function



Private Function AddVar(pSASD As Long) As Boolean
On Error GoTo ErrHandle

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.org_id) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DEBTOR_NAME", txtDebtorName.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CARD_ID", UnFormat_CardID(mskCardId.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "OWE_DOC_NO", txtOweDocNo.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "INSTALMENT_DOC_NO", txtInstalmentDocNo.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "START_PDATE_FR", DateDMY2YMD(mskDate(0).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "START_PDATE_TO", DateDMY2YMD(mskDate(1).Text)) Then GoTo BEFORE_EXIT
  
   AddVar = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVar")
   err.Raise gErrhandler.LastErrNo, "AddVar", gErrhandler.LastErrMsg
End Function



Private Sub SetDefaultControl()
On Error GoTo ErrHandle
   
   txtOrgCode.Text = Format_Org(gUser.org_fullcode)
   txtOrgName.Text = gUser.org_name
   cmdSelect.Enabled = False
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetDefaultControl")
   err.Raise gErrhandler.LastErrNo, "SetDefaultControl", gErrhandler.LastErrMsg
End Sub

Private Sub mskCardId_Change()
On Error GoTo ErrHandle
   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskCardId_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskCardId_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskCardId)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskCardId_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtBudgetYear_Change()
On Error GoTo ErrHandle

   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBudgetYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtInstalmentDocNo_Change()
On Error GoTo ErrHandle

   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtInstalmentDocNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtOweDocNo_Change()
On Error GoTo ErrHandle
   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtOweDocNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

