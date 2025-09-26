VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS273_2 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Form1"
   ClientHeight    =   7020
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   10560
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7020
   ScaleWidth      =   10560
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame2 
      BackColor       =   &H00E8EFE0&
      Caption         =   "ผู้ตรวจทาน"
      Height          =   1485
      Left            =   5325
      TabIndex        =   4
      Top             =   5010
      Width           =   5145
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   0
         Left            =   2295
         Style           =   1  'Graphical
         TabIndex        =   12
         TabStop         =   0   'False
         Top             =   1005
         Width           =   375
      End
      Begin EMS.SmartTextBox txtVerifyPos 
         Height          =   315
         Left            =   1005
         TabIndex        =   13
         Top             =   645
         Width           =   2835
         _ExtentX        =   5001
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   100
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
      Begin MSMask.MaskEdBox MskDate 
         Height          =   315
         Index           =   0
         Left            =   1005
         TabIndex        =   14
         Top             =   1005
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.ComboSelect cboVerifyName 
         Height          =   315
         Left            =   1005
         TabIndex        =   15
         Top             =   300
         Width           =   2925
         _ExtentX        =   5159
         _ExtentY        =   556
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         RoleName        =   "ผู้ตรวจทาน"
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้ตรวจทาน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   120
         TabIndex        =   18
         Top             =   300
         Width           =   780
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ตำแหน่ง"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   300
         TabIndex        =   17
         Top             =   645
         Width           =   600
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   585
         TabIndex        =   16
         Top             =   1005
         Width           =   315
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00E8EFE0&
      Caption         =   "ผู้จัดทำ"
      Height          =   1485
      Left            =   150
      TabIndex        =   3
      Top             =   5010
      Width           =   5145
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   1
         Left            =   2115
         Style           =   1  'Graphical
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   1020
         Width           =   375
      End
      Begin EMS.SmartTextBox txtCreatePos 
         Height          =   315
         Left            =   825
         TabIndex        =   6
         Top             =   675
         Width           =   2835
         _ExtentX        =   5001
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   100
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
      Begin MSMask.MaskEdBox MskDate 
         Height          =   315
         Index           =   1
         Left            =   825
         TabIndex        =   7
         Top             =   1035
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.ComboSelect cboCreateName 
         Height          =   315
         Left            =   825
         TabIndex        =   8
         Top             =   330
         Width           =   2925
         _ExtentX        =   5159
         _ExtentY        =   556
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         RoleName        =   "ผู้จัดทำ"
      End
      Begin VB.Label lblApprRole 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้จัดทำ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   240
         TabIndex        =   11
         Top             =   330
         Width           =   480
      End
      Begin VB.Label Label53 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ตำแหน่ง"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   120
         TabIndex        =   10
         Top             =   675
         Width           =   600
      End
      Begin VB.Label Label51 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   405
         TabIndex        =   9
         Top             =   1035
         Width           =   315
      End
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "ส่งฝ่ายบัญชี"
      Height          =   375
      Left            =   7470
      TabIndex        =   2
      Top             =   6570
      Width           =   1680
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   9240
      TabIndex        =   0
      Top             =   6570
      Width           =   1230
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4845
      Left            =   135
      TabIndex        =   1
      Top             =   60
      Width           =   10335
      _ExtentX        =   18230
      _ExtentY        =   8546
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      TabKeyBehavior  =   1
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
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmEMSS273_2.frx":0000
      FormatStyle(2)  =   "frmEMSS273_2.frx":00E0
      FormatStyle(3)  =   "frmEMSS273_2.frx":023C
      FormatStyle(4)  =   "frmEMSS273_2.frx":02EC
      FormatStyle(5)  =   "frmEMSS273_2.frx":03A0
      FormatStyle(6)  =   "frmEMSS273_2.frx":0478
      FormatStyle(7)  =   "frmEMSS273_2.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmEMSS273_2.frx":0550
   End
End
Attribute VB_Name = "frmEMSS273_2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS273_2"
Private Const SCREEN_ID = "EMSS273_2"
Private Const TITLE_NAME = "ยืนยันส่งฝ่ายบัญชี"
Private msData() As String
Private mlRowCount As Long
Private m_lMousePointer As Long
Private mArray As CgrdArray
Private mGridEX As CGridEX
  
Private Const CONS2_COL_CHK = 0
Private Const CONS2_COL_SEQ = 1
Private Const CONS2_COL_RENTER_NAME = 2
Private Const CONS2_COL_DOC_NO = 3
Private Const CONS2_COL_DOC_DATE = 4
Private Const CONS2_COL_INSTAL_NO = 5
Private Const CONS2_COL_INSTAL_FROM_DATE = 6
Private Const CONS2_COL_INSTAL_TO_DATE = 7
Private Const CONS2_COL_NET_INSTAL_RENT_AMT = 8
Private Const CONS2_COL_OT_AMT = 9
Private Const CONS2_COL_RENT_AMT = 10
Private Const CONS2_COL_DRIVE_AMT = 11
Private Const CONS2_COL_DISCOUNT_AMT = 12
Private Const CONS2_COL_VAT_AMT = 13
Private Const CONS2_COL_FINE_AMT = 14
Private Const CONS2_COL_NET_RENT_AMT = 15
Private Const CONS2_COL_ADJ_RENT_NO = 16
Private Const CONS2_COL_SIGN_CREATE_NAME = 17
Private Const CONS2_COL_SIGN_CREATE_DATE = 18
Private Const CONS2_COL_SIGN_VERIFY_NAME = 19
Private Const CONS2_COL_SIGN_VERIFY_DATE = 20
Private Const CONS2_COL_CAL_INSTAL_RENT_ID = 21
Private Const CONS2_COL_INSTAL_ID = 22
Private Const CONS2_COL_RENT_ID = 23
Private Const CONS2_COL_RENTER_ID = 24
Private Const CONS2_COL_RENTER_TYPE = 25
Private Const CONS2_COL_BUDGET_EQUIP_TYPE = 26
Private Const CONS2_COL_INSTAL_RENT_DAYS = 27
Private Const CONS2_COL_DISCOUNT_PERCENT = 28
Private Const CONS2_COL_VAT_PERCENT = 29
Private Const CONS2_COL_ADJ_RENT_ID = 30
Private Const CONS2_COL_SIGN_CREATE_POS = 31
Private Const CONS2_COL_SIGN_VERIFY_POS = 32
Private Const CONS2_COL_VAT_FLAG = 33
Private Const CONS2_COL_COUNT = 34
   
Private Enum COL_F
   ADJ_RENT_NO_F
   RENTER_NAME_F
   DOC_NO_F
   DOC_DATE_F
   INSTAL_NO_F
   CAL_STATUS_F
   count
End Enum
Private bLoadComplete As Boolean
Private Cancel As Boolean
Private mPSASD As Long
Private mCAL_INSTAL_RENT_ID() As String
Private mOrgCodeFrom As String
Private mOrgCodeTo As String

Public Property Let ORG_CODE_FROM(value As String)
   mOrgCodeFrom = value
End Property

Public Property Let ORG_CODE_TO(value As String)
   mOrgCodeTo = value
End Property
Public Property Let CAL_INSTAL_RENT_ID(value() As String)
   mCAL_INSTAL_RENT_ID = value

End Property
Public Property Let SetPSASD(value As Long)
   mPSASD = value
End Property
Public Property Get LoadComplete() As Boolean
   LoadComplete = bLoadComplete
End Property
Public Property Get CancelClick() As Boolean
   CancelClick = Cancel
End Property
Private Sub InitGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

   Call Grid_Init_Default(grdData, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditCheckBox, "", 3, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้เช่า", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่สัญญาเช่า", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลงวันที่", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "งวดที่", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รอบเก็บเงิน จากวันที่", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ถึงวันที่", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเช่าตามสัญญาเช่า", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเช่าที่ทำงานเกินเวลา", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเช่าจากการคำนวณ", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าพนักงานขับ / ควบคุม", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ส่วนลด", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "Vat (บาท)", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าปรับ", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รวมค่าเช่าที่เรียกเก็บ", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "แก้ไขค่าเช่าครั้งที่", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้จัดทำ", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จัดทำ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้ตรวจสอบ", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ตรวจสอบ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "CAL_INSTAL_RENT_ID", 2, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "INSTAL_ID", 2, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "RENT_ID", 2, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "RENTER_ID", 2, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "RENTER_TYPE", 2, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "BUDGET_EQUIP_TYPE", 2, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "INSTAL_RENT_DAYS", 2, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "DISCOUNT_PERCENT", 2, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "VAT_PERCENT", 2, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ADJ_RENT_ID", 2, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "SIGN_CREATE_POS", 2, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "SIGN_VERIFY_POS", 2, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "VAT_FLAG", 2, jgexAlignCenter, , , False)
   
   m_TotalWidth = 26

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)

   Call mArray.init(CONS2_COL_COUNT)

   Call mGridEX.InitObject(grdData, mArray, , False)
    
   grdData.Columns(CONS2_COL_CHK + 1).Width = 435
   grdData.Columns(CONS2_COL_SEQ + 1).Width = 765
   grdData.Columns(CONS2_COL_RENTER_NAME + 1).Width = 2505
   grdData.Columns(CONS2_COL_DOC_NO + 1).Width = 1500
   grdData.Columns(CONS2_COL_DOC_DATE + 1).Width = 1140
   grdData.Columns(CONS2_COL_INSTAL_NO + 1).Width = 765
   grdData.Columns(CONS2_COL_INSTAL_FROM_DATE + 1).Width = 1710
   grdData.Columns(CONS2_COL_INSTAL_TO_DATE + 1).Width = 1035
   
   grdData.Columns(CONS2_COL_NET_INSTAL_RENT_AMT + 1).Width = 1710
   grdData.Columns(CONS2_COL_OT_AMT + 1).Width = 1750
   grdData.Columns(CONS2_COL_RENT_AMT + 1).Width = 1695
   grdData.Columns(CONS2_COL_DRIVE_AMT + 1).Width = 2085
   grdData.Columns(CONS2_COL_DISCOUNT_AMT + 1).Width = 1020
   grdData.Columns(CONS2_COL_VAT_AMT + 1).Width = 1125
   grdData.Columns(CONS2_COL_FINE_AMT + 1).Width = 1275
   grdData.Columns(CONS2_COL_NET_RENT_AMT + 1).Width = 1785
   grdData.Columns(CONS2_COL_ADJ_RENT_NO + 1).Width = 1440
   grdData.Columns(CONS2_COL_SIGN_CREATE_NAME + 1).Width = 2010
   grdData.Columns(CONS2_COL_SIGN_CREATE_DATE + 1).Width = 1080
   grdData.Columns(CONS2_COL_SIGN_VERIFY_NAME + 1).Width = 1110
   grdData.Columns(CONS2_COL_SIGN_VERIFY_DATE + 1).Width = 1185


   mGridEX.Prompt_Add (1)
   mGridEX.AutoSortColumn = False
   mGridEX.NotColumnResize = True

   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub cboCreateName_Change()
On Error GoTo ErrHandle

   txtCreatePos.Text = cboCreateName.Text2

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboCreateName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboCreateName_Click()
On Error GoTo ErrHandle

   txtCreatePos.Text = cboCreateName.Text2

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboCreateName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboVerifyName_Change()
On Error GoTo ErrHandle

   txtVerifyPos.Text = cboVerifyName.Text2

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboVerifyName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboVerifyName_Click()
On Error GoTo ErrHandle

   txtVerifyPos.Text = cboVerifyName.Text2

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboVerifyName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClose_Click()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClose_Click")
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

Private Sub cmdDate_GotFocus(Index As Integer)
On Error GoTo ErrHandle
  
   Call SetHighLightMaskEdBox(mskDate(Index))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim sDetail As String
   sDetail = "ยืนยันส่งฝ่ายบัญชี"
   If Not ValidateData Then GoTo BEFORE_EXIT
   If MsgBox(GetMsg(Confirmation, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If
   If Not SendInstal Then GoTo BEFORE_EXIT
  
   Cancel = False
   Me.Hide
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSave_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
ValidateData = False
Dim cls As clsValidateCboOfficer

Set cls = New clsValidateCboOfficer
   ValidateData = False
   If Trim$(cboCreateName.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ผู้จัดทำ", "กรุณาระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If cboCreateName.Enabled Then cboCreateName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtCreatePos.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ตำแหน่งผู้จัดทำ", "กรุณาระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtCreatePos.Enabled Then txtCreatePos.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(1).Text, True, , "วันที่จัดทำ") Then
      mLock.UnlockUI
      mskDate(1).SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(cboVerifyName.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ผู้ตรวจทาน", "กรุณาระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If cboVerifyName.Enabled Then cboVerifyName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtVerifyPos.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ตำแหน่งผู้ตรวจทาน", "กรุณาระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtVerifyPos.Enabled Then txtVerifyPos.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(0).Text, True, , "วันที่ผู้ตรวจทาน") Then
      mLock.UnlockUI
      mskDate(1).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   Call cls.AddCombo(cboCreateName)
   Call cls.AddCombo(cboVerifyName)
   
   If Not cls.Validate Then GoTo BEFORE_EXIT


ValidateData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "VAlidateData")
   Err.Raise gErrhandler.LastErrNo, "VAlidateData", gErrhandler.LastErrMsg
End Function

Private Function SendInstal() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim i As Long
Dim pMsgUpdateCalRent As String

   SendInstal = False
   pSASD = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   
   If Not SASDAddVar(gSASc, pSASD, "SIGN_CREATE_NAME", Trim$(cboCreateName.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "SIGN_CREATE_POS", Trim$(txtCreatePos.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "SIGN_CREATE_DATE", DateDMY2YMD(mskDate(1).Text)) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, pSASD, "SIGN_VERIFY_NAME", Trim$(cboVerifyName.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "SIGN_VERIFY_POS", Trim$(txtVerifyPos.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "SIGN_VERIFY_DATE", DateDMY2YMD(mskDate(0).Text)) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", gUserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_CENTER", gUser.Org_Center) Then GoTo BEFORE_EXIT
   For i = 0 To mArray.ItemCount - 1
      If Not SASDAddVar_Array(gSASc, pSASD, "CAL_INSTAL_RENT_ID", mArray(i + 1, CONS2_COL_CAL_INSTAL_RENT_ID), i) Then GoTo BEFORE_EXIT
   Next i
   
   If Not SASDAddVar(gSASc, pSASD, "ROW_COUNT", i) Then GoTo BEFORE_EXIT
   

   If Not CallService(gSASc, "E2_SendInstalRent", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Load_Data_Fail) Then GoTo BEFORE_EXIT

   pMsgUpdateCalRent = gSASc.SASDGetValue(rcode, "UPDATE_CAL_RENT")
   If pMsgUpdateCalRent <> "" Then
      Call MsgBox(pMsgUpdateCalRent, vbInformation, MSG_TITLE_INFORMATION)
   End If

   'Check data
   If Not SASDShow_Return_None(gSASc, rcode) Then GoTo BEFORE_EXIT
   
SendInstal = True
BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "SendInstal")
   Err.Raise gErrhandler.LastErrNo, "SendInstal", gErrhandler.LastErrMsg
End Function

Private Sub Form_Load()
 Set mLock = New clsLockUI
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call InitForm_Style(Me, True, True, True)
   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
      
   cboCreateName.Clone = gCboOfficer
   cboCreateName.LockLevel = cbsOffice
   cboVerifyName.Clone = gCboOfficer
   cboVerifyName.LockLevel = cbsOffice
   
   Set mArray = New CgrdArray
   Set mGridEX = New CGridEX
   Call InitGrid
   bLoadComplete = LoadData
   Cancel = True
   
   cmdDate(0).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(1).Picture = LoadResPicture("CALENDAR", 0)

   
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

Private Function LoadData(Optional confFlag As String = "N") As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim cls As clsPipeData
Dim msg As String
Dim mtpMsg As String
Dim i As Long

   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   For i = 0 To UBound(mCAL_INSTAL_RENT_ID)
      If Not SASDAddVar_Array(gSASc, pSASD, "CAL_INSTAL_RENT_ID", mCAL_INSTAL_RENT_ID(i), i) Then GoTo BEFORE_EXIT
   Next i


   If Not SASDAddVar(gSASc, pSASD, "CONFIRM_FLAG", confFlag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_FULLCODE", mOrgCodeFrom) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_CENTER", gUser.Org_Center) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, pSASD, "ROW_COUNT", i) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSASc, "E2_LstCalForSend", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Get(gSASc, rcode) Then GoTo BEFORE_EXIT
   
   If gSASc.SASDGetValue(rcode, "CONFIRM_FLAG") <> "" Then
      Rowcount = val(gSASc.SASDGetValue(rcode, "ROW_COUNT"))
      Set cls = New clsPipeData
      If Not cls.init(gSASc, ColumnPipe, Rowcount, COL_F.count, rcode) Then GoTo BEFORE_EXIT
      
      
      Call cls.SetValue(COL_F.ADJ_RENT_NO_F, "ADJ_RENT_NO_F")
      Call cls.SetValue(COL_F.CAL_STATUS_F, "CAL_STATUS_F")
      Call cls.SetValue(COL_F.DOC_DATE_F, "DOC_DATE_F")
      Call cls.SetValue(COL_F.DOC_NO_F, "DOC_NO_F")
      Call cls.SetValue(COL_F.INSTAL_NO_F, "INSTAL_NO_F")
      Call cls.SetValue(COL_F.RENTER_NAME_F, "RENTER_NAME_F")
      msg = "มีสัญญาเช่าที่ครบกำหนด แต่ไม่ได้ทำการส่งฝ่ายบัญชี ดังนี้" & vbNewLine
      For i = 1 To Rowcount
         If i > 1 Then msg = msg & vbNewLine
         msg = msg & i & ". "
         msg = msg & "สัญญาเช่าเลขที่ " & cls.GetValue(COL_F.DOC_NO_F)
         msg = msg & " ลงวันที่ " & ThaiDate(cls.GetValue(COL_F.DOC_DATE_F))
         mtpMsg = cls.GetValue(COL_F.ADJ_RENT_NO_F)
         msg = msg & IIf(mtpMsg <> "", " งวดที่" & mtpMsg, "")
         mtpMsg = cls.GetValue(COL_F.ADJ_RENT_NO_F)
         msg = msg & IIf(mtpMsg <> "", " แก้ไขค่าเช่าครั้งที่" & mtpMsg, "")
         msg = msg & " (" & cls.GetValue(COL_F.CAL_STATUS_F) & ")"
      Next i
      msg = msg & vbNewLine & "ต้องการส่งค่าเช่าไปฝ่ายบัญชีหรือไม่"
      If Not MsgBox(msg, vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION, , , True) = vbYes Then GoTo BEFORE_EXIT
      
      Call CallSASDFree(gSASc, pSASD, rcode)
      LoadData = LoadData("Y")
      GoTo BEFORE_EXIT
   End If

   cboCreateName.Text = gSASc.SASDGetValue(rcode, "SIGN_CREATE_NAME")
   txtCreatePos.Text = gSASc.SASDGetValue(rcode, "SIGN_CREATE_POS")
   cboVerifyName.Text = gSASc.SASDGetValue(rcode, "SIGN_VERIFY_NAME")
   txtVerifyPos.Text = gSASc.SASDGetValue(rcode, "SIGN_VERIFY_POS")

   mskDate(1).Text = IIf(gSASc.SASDGetValue(rcode, "CUR_DATE") <> "", ThaiDate(gSASc.SASDGetValue(rcode, "CUR_DATE")), gConstMskDate)
   mskDate(0).Text = IIf(gSASc.SASDGetValue(rcode, "CUR_DATE") <> "", ThaiDate(gSASc.SASDGetValue(rcode, "CUR_DATE")), gConstMskDate)
   
   sData = gSASc.SASDGetValue(rcode, "ROW_COUNT")
   Rowcount = val(sData)
   
   Set cls = New clsPipeData
   If Not cls.init(gSASc, ColumnPipe, Rowcount, CONS2_COL_COUNT, rcode) Then GoTo BEFORE_EXIT
   mArray.Clear
   
   Call cls.SetValue(CONS2_COL_CAL_INSTAL_RENT_ID, "CAL_INSTAL_RENT_ID")
   Call cls.SetValue(CONS2_COL_INSTAL_ID, "INSTAL_ID")
   Call cls.SetValue(CONS2_COL_RENT_ID, "RENT_ID")
   Call cls.SetValue(CONS2_COL_RENTER_ID, "RENTER_ID")
   Call cls.SetValue(CONS2_COL_RENTER_TYPE, "RENTER_TYPE")
   Call cls.SetValue(CONS2_COL_RENTER_NAME, "RENTER_NAME")
   Call cls.SetValue(CONS2_COL_DOC_NO, "DOC_NO")
   Call cls.SetValue(CONS2_COL_DOC_DATE, "DOC_DATE")
   Call cls.SetValue(CONS2_COL_BUDGET_EQUIP_TYPE, "BUDGET_EQUIP_TYPE")
   Call cls.SetValue(CONS2_COL_INSTAL_NO, "INSTAL_NO")
   Call cls.SetValue(CONS2_COL_INSTAL_RENT_DAYS, "INSTAL_RENT_DAYS")
   Call cls.SetValue(CONS2_COL_INSTAL_FROM_DATE, "INSTAL_FROM_DATE")
   Call cls.SetValue(CONS2_COL_INSTAL_TO_DATE, "INSTAL_TO_DATE")
   Call cls.SetValue(CONS2_COL_NET_INSTAL_RENT_AMT, "NET_INSTAL_RENT_AMT")
   Call cls.SetValue(CONS2_COL_OT_AMT, "OT_AMT")
   Call cls.SetValue(CONS2_COL_RENT_AMT, "RENT_AMT")
   Call cls.SetValue(CONS2_COL_DRIVE_AMT, "DRIVE_AMT")
   Call cls.SetValue(CONS2_COL_DISCOUNT_PERCENT, "DISCOUNT_PERCENT")
   Call cls.SetValue(CONS2_COL_DISCOUNT_AMT, "DISCOUNT_AMT")
   Call cls.SetValue(CONS2_COL_VAT_FLAG, "VAT_FLAG")
   Call cls.SetValue(CONS2_COL_VAT_PERCENT, "VAT_PERCENT")
   Call cls.SetValue(CONS2_COL_VAT_AMT, "VAT_AMT")
   Call cls.SetValue(CONS2_COL_FINE_AMT, "FINE_AMT")
   Call cls.SetValue(CONS2_COL_NET_RENT_AMT, "NET_RENT_AMT")
   Call cls.SetValue(CONS2_COL_ADJ_RENT_NO, "ADJ_RENT_NO")
   Call cls.SetValue(CONS2_COL_ADJ_RENT_ID, "ADJ_RENT_ID")
   Call cls.SetValue(CONS2_COL_SIGN_CREATE_NAME, "SIGN_CREATE_NAME")
   Call cls.SetValue(CONS2_COL_SIGN_CREATE_POS, "SIGN_CREATE_POS")
   Call cls.SetValue(CONS2_COL_SIGN_CREATE_DATE, "SIGN_CREATE_DATE")
   Call cls.SetValue(CONS2_COL_SIGN_VERIFY_NAME, "SIGN_VERIFY_NAME")
   Call cls.SetValue(CONS2_COL_SIGN_VERIFY_POS, "SIGN_VERIFY_POS")
   Call cls.SetValue(CONS2_COL_SIGN_VERIFY_DATE, "SIGN_VERIFY_DATE")
   
   ReDim pData(0 To CONS2_COL_COUNT) As String
   
   For i = 1 To Rowcount
      pData(CONS2_COL_SEQ) = i
      pData(CONS2_COL_CHK) = "0"
      pData(CONS2_COL_DOC_NO) = cls.GetValue(CONS2_COL_DOC_NO) ' 2
      pData(CONS2_COL_DOC_DATE) = ThaiDate(cls.GetValue(CONS2_COL_DOC_DATE)) ' 3
      pData(CONS2_COL_INSTAL_NO) = cls.GetValue(CONS2_COL_INSTAL_NO) ' 4
      pData(CONS2_COL_INSTAL_FROM_DATE) = ThaiDate(cls.GetValue(CONS2_COL_INSTAL_FROM_DATE)) ' 5
      pData(CONS2_COL_INSTAL_TO_DATE) = ThaiDate(cls.GetValue(CONS2_COL_INSTAL_TO_DATE)) ' 6
      pData(CONS2_COL_NET_INSTAL_RENT_AMT) = Format_Number(cls.GetValue(CONS2_COL_NET_INSTAL_RENT_AMT))  ' 7
      pData(CONS2_COL_OT_AMT) = Format_Number(cls.GetValue(CONS2_COL_OT_AMT)) ' 8
      pData(CONS2_COL_RENT_AMT) = Format_Number(cls.GetValue(CONS2_COL_RENT_AMT)) ' 9
      pData(CONS2_COL_DRIVE_AMT) = Format_Number(cls.GetValue(CONS2_COL_DRIVE_AMT)) ' 10
      pData(CONS2_COL_DISCOUNT_AMT) = Format_Number(cls.GetValue(CONS2_COL_DISCOUNT_AMT)) ' 11
      pData(CONS2_COL_VAT_AMT) = Format_Number(cls.GetValue(CONS2_COL_VAT_AMT)) ' 12
      pData(CONS2_COL_FINE_AMT) = Format_Number(cls.GetValue(CONS2_COL_FINE_AMT)) ' 13
      pData(CONS2_COL_NET_RENT_AMT) = Format_Number(cls.GetValue(CONS2_COL_NET_RENT_AMT)) ' 14
      pData(CONS2_COL_ADJ_RENT_NO) = cls.GetValue(CONS2_COL_ADJ_RENT_NO) ' 15
      pData(CONS2_COL_SIGN_CREATE_NAME) = cls.GetValue(CONS2_COL_SIGN_CREATE_NAME) ' 16
      pData(CONS2_COL_SIGN_CREATE_DATE) = ThaiDate(cls.GetValue(CONS2_COL_SIGN_CREATE_DATE)) ' 17
      pData(CONS2_COL_SIGN_VERIFY_NAME) = cls.GetValue(CONS2_COL_SIGN_VERIFY_NAME) ' 18
      pData(CONS2_COL_SIGN_VERIFY_DATE) = ThaiDate(cls.GetValue(CONS2_COL_SIGN_VERIFY_DATE)) ' 19
      pData(CONS2_COL_CAL_INSTAL_RENT_ID) = cls.GetValue(CONS2_COL_CAL_INSTAL_RENT_ID) ' 20
      pData(CONS2_COL_INSTAL_ID) = cls.GetValue(CONS2_COL_INSTAL_ID) ' 21
      pData(CONS2_COL_RENT_ID) = cls.GetValue(CONS2_COL_RENT_ID) ' 22
      pData(CONS2_COL_RENTER_ID) = cls.GetValue(CONS2_COL_RENTER_ID) ' 23
      pData(CONS2_COL_RENTER_TYPE) = cls.GetValue(CONS2_COL_RENTER_TYPE) ' 24
      pData(CONS2_COL_RENTER_NAME) = cls.GetValue(CONS2_COL_RENTER_NAME) ' 25
      pData(CONS2_COL_BUDGET_EQUIP_TYPE) = cls.GetValue(CONS2_COL_BUDGET_EQUIP_TYPE) ' 26
      pData(CONS2_COL_INSTAL_RENT_DAYS) = cls.GetValue(CONS2_COL_INSTAL_RENT_DAYS) ' 27
      pData(CONS2_COL_DISCOUNT_PERCENT) = cls.GetValue(CONS2_COL_DISCOUNT_PERCENT) ' 28
      pData(CONS2_COL_VAT_PERCENT) = cls.GetValue(CONS2_COL_VAT_PERCENT) ' 29
      pData(CONS2_COL_ADJ_RENT_ID) = cls.GetValue(CONS2_COL_ADJ_RENT_ID) ' 30
      pData(CONS2_COL_SIGN_CREATE_POS) = cls.GetValue(CONS2_COL_SIGN_CREATE_POS) ' 31
      pData(CONS2_COL_SIGN_VERIFY_POS) = cls.GetValue(CONS2_COL_SIGN_VERIFY_POS) ' 32
      pData(CONS2_COL_VAT_FLAG) = cls.GetValue(CONS2_COL_VAT_FLAG) ' 33
      If pData(CONS2_COL_VAT_FLAG) = "N" Then pData(CONS2_COL_VAT_AMT) = "-"
      mArray.Add pData
    Next i
    mGridEX.Rebind
    
    LoadData = True
BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataSendInstal")
   Err.Raise gErrhandler.LastErrNo, "LoadDataSendInstal", gErrhandler.LastErrMsg
End Function
