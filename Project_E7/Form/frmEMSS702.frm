VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS702 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7485
   ClientLeft      =   -60
   ClientTop       =   1860
   ClientWidth     =   11880
   LinkTopic       =   "Form3"
   ScaleHeight     =   7485
   ScaleWidth      =   11880
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdCancelPay 
      Caption         =   "ยกเลิกการจ่าย"
      Height          =   375
      Left            =   3780
      TabIndex        =   33
      Top             =   6720
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.CommandButton cmdAccept 
      Caption         =   "ยืนยันการจ่าย (ระบุจำนวน)"
      Height          =   375
      Index           =   1
      Left            =   1500
      TabIndex        =   32
      Top             =   6720
      Visible         =   0   'False
      Width           =   2235
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10200
      TabIndex        =   28
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdAccept 
      Caption         =   "ยืนยันการจ่าย"
      Height          =   375
      Index           =   0
      Left            =   135
      TabIndex        =   26
      Top             =   6720
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   5475
      TabIndex        =   27
      Top             =   6720
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6675
      Left            =   45
      TabIndex        =   0
      Top             =   0
      Width           =   11655
      Begin VB.OptionButton optExternal 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เบิกข้ามศูนย์เครื่องจักรกล"
         Height          =   255
         Left            =   3750
         TabIndex        =   31
         Top             =   270
         Width           =   2325
      End
      Begin VB.OptionButton optInternal 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เบิกภายในศูนย์เครื่องจักรกล"
         Height          =   255
         Left            =   1170
         TabIndex        =   30
         Top             =   270
         Value           =   -1  'True
         Width           =   2535
      End
      Begin VB.CommandButton cmdPAY_DATE 
         Height          =   300
         Left            =   7200
         Style           =   1  'Graphical
         TabIndex        =   12
         TabStop         =   0   'False
         Top             =   960
         Width           =   375
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   345
         Left            =   90
         TabIndex        =   29
         Top             =   6240
         Width           =   11385
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   720
            TabIndex        =   19
            TabStop         =   0   'False
            Top             =   0
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            BackColor       =   14737632
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Locked          =   -1  'True
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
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
         Begin EMS.SmartTextBox txtCreateDate 
            Height          =   315
            Left            =   3420
            TabIndex        =   21
            TabStop         =   0   'False
            Top             =   0
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            BackColor       =   14737632
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Locked          =   -1  'True
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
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
         Begin EMS.SmartTextBox txtUpdateUser 
            Height          =   315
            Left            =   6300
            TabIndex        =   23
            TabStop         =   0   'False
            Top             =   0
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            BackColor       =   14737632
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Locked          =   -1  'True
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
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
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9360
            TabIndex        =   25
            TabStop         =   0   'False
            Top             =   0
            Width           =   2025
            _ExtentX        =   3572
            _ExtentY        =   556
            BackColor       =   14737632
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Locked          =   -1  'True
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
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
         Begin VB.Label Label8 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   255
            Left            =   180
            TabIndex        =   18
            Top             =   45
            Width           =   555
         End
         Begin VB.Label Label7 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2760
            TabIndex        =   20
            Top             =   45
            Width           =   855
         End
         Begin VB.Label Label1 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8400
            TabIndex        =   24
            Top             =   45
            Width           =   915
         End
         Begin VB.Label Label6 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   255
            Left            =   5580
            TabIndex        =   22
            Top             =   45
            Width           =   735
         End
      End
      Begin VB.CommandButton cmdView 
         Caption         =   "..."
         Height          =   300
         Left            =   3390
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   600
         Width           =   315
      End
      Begin EMS.SmartTextBox txtWithDrawNo 
         Height          =   315
         Left            =   1170
         TabIndex        =   2
         Top             =   600
         Width           =   2175
         _ExtentX        =   3836
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   20
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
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
      Begin EMS.SmartTextBox txtMachineNo 
         Height          =   315
         Left            =   6105
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   600
         Width           =   2055
         _ExtentX        =   3625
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
      Begin EMS.SmartTextBox txtDate 
         Height          =   315
         Left            =   1170
         TabIndex        =   7
         TabStop         =   0   'False
         Top             =   960
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         Locked          =   -1  'True
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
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
      Begin GridEX20.GridEX grdData 
         Height          =   4320
         Left            =   120
         TabIndex        =   15
         TabStop         =   0   'False
         Top             =   1425
         Width           =   11415
         _ExtentX        =   20135
         _ExtentY        =   7620
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         HeaderStyle     =   2
         MethodHoldFields=   -1  'True
         BorderStyle     =   3
         GroupByBoxVisible=   0   'False
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         ColumnsCount    =   12
         Column(1)       =   "frmEMSS702.frx":0000
         Column(2)       =   "frmEMSS702.frx":0168
         Column(3)       =   "frmEMSS702.frx":02B8
         Column(4)       =   "frmEMSS702.frx":03E4
         Column(5)       =   "frmEMSS702.frx":050C
         Column(6)       =   "frmEMSS702.frx":0634
         Column(7)       =   "frmEMSS702.frx":0764
         Column(8)       =   "frmEMSS702.frx":0894
         Column(9)       =   "frmEMSS702.frx":09C0
         Column(10)      =   "frmEMSS702.frx":0AE4
         Column(11)      =   "frmEMSS702.frx":0C0C
         Column(12)      =   "frmEMSS702.frx":0D2C
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmEMSS702.frx":0E54
         FormatStyle(2)  =   "frmEMSS702.frx":0FB0
         FormatStyle(3)  =   "frmEMSS702.frx":1060
         FormatStyle(4)  =   "frmEMSS702.frx":1114
         FormatStyle(5)  =   "frmEMSS702.frx":11EC
         FormatStyle(6)  =   "frmEMSS702.frx":12A4
         ImageCount      =   0
         PrinterProperties=   "frmEMSS702.frx":1384
      End
      Begin EMS.SmartTextBox txtSummary 
         Height          =   315
         Left            =   9030
         TabIndex        =   17
         TabStop         =   0   'False
         Top             =   5820
         Width           =   1650
         _ExtentX        =   2910
         _ExtentY        =   556
         Alignment       =   1
         BackColor       =   14737632
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         InputStyle      =   2
         MaxValue        =   100000000000000
         MaxLength       =   22
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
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
      Begin EMS.SmartTextBox txtDate1 
         Height          =   315
         Left            =   3390
         TabIndex        =   9
         TabStop         =   0   'False
         Top             =   960
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   556
         Alignment       =   2
         BackColor       =   14737632
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         Locked          =   -1  'True
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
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
      Begin EMS.SmartTextBox txtCONSIGNEE_DATE 
         Height          =   315
         Left            =   8835
         TabIndex        =   14
         TabStop         =   0   'False
         Top             =   960
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   556
         Alignment       =   2
         BackColor       =   14737632
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         Locked          =   -1  'True
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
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
      Begin MSMask.MaskEdBox mskPAY_DATE 
         Height          =   300
         Left            =   6105
         TabIndex        =   11
         Top             =   960
         Width           =   1050
         _ExtentX        =   1852
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label Label10 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "วันที่จ่าย"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   4680
         TabIndex        =   10
         Top             =   1020
         Width           =   1380
      End
      Begin VB.Label Label9 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "วันที่ตรวจรับ"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   7815
         TabIndex        =   13
         Top             =   1020
         Width           =   975
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "รวมเงิน"
         Height          =   255
         Left            =   7605
         TabIndex        =   16
         Top             =   5880
         Width           =   1380
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "จ่ายเมื่อวันที่"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   2355
         TabIndex        =   8
         Top             =   1020
         Width           =   975
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "หมายเลขเครื่องจักรกล"
         Height          =   255
         Left            =   4500
         TabIndex        =   4
         Top             =   660
         Width           =   1560
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "วันที่ทำใบเบิก"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   150
         TabIndex        =   6
         Top             =   1020
         Width           =   975
      End
      Begin VB.Label lblWithDrawNo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ใบเบิกเลขที่"
         ForeColor       =   &H000000FF&
         Height          =   255
         Left            =   270
         TabIndex        =   1
         Top             =   660
         Width           =   855
      End
   End
   Begin VB.Image ImgBorderRight 
      Height          =   8250
      Left            =   11940
      Top             =   360
      Width           =   75
   End
End
Attribute VB_Name = "frmEMSS702"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public mLogin As Boolean
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS702"
Private Const FORM_TITLE = "การจ่ายอะไหล่"
Private Const SCREEN_ID = "EMSS702"
Private mSCREEN_NO As String

Private Const CONST_PAY_TYPE_S As String = "S"
Private Const CONST_PAY_TYPE_P As String = "P"

Private Const CONST_FLAG_REC_Y As String = "Y"
Private Const CONST_FLAG_REC_T As String = "T"
Private Const CONST_FLAG_REC_N As String = "N"
Private Const CONST_FLAG_REC_P As String = "P"
Private Const CONST_FLAG_REC_C As String = "C"

Private Const CONST_FLAG_PARTIAL_REC_Y As String = "Y"
Private Const CONST_STATUS_C As String = "C"

Private Const C_SEQ = 0
Private Const C_MAKE_CODE = 1
Private Const C_PART_CODE = 2
Private Const C_PART_NAME = 3
Private Const C_UNIT_SHORT_NAME = 4
Private Const C_QUANTITY = 5
Private Const C_STOCK = 6
Private Const C_BUY = 7
Private Const C_UNIT_PRICE = 8
Private Const C_SUM_PRICE = 9
Private Const C_STATUS = 10
Private Const C_RETURN_QUANTITY = 11
Private Const C_UNIT_CODE = 12
Private Const C_F104_ID = 13
Private Const C_PART_ID = 14
Private Const C_MAKE_ID = 15
Private Const C_MAKE_NAME = 16
Private Const C_UNIT_ID = 17
Private Const C_AVAILABLE_STOCK = 18
Private Const C_PAY_TYPE = 19
Private Const C_Column = 20

Private Const CS_F104_ID = 0
Private Const CS_PART_ID = 1
Private Const CS_PART_CODE = 2
Private Const CS_PART_NAME = 3
Private Const CS_MAKE_ID = 4
Private Const CS_MAKE_CODE = 5
Private Const CS_MAKE_NAME = 6
Private Const CS_UNIT_ID = 7
Private Const CS_UNIT_CODE = 8
Private Const CS_UNIT_SHORT_NAME = 9
Private Const CS_QUANTITY = 10
Private Const CS_AVAILABLE_STOCK = 11
Private Const CS_PAY_QUANTITY = 12
Private Const CS_PAY_TYPE = 13
Private Const CS_UNIT_PRICE = 14
Private Const CS_RETURN_QUANTITY = 15
Private Const CS_PART_ORDER = 16
Private Const CS_PAY_DATE = 17

Private Const CH_F104_ID = 0
Private Const CH_F104_NO = 1
Private Const CH_F104_DATE = 2
Private Const CH_PAY_DATE = 3
Private Const CH_DOH_ID = 4
Private Const CH_DOH_NO = 5
Private Const CH_FLAG_SAME_ORG = 6
Private Const CH_FLAG_FOR_REPAIR = 7
Private Const CH_FLAG_PARTIAL_REC = 8
Private Const CH_FLAG_PARTIAL_CLOSE = 9
Private Const CH_DOC_REMARK = 10
Private Const CH_STATUS = 11
Private Const CH_COLUMN = 12

Private mGrdData As CGridEX
Private mAgrd As CgrdArray

Private Enum Enum_ScrMode
   Initial = 1
'   Accept = 2
'   Except = 3
End Enum

Private mChangingByCode_txtWithDrawNo As Boolean   'ใช้เพื่อบอกว่า txtWithDrawNo กำลังเปลี่ยนค่าจาก code ไม่ใช่จาก user คีย์

Private mblnConfirmAgain As Boolean

Public Property Let ConfirmAgain(pData As Boolean)
   mblnConfirmAgain = pData
End Property

Private Sub cmdAccept_Click(Index As Integer)
On Error GoTo ErrHandle
Dim pErrCode As Long
Dim sCompare As Long
Dim pF104_ID As String
Dim pF020_ID As String
Dim pPAY_DATE As String
Dim blnConfirmSuccess As Boolean

   If Not mLock.LockUI Then
      Exit Sub
   End If

   'Call SetButton(Accept)
   
   '30/03/2548
   If Not Validate_Date_MaskEd(mskPAY_DATE, Label10.Caption, True) Then
      mLock.UnlockUI
      If mskPAY_DATE.enabled Then
         mskPAY_DATE.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   '30/03/2548
   sCompare = DateCompare(Trim$(txtCONSIGNEE_DATE.Text), Trim$(mskPAY_DATE.Text))
   If sCompare < 0 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "วันที่ยืนยันการจ่ายน้อยกว่าวันที่ตรวจรับ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If mskPAY_DATE.enabled Then
         mskPAY_DATE.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   sCompare = DateCompare(Trim$(txtDate.Text), Trim$(mskPAY_DATE.Text))
   If sCompare < 0 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "วันที่ยืนยันการจ่ายน้อยกว่าวันที่ทำใบเบิก"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If mskPAY_DATE.enabled Then
         mskPAY_DATE.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   pPAY_DATE = DateDMY2YMD(mskPAY_DATE.Text)
   
   Select Case Index
   Case 0
      If MsgBox("ยืนยันการจ่าย หรือไม่", vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
         mLock.UnlockUI
         txtWithDrawNo.SetFocus
         GoTo BEFORE_EXIT
      End If
      
      mblnConfirmAgain = False
      Screen.MousePointer = vbHourglass
      If optInternal.value Then
         pF104_ID = txtWithDrawNo.tag
         If Not E7_InsPay(pF104_ID, pPAY_DATE, True) Then
            GoTo BEFORE_EXIT
         End If
         Call Clear_Field_Except("txtWithDrawNo")
         If Not E7_GetF104(pErrCode) Then
            GoTo BEFORE_EXIT
         End If
         
      ElseIf optExternal.value Then
         pF020_ID = txtWithDrawNo.tag
         If Not E7_InsF020Pay(pF020_ID, pPAY_DATE, True) Then
            GoTo BEFORE_EXIT
         End If
         Call Clear_Field_Except("txtWithDrawNo")
         If Not E7_GetF020ForPay(pErrCode) Then
            GoTo BEFORE_EXIT
         End If
      End If
   
   Case 1
      Screen.MousePointer = vbHourglass
      Load frmEMSS741
      If optInternal.value Then
         pF104_ID = txtWithDrawNo.tag
      ElseIf optExternal.value Then
         pF020_ID = txtWithDrawNo.tag
      End If
      If frmEMSS741.Init(pF104_ID, pF020_ID, gUser.Org_ID, gCurrBudgetType, pPAY_DATE) Then
         frmEMSS741.show vbModal
         blnConfirmSuccess = frmEMSS741.IsConfirmSuccess
      End If
      Unload frmEMSS741
      
      If blnConfirmSuccess Then
         Screen.MousePointer = vbHourglass
         Call Clear_Field_Except("txtWithDrawNo")
         If optInternal.value Then
            If Not E7_GetF104(pErrCode) Then
               GoTo BEFORE_EXIT
            End If
         ElseIf optExternal.value Then
            If Not E7_GetF020ForPay(pErrCode) Then
               GoTo BEFORE_EXIT
            End If
         End If
      End If
      
   End Select

BEFORE_EXIT:
   Screen.MousePointer = vbDefault
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPAY_DATE_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
   Me.Hide
   Unload Me
End Sub

Public Function Login() As Boolean
   Login = True
End Function

Private Function E7_GetF104(ByRef Errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim rcode As Long
Dim pSASD As Long
Dim lngOutCode As Long
Dim RowCount As Long
Dim sData As String
Dim sCode As String, sName As String, sHaveLike As String
Dim sS_date As String
Dim sE_date As String
Dim tmpStatus As String
Dim pCH_DATA(CH_COLUMN) As String
Dim pData() As String
Dim pData_Temp() As String
Dim pData2(C_Column - 1) As String
Dim i As Long
Dim j As Long
Dim blnCondition As Boolean
Dim oldIndex As String
Dim pSum As Double
Dim REAL_QUANTITY As Long
Dim TOTAL_QUANTITY As Long
Dim NUM_ROWS_DIFFERENT As Long
Dim ARRAY_QUANTITY() As String
Dim pMsgThai As String
Dim pMsg As String

   E7_GetF104 = False
   sCode = Trim$(txtWithDrawNo.Text)
   blnCondition = False
   pSASD = gSASc.SASDAlloc

   If Not sCode = "" Then
'      Call ReplaceStarWithPercent(sCode, sHaveLike)
      If Not SASDAddVar(gSASc, pSASD, "F104_NO", sCode) Then GoTo BEFORE_EXIT
   Else
      sHaveLike = "N"
   End If
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", gCurrBudgetType) Then GoTo BEFORE_EXIT
   
'   mServiceName = "E7_GetF104"
   
'   rcode = gSASc.CallService(mServiceName, pSASD, CALL_SERVICE_TIMEOUT_TRANSECTION)
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , mServiceName & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSASc, "E7_GetF104", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   sData = gSASc.SASDGetValue(rcode, "RET_CODE")
   pMsg = gSASc.SASDGetValue(rcode, "RET_MSG")
   pMsgThai = gSASc.SASDGetValue(rcode, "RET_MSG_TH")
   
'''''   If val(sData) = RET_DATA_NOT_FOUND Then
''''''      mGrdData.Rebind
''''''      E7_GetF104 = True
'''''      Call GetResMsg(0, GetMsg(No_Data_Found), , vbInformation, MSG_TITLE_INFORMATION)
'''''      GoTo BEFORE_EXIT
'''''   ElseIf val(sData) = RET_INVALID_PRECONDITION Then
'''''      Call GetResMsg(0, GetMsg(Load_Data_Fail, pMsgThai), pMsg, vbInformation, MSG_TITLE_INFORMATION):
'''''      'MsgBox GetMsg(Load_Data_Fail, pMsgThai), vbExclamation, MSG_TITLE_EXCLAMATION
'''''      GoTo BEFORE_EXIT
'''''   ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
'''''      sData = gSASc.SASDGetValue(rcode, "RET_MSG")
'''''      Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
'''''      GoTo BEFORE_EXIT
'''''   End If
   
   If Not SASDShow_Return_Get(gSASc, rcode, Errcode, , , pMsgThai) Then GoTo BEFORE_EXIT

   sData = gSASc.SASDGetValue(rcode, "ROW_COUNT")
   RowCount = val(sData)

   For i = LBound(pCH_DATA) To UBound(pCH_DATA)
      pCH_DATA(i) = ""
   Next i

   pCH_DATA(CH_F104_ID) = gSASc.SASDGetValue(rcode, "F104_ID")
   pCH_DATA(CH_F104_NO) = gSASc.SASDGetValue(rcode, "F104_NO")
   pCH_DATA(CH_F104_DATE) = gSASc.SASDGetValue(rcode, "F104_DATE")
   pCH_DATA(CH_PAY_DATE) = gSASc.SASDGetValue(rcode, "PAY_DATE")
   pCH_DATA(CH_DOH_ID) = gSASc.SASDGetValue(rcode, "DOH_ID")
   pCH_DATA(CH_DOH_NO) = gSASc.SASDGetValue(rcode, "DOH_NO")
   pCH_DATA(CH_FLAG_SAME_ORG) = gSASc.SASDGetValue(rcode, "FLAG_SAME_ORG")
   pCH_DATA(CH_FLAG_FOR_REPAIR) = gSASc.SASDGetValue(rcode, "FLAG_FOR_REPAIR")
   pCH_DATA(CH_FLAG_PARTIAL_REC) = gSASc.SASDGetValue(rcode, "FLAG_PARTIAL_REC")
   pCH_DATA(CH_FLAG_PARTIAL_CLOSE) = gSASc.SASDGetValue(rcode, "FLAG_PARTIAL_CLOSE")
   pCH_DATA(CH_DOC_REMARK) = gSASc.SASDGetValue(rcode, "DOC_REMARK")
   pCH_DATA(CH_STATUS) = gSASc.SASDGetValue(rcode, "STATUS")
   
   txtCreateUser.Text = gSASc.SASDGetValue(rcode, "CREATE_USER")
   txtCreateDate.Text = ThaiDate(gSASc.SASDGetValue(rcode, "CREATE_DATETIME"))
   txtUpdateUser.Text = gSASc.SASDGetValue(rcode, "UPDATE_USER")
   txtUpdateDate.Text = ThaiDate(gSASc.SASDGetValue(rcode, "UPDATE_DATETIME"))
   
   '30/03/2548
   txtCONSIGNEE_DATE.Text = Date_TH_EX(gSASc.SASDGetValue(rcode, "CONSIGNEE_DATE"))
   '30/03/2548
   
   mAgrd.Clear
   
   NUM_ROWS_DIFFERENT = 0
   For i = 0 To RowCount - 1
      pData_Temp = Split(SASDGetValue_Array(gSASc, rcode, "RECORD", i), "|")
      If oldIndex <> pData_Temp(CS_MAKE_CODE) & "|" & pData_Temp(CS_PART_CODE) Then 'DIFFERENT
         oldIndex = pData_Temp(CS_MAKE_CODE) & "|" & pData_Temp(CS_PART_CODE)
         NUM_ROWS_DIFFERENT = NUM_ROWS_DIFFERENT + 1
      End If
   Next
   
   
   If NUM_ROWS_DIFFERENT > 0 Then
      ReDim ARRAY_QUANTITY(NUM_ROWS_DIFFERENT - 1) As String
   Else
      ReDim ARRAY_QUANTITY(NUM_ROWS_DIFFERENT) As String
   End If
   
   i = 0
   TOTAL_QUANTITY = 0
   NUM_ROWS_DIFFERENT = 0
   oldIndex = ""
   pData = Split(SASDGetValue_Array(gSASc, rcode, "RECORD", i), "|")
   oldIndex = pData(CS_MAKE_CODE) & "|" & pData(CS_PART_CODE)
   REAL_QUANTITY = pData(CS_QUANTITY)
   TOTAL_QUANTITY = TOTAL_QUANTITY + CLng(pData(CS_PAY_QUANTITY))
   'If REAL_QUANTITY = TOTAL_QUANTITY Then
        'ARRAY_QUANTITY(NUM_ROWS_DIFFERENT) = "ALL"
        'NUM_ROWS_DIFFERENT = NUM_ROWS_DIFFERENT + 1
        'TOTAL_QUANTITY = 0
   'End If
     
   For i = 1 To RowCount - 1
      pData = Split(SASDGetValue_Array(gSASc, rcode, "RECORD", i), "|")
      If oldIndex <> pData(CS_MAKE_CODE) & "|" & pData(CS_PART_CODE) Then 'DIFFERENT
         oldIndex = pData(CS_MAKE_CODE) & "|" & pData(CS_PART_CODE)
                              
               If TOTAL_QUANTITY = 0 Then
                  ARRAY_QUANTITY(NUM_ROWS_DIFFERENT) = ""
               Else
                  If TOTAL_QUANTITY = REAL_QUANTITY Then
                     ARRAY_QUANTITY(NUM_ROWS_DIFFERENT) = "ALL"
                  Else
                     ARRAY_QUANTITY(NUM_ROWS_DIFFERENT) = "SOME"
                  End If
               End If
            
               NUM_ROWS_DIFFERENT = NUM_ROWS_DIFFERENT + 1
               TOTAL_QUANTITY = 0
               
               REAL_QUANTITY = pData(CS_QUANTITY)
               TOTAL_QUANTITY = TOTAL_QUANTITY + CLng(pData(CS_PAY_QUANTITY))
                     
      Else 'EQUAL
         REAL_QUANTITY = pData(CS_QUANTITY)
         TOTAL_QUANTITY = TOTAL_QUANTITY + CLng(pData(CS_PAY_QUANTITY))
      End If
      
   Next
   
   If TOTAL_QUANTITY = 0 Then
      ARRAY_QUANTITY(NUM_ROWS_DIFFERENT) = ""
   Else
      If TOTAL_QUANTITY = REAL_QUANTITY Then
         ARRAY_QUANTITY(NUM_ROWS_DIFFERENT) = "ALL"
      Else
         ARRAY_QUANTITY(NUM_ROWS_DIFFERENT) = "SOME"
      End If
   End If
   
   
   mAgrd.Clear
   oldIndex = ""
   For i = 0 To RowCount - 1
      pData = Split(SASDGetValue_Array(gSASc, rcode, "RECORD", i), "|")
      If oldIndex <> pData(CS_MAKE_CODE) & "|" & pData(CS_PART_CODE) Then
         oldIndex = pData(CS_MAKE_CODE) & "|" & pData(CS_PART_CODE)
         'pData2(C_SEQ) = j + 1
         pData2(C_SEQ) = pData(CS_PART_ORDER)
         
         If ARRAY_QUANTITY(j) = "ALL" Then
            pData2(C_STATUS) = "ครบแล้ว"
         ElseIf ARRAY_QUANTITY(j) = "SOME" Then
            pData2(C_STATUS) = "บางส่วน"
         ElseIf ARRAY_QUANTITY(j) = "" Then
            pData2(C_STATUS) = ""
         End If
         
         j = j + 1
         pData2(C_MAKE_CODE) = pData(CS_MAKE_CODE)
         pData2(C_MAKE_NAME) = pData(CS_MAKE_NAME)
         pData2(C_PART_CODE) = pData(CS_PART_CODE)
         pData2(C_PART_NAME) = pData(CS_PART_NAME)
         pData2(C_UNIT_SHORT_NAME) = pData(CS_UNIT_SHORT_NAME)
         pData2(C_QUANTITY) = pData(CS_QUANTITY)
         
      Else
         pData2(C_SEQ) = ""
         pData2(C_MAKE_CODE) = ""
         pData2(C_MAKE_NAME) = ""
         pData2(C_PART_CODE) = ""
         pData2(C_PART_NAME) = ""
         pData2(C_UNIT_SHORT_NAME) = ""
         pData2(C_QUANTITY) = ""
         pData2(C_STATUS) = ""
      End If
      
      pData2(C_PAY_TYPE) = pData(CS_PAY_TYPE)
      If pData2(C_PAY_TYPE) = CONST_PAY_TYPE_S Then
'         pData2(C_STOCK) = pData2(C_QUANTITY)
         pData2(C_STOCK) = pData(CS_PAY_QUANTITY)
         pData2(C_BUY) = ""
      ElseIf pData2(C_PAY_TYPE) = CONST_PAY_TYPE_P Then
         pData2(C_STOCK) = ""
'         pData2(C_BUY) = pData2(C_QUANTITY)
         pData2(C_BUY) = pData(CS_PAY_QUANTITY)
      Else
         pData2(C_STOCK) = ""
         pData2(C_BUY) = ""
      End If
      
      '21/10/2004
      If Trim$(pData(CS_UNIT_PRICE)) = "" Then
         pData(CS_UNIT_PRICE) = "0"
      End If
      '21/10/2004
      pData2(C_UNIT_PRICE) = Format_Number(pData(CS_UNIT_PRICE), 2, True)
'      pData2(C_SUM_PRICE) = val(pData2(C_QUANTITY)) * val(pData(CS_UNIT_PRICE))
      '21/10/2004
      If Trim$(pData(CS_PAY_QUANTITY)) = "" Then
         pData(CS_PAY_QUANTITY) = "0"
      End If
      '21/10/2004
      pData2(C_SUM_PRICE) = val(pData(CS_PAY_QUANTITY)) * val(pData(CS_UNIT_PRICE))
      '21/10/2004
      pData2(C_SUM_PRICE) = Format_Number(pData2(C_SUM_PRICE), 2, True)
      '21/10/2004
      pData2(C_RETURN_QUANTITY) = pData(CS_RETURN_QUANTITY)
      pData2(C_UNIT_CODE) = pData(CS_UNIT_CODE)
      pData2(C_F104_ID) = pData(CS_F104_ID)
      pData2(C_PART_ID) = pData(CS_PART_ID)
      pData2(C_MAKE_ID) = pData(CS_MAKE_ID)
      pData2(C_UNIT_ID) = pData(CS_UNIT_ID)
      pData2(C_AVAILABLE_STOCK) = pData(CS_AVAILABLE_STOCK)
      pSum = pSum + CDbl(pData2(C_SUM_PRICE))
      Call mAgrd.Add(pData2())
   Next
   mGrdData.Rebind
   E7_GetF104 = True
   If Len(pCH_DATA(CH_F104_ID)) > 0 Then
      txtWithDrawNo.tag = pCH_DATA(CH_F104_ID)
      txtDate.Text = BCDate(UserDate(pCH_DATA(CH_F104_DATE), True))
      If pCH_DATA(CH_PAY_DATE) = "" Then
         txtDate1.Text = ""
      Else
         If Trim$(pData(CS_PAY_QUANTITY)) = "" Or Trim$(pData(CS_PAY_QUANTITY)) = "0" Then
            txtDate1.Text = ""
         Else
            txtDate1.Text = BCDate(UserDate(pCH_DATA(CH_PAY_DATE), True))
         End If
      End If
      If pCH_DATA(CH_PAY_DATE) = "" Then
         mskPAY_DATE.Text = gConstMskDate
      Else
         mskPAY_DATE.Text = BCDate(UserDate(pCH_DATA(CH_PAY_DATE), True))
      End If
      txtMachineNo.Text = SmartIIf(Len(pCH_DATA(CH_DOH_NO)) = 0, "", Format_Machine(pCH_DATA(CH_DOH_NO)))
      txtSummary.Text = pSum
   Else
      txtDate.Text = "__/__/____"
      txtDate1.Text = "__/__/____"
      txtMachineNo.Text = ""
      txtSummary.Text = ""
   End If
   
   Call SetButton(Initial)
   
'''   cmdAccept.Visible = True
'''   cmdAccept.Enabled = True
   
   If pCH_DATA(CH_FLAG_PARTIAL_REC) = CONST_FLAG_PARTIAL_REC_Y Or pCH_DATA(CH_STATUS) = CONST_STATUS_C Then
      cmdCancelPay.enabled = cBoolTag(cmdCancelPay.tag)
   End If
   If pCH_DATA(CH_STATUS) <> CONST_STATUS_C Then
      cmdAccept(0).enabled = cBoolTag(cmdAccept(0).tag)
      cmdAccept(1).enabled = cBoolTag(cmdAccept(1).tag)
   End If
   
   '30/03/2548
   cmdPAY_DATE.enabled = cBoolTag(cmdAccept(0).tag) Or cBoolTag(cmdAccept(1).tag)
   mskPAY_DATE.enabled = cBoolTag(cmdAccept(0).tag) Or cBoolTag(cmdAccept(1).tag)
'   If pCH_DATA(CH_FLAG_SAME_ORG) = "Y" Then
'      If optPayType(0).value = False And optPayType(1).value = False Then
'         optPayType(0).value = True
'      End If
'      optPayType(0).Enabled = cBoolTag(cmdAccept.tag)
'      optPayType(1).Enabled = cBoolTag(cmdAccept.tag)
'      optPayType(0).Visible = True
'      optPayType(1).Visible = True
'   Else
'      optPayType(0).value = False
'      optPayType(1).value = False
'      optPayType(0).Visible = False
'      optPayType(1).Visible = False
'   End If
   '30/03/2548
   
   If Not SASDFree(gSASc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "E7_GetF104")
   Err.Raise gErrhandler.LastErrNo, "E7_GetF104v", gErrhandler.LastErrMsg
End Function

Private Function E7_GetF020ForPay(ByRef Errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD_In As Long
Dim pSASD_Out As Long
Dim sCode As String

Dim pF020_ID As String
Dim pF020_NO As String
Dim pF020_DATE As String
Dim pPAY_DATE As String
Dim pJOURNAL_DATE As String
Dim pCONSIGNEE_DATE As String
Dim pFLAG_REC As String
Dim pFROM_ORG_ID As String
Dim pFROM_ORG_CODE As String
Dim pFROM_ORG_SUBCODE As String
Dim pFROM_ORG_NAME As String
Dim pDOH_ID As String
Dim pDOH_NO As String
Dim pCREATE_USER As String
Dim pCREATE_DATETIME As String
Dim pUPDATE_USER As String
Dim pUPDATE_DATETIME As String

Const C_DATA_F020_ID As Integer = 0
Const C_DATA_F020_ORDER_N As Integer = 1
Const C_DATA_PART_ID As Integer = 2
Const C_DATA_PART_CODE As Integer = 3
Const C_DATA_PART_NAME As String = 4
Const C_DATA_MAKE_ID As Integer = 5
Const C_DATA_MAKE_CODE As Integer = 6
Const C_DATA_MAKE_NAME As String = 7
Const C_DATA_UNIT_ID As Integer = 8
Const C_DATA_UNIT_CODE As Integer = 9
Const C_DATA_UNIT_SHORT_NAME As Integer = 10
Const C_DATA_QUANTITY As Integer = 11
Const C_DATA_AVAILABLE_STOCK As Integer = 12
Const C_DATA_PAY_QUANTITY As Integer = 13
Const C_DATA_PAY_TYPE As Integer = 14
Const C_DATA_UNIT_PRICE As Integer = 15
Const C_DATA_RETURN_QUANTITY As Integer = 16
Const C_DATA_COLUMN As Integer = 17

Dim lngRowCount As Long
Dim pData() As String
Dim pDataKey As String
Dim pOldDataKey As String
Dim pGrdData(C_Column - 1) As String
Dim lngGrdRowCount As Long
Dim dblUnitPrice As Double
Dim lngPayQuantity As Long
Dim lngQUANTITY As Long
Dim lngSumPayQuantity As Long
Dim dblSumPrice As Double
Dim dblTotalSumPrice As Double
Dim iLastDifferent As Long
Dim i As Long

   pSASD_In = gSASc.SASDAlloc

   sCode = Trim$(txtWithDrawNo.Text)
   If sCode <> "" Then
      Call ReplaceStarWithPercent(sCode)
      If Not SASDAddVar(gSASc, pSASD_In, "F020_NO", sCode) Then GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD_In, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "BUDGET_TYPE", gCurrBudgetType) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSASc, "E7_GetF020ForPay", pSASD_In, pSASD_Out, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSASc, pSASD_Out) Then GoTo BEFORE_EXIT
   
   pF020_ID = gSASc.SASDGetValue(pSASD_Out, "F020_ID")
   pF020_NO = gSASc.SASDGetValue(pSASD_Out, "F020_NO")
   pF020_DATE = gSASc.SASDGetValue(pSASD_Out, "F020_DATE")
   pPAY_DATE = gSASc.SASDGetValue(pSASD_Out, "PAY_DATE")
   pJOURNAL_DATE = gSASc.SASDGetValue(pSASD_Out, "JOURNAL_DATE")
   pCONSIGNEE_DATE = gSASc.SASDGetValue(pSASD_Out, "CONSIGNEE_DATE")
   pFLAG_REC = gSASc.SASDGetValue(pSASD_Out, "FLAG_REC")
   pFROM_ORG_ID = gSASc.SASDGetValue(pSASD_Out, "FROM_ORG_ID")
   pFROM_ORG_CODE = gSASc.SASDGetValue(pSASD_Out, "FROM_ORG_CODE")
   pFROM_ORG_SUBCODE = gSASc.SASDGetValue(pSASD_Out, "FROM_ORG_SUBCODE")
   pFROM_ORG_NAME = gSASc.SASDGetValue(pSASD_Out, "FROM_ORG_NAME")
   pDOH_ID = gSASc.SASDGetValue(pSASD_Out, "DOH_ID")
   pDOH_NO = gSASc.SASDGetValue(pSASD_Out, "DOH_NO")
   pCREATE_USER = gSASc.SASDGetValue(pSASD_Out, "CREATE_USER")
   pCREATE_DATETIME = gSASc.SASDGetValue(pSASD_Out, "CREATE_DATETIME")
   pUPDATE_USER = gSASc.SASDGetValue(pSASD_Out, "UPDATE_USER")
   pUPDATE_DATETIME = gSASc.SASDGetValue(pSASD_Out, "UPDATE_DATETIME")
   
   lngRowCount = val(gSASc.SASDGetValue(pSASD_Out, "ROW_COUNT"))
   dblTotalSumPrice = 0
   pOldDataKey = ""
   iLastDifferent = -1
   mAgrd.Clear
   For i = 0 To lngRowCount - 1
      pData = Split(SASDGetValue_Array(gSASc, pSASD_Out, "RECORD", i), "|")
      pDataKey = pData(C_DATA_MAKE_CODE) & "|" & pData(C_DATA_PART_CODE)
      
      If pDataKey <> pOldDataKey Then
         If iLastDifferent >= 0 Then
            If lngSumPayQuantity > 0 Then
               If lngSumPayQuantity = lngQUANTITY Then
                  mAgrd.data(iLastDifferent, C_STATUS) = "ครบแล้ว"
               Else
                  mAgrd.data(iLastDifferent, C_STATUS) = "บางส่วน"
               End If
            End If
         End If
         pGrdData(C_SEQ) = pData(C_DATA_F020_ORDER_N)
         pGrdData(C_MAKE_CODE) = pData(C_DATA_MAKE_CODE)
         pGrdData(C_MAKE_NAME) = pData(C_DATA_MAKE_NAME)
         pGrdData(C_PART_CODE) = pData(C_DATA_PART_CODE)
         pGrdData(C_PART_NAME) = pData(C_DATA_PART_NAME)
         pGrdData(C_UNIT_SHORT_NAME) = pData(C_DATA_UNIT_SHORT_NAME)
         pGrdData(C_QUANTITY) = pData(C_DATA_QUANTITY)
         lngQUANTITY = val(pData(C_DATA_QUANTITY))
         lngSumPayQuantity = 0
         iLastDifferent = i + 1
      Else
         pGrdData(C_SEQ) = ""
         pGrdData(C_MAKE_CODE) = ""
         pGrdData(C_MAKE_NAME) = ""
         pGrdData(C_PART_CODE) = ""
         pGrdData(C_PART_NAME) = ""
         pGrdData(C_UNIT_SHORT_NAME) = ""
         pGrdData(C_QUANTITY) = ""
      End If
         
      pGrdData(C_PAY_TYPE) = pData(C_DATA_PAY_TYPE)
      pGrdData(C_STOCK) = ""
      pGrdData(C_BUY) = ""
      Select Case pGrdData(C_PAY_TYPE)
         Case CONST_PAY_TYPE_S
            pGrdData(C_STOCK) = pData(C_DATA_PAY_QUANTITY)
         Case CONST_PAY_TYPE_P
            pGrdData(C_BUY) = pData(C_DATA_PAY_QUANTITY)
      End Select
         
      If pData(C_DATA_UNIT_PRICE) = "" Then pData(C_DATA_UNIT_PRICE) = "0"
      If pData(C_DATA_PAY_QUANTITY) = "" Then pData(C_DATA_PAY_QUANTITY) = "0"
      dblUnitPrice = val(pData(C_DATA_UNIT_PRICE))
      lngPayQuantity = val(pData(C_DATA_PAY_QUANTITY))
      lngSumPayQuantity = lngSumPayQuantity + lngPayQuantity
      dblSumPrice = dblUnitPrice * lngPayQuantity
      dblTotalSumPrice = dblTotalSumPrice + dblSumPrice
      
      pGrdData(C_UNIT_PRICE) = Format_Number(pData(C_DATA_UNIT_PRICE), 2, True)
      pGrdData(C_SUM_PRICE) = Format_Number(dblSumPrice, 2, True)
      pGrdData(C_RETURN_QUANTITY) = pData(C_DATA_RETURN_QUANTITY)
      pGrdData(C_AVAILABLE_STOCK) = pData(C_DATA_AVAILABLE_STOCK)
      pGrdData(C_UNIT_CODE) = pData(C_DATA_UNIT_CODE)
      pGrdData(C_F104_ID) = pData(C_DATA_F020_ID)
      pGrdData(C_PART_ID) = pData(C_DATA_PART_ID)
      pGrdData(C_MAKE_ID) = pData(C_DATA_MAKE_ID)
      pGrdData(C_UNIT_ID) = pData(C_DATA_UNIT_ID)
      Call mAgrd.Add(pGrdData)
      
      pOldDataKey = pDataKey
   Next
   If iLastDifferent >= 0 Then
      If lngSumPayQuantity > 0 Then
         If lngSumPayQuantity = lngQUANTITY Then
            mAgrd.data(iLastDifferent, C_STATUS) = "ครบแล้ว"
         Else
            mAgrd.data(iLastDifferent, C_STATUS) = "บางส่วน"
         End If
      End If
   End If
   mGrdData.Rebind
   txtSummary.Text = dblTotalSumPrice
   
   txtWithDrawNo.tag = pF020_ID
   txtCONSIGNEE_DATE.Text = Date_TH_EX(pCONSIGNEE_DATE)
   txtDate.Text = BCDate(UserDate(pF020_DATE, True))
   If pPAY_DATE = "" Then
      txtDate1.Text = ""
      mskPAY_DATE.Text = gConstMskDate
   Else
      If lngPayQuantity = 0 Then
         txtDate1.Text = ""
      Else
         txtDate1.Text = BCDate(UserDate(pPAY_DATE, True))
      End If
      mskPAY_DATE.Text = BCDate(UserDate(pPAY_DATE, True))
   End If
   txtMachineNo.Text = SmartIIf(Len(pDOH_NO) = 0, "", Format_Machine(pDOH_NO))
   txtCreateUser.Text = pCREATE_USER
   txtCreateDate.Text = ThaiDate(pCREATE_DATETIME)
   txtUpdateUser.Text = pUPDATE_USER
   txtUpdateDate.Text = ThaiDate(pUPDATE_DATETIME)
   
   Call SetButton(Initial)
   If pFLAG_REC = CONST_FLAG_REC_P Or pFLAG_REC = CONST_FLAG_REC_C Then
      cmdCancelPay.enabled = cBoolTag(cmdCancelPay.tag)
   End If
   If pFLAG_REC <> CONST_FLAG_REC_C Then
      cmdAccept(0).enabled = cBoolTag(cmdAccept(0).tag)
      cmdAccept(1).enabled = cBoolTag(cmdAccept(1).tag)
   End If
   cmdPAY_DATE.enabled = cBoolTag(cmdAccept(0).tag) Or cBoolTag(cmdAccept(1).tag)
   mskPAY_DATE.enabled = cBoolTag(cmdAccept(0).tag) Or cBoolTag(cmdAccept(1).tag)
   
   E7_GetF020ForPay = True
   
BEFORE_EXIT:
   If pSASD_In <> 0 Then Call SASDFree(gSASc, pSASD_In)
   If pSASD_Out <> 0 Then Call SASDFree(gSASc, pSASD_Out)
   Exit Function
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "cmdPAY_DATE_Click")
    MsgBox gErrhandler.LastErrMsg
    If Not gErrhandler.WriteErrorStackTrace() Then
        MsgBox gErrhandler.ErrorStack
    End If
    Resume BEFORE_EXIT
End Function

Private Function Date_TH_EX(strTEMP As String) As String
On Error GoTo ErrHandle
   If Trim$(strTEMP) = "" Then
      Date_TH_EX = ""
   Else
      Date_TH_EX = ThaiDate(strTEMP)
   End If
BEFORE_EXIT:
    Exit Function
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "Date_TH_EX")
    MsgBox gErrhandler.LastErrMsg
    If Not gErrhandler.WriteErrorStackTrace() Then
        MsgBox gErrhandler.ErrorStack
    End If
End Function


Private Function E7_InsPay(pF104_ID As String, pPAY_DATE As String, bCHECK_REMAIN As Boolean) As Boolean
On Error GoTo ErrHandle
Dim pSASD_In As Long
Dim pSASD_Out As Long
Dim lngRET_CODE As Long

   pSASD_In = gSASc.SASDAlloc
   
   If Not SASDAddVar(gSASc, pSASD_In, "SERVICE_OPTION", "N") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "F104_ID", txtWithDrawNo.tag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "BUDGET_TYPE", gCurrBudgetType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "PAY_DATE", DateDMY2YMD(mskPAY_DATE.Text)) Then GoTo BEFORE_EXIT
   If bCHECK_REMAIN Then
      If Not SASDAddVar(gSASc, pSASD_In, "CHECK_REMAIN", "Y") Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSASc, pSASD_In, "CHECK_REMAIN", "N") Then GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, "E7_InsPay", pSASD_In, pSASD_Out, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
   
   lngRET_CODE = val(gSASc.SASDGetValue(pSASD_Out, "RET_CODE"))
   If lngRET_CODE = RET_STOCK_NOT_ENOUGH Then
      frmEMSS752.ParentForm = Me
      frmEMSS752.ConfirmApprove = True
      Load frmEMSS752
      Call frmEMSS752.Init(pSASD_Out)
      frmEMSS752.show vbModal
      If mblnConfirmAgain Then
         If Not E7_InsPay(pF104_ID, pPAY_DATE, False) Then
            GoTo BEFORE_EXIT
         End If
      
         E7_InsPay = True
         
         GoTo BEFORE_EXIT
      Else
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not SASDShow_Return_Get(gSASc, pSASD_Out) Then GoTo BEFORE_EXIT
   
   E7_InsPay = True
   
BEFORE_EXIT:
   If pSASD_In <> 0 Then Call SASDFree(gSASc, pSASD_In)
   If pSASD_Out <> 0 Then Call SASDFree(gSASc, pSASD_Out)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "E7_InsPay")
   Err.Raise gErrhandler.LastErrNo, "E7_InsPay", gErrhandler.LastErrMsg
   Resume
End Function

Private Function E7_InsF020Pay(pF020_ID As String, pPAY_DATE As String, bCHECK_REMAIN As Boolean) As Boolean
On Error GoTo ErrHandle
Dim pSASD_In As Long
Dim pSASD_Out As Long
Dim lngRET_CODE As Long

   pSASD_In = gSASc.SASDAlloc
   
   If Not SASDAddVar(gSASc, pSASD_In, "SERVICE_OPTION", "N") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "F020_ID", pF020_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "BUDGET_TYPE", gCurrBudgetType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "PAY_DATE", pPAY_DATE) Then GoTo BEFORE_EXIT
   If bCHECK_REMAIN Then
      If Not SASDAddVar(gSASc, pSASD_In, "CHECK_REMAIN", "Y") Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSASc, pSASD_In, "CHECK_REMAIN", "N") Then GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, "E7_InsF020Pay", pSASD_In, pSASD_Out, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
   
   lngRET_CODE = val(gSASc.SASDGetValue(pSASD_Out, "RET_CODE"))
   If lngRET_CODE = RET_STOCK_NOT_ENOUGH Then
      frmEMSS752.ParentForm = Me
      frmEMSS752.ConfirmApprove = True
      Load frmEMSS752
      Call frmEMSS752.Init(pSASD_Out)
      frmEMSS752.show vbModal
      
      If mblnConfirmAgain Then
         If Not E7_InsF020Pay(pF020_ID, pPAY_DATE, False) Then
            GoTo BEFORE_EXIT
         End If
      
         E7_InsF020Pay = True
         
         GoTo BEFORE_EXIT
      Else
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not SASDShow_Return_Insert(gSASc, pSASD_Out) Then GoTo BEFORE_EXIT
   
   E7_InsF020Pay = True
   
BEFORE_EXIT:
   If pSASD_In <> 0 Then Call SASDFree(gSASc, pSASD_In)
   If pSASD_Out <> 0 Then Call SASDFree(gSASc, pSASD_Out)
   Exit Function
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "E7_InsF020Pay")
    MsgBox gErrhandler.LastErrMsg
    If Not gErrhandler.WriteErrorStackTrace() Then
        MsgBox gErrhandler.ErrorStack
    End If
    Resume BEFORE_EXIT
End Function

Private Sub cmdPAY_DATE_Click()
On Error GoTo ErrHandle
    If Not mLock.LockUI Then
        Exit Sub
    End If

    Call ClickCalendar(mskPAY_DATE)
    
BEFORE_EXIT:
    If Not mLock Is Nothing Then mLock.UnlockUI
    Exit Sub
ErrHandle:
    If Not mLock Is Nothing Then mLock.UnlockUI
    Call gErrhandler.LogError(MODULE_NAME, "cmdPAY_DATE_Click")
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
   Call SearchTranNo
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

Private Sub SearchTranNo()
On Error GoTo ErrHandle
   Dim pErrCode As Long
   
   If optInternal.value = True Then
      Dim frm As frmEMSS723
      Set frm = New frmEMSS723
      frm.lSERVICE_OPTION = ""
      frm.show vbModal
      If frm.gConfirm Then
         Call Clear_Field
         mChangingByCode_txtWithDrawNo = True
         txtWithDrawNo.Text = frm.gF104_no
         mChangingByCode_txtWithDrawNo = False
         Call E7_GetF104(pErrCode)
      End If
      Unload frm
   
   ElseIf optExternal.value = True Then
      Dim frm2 As frmEMSS751
      Set frm2 = New frmEMSS751
      frm2.show vbModal
      If frm2.IsSelected Then
         Call Clear_Field
         mChangingByCode_txtWithDrawNo = True
         txtWithDrawNo.Text = frm2.F020_NO
         mChangingByCode_txtWithDrawNo = False
         Call E7_GetF020ForPay(pErrCode)
      End If
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   
   Call gErrhandler.LogError(MODULE_NAME, "SearchTranNo")
   Err.Raise gErrhandler.LastErrNo, "SearchTranNo", gErrhandler.LastErrMsg
End Sub
Private Sub cmdView_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call SearchTranNo
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdView_Click")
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
      
   frmMain.cStatusBar1.FormNo = mSCREEN_NO
   frmMain.lblScreenName.Caption = FORM_TITLE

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
   Call mLock.Init(Me)

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Set mGrdData = New CGridEX
   Set mAgrd = New CgrdArray
   Call mAgrd.Init(C_Column)
   Call mGrdData.InitObject(grdData, mAgrd, , False)
   
   mGrdData.Prompt_Clear
   
   grdData.AllowEdit = False

   mGrdData.ColumnFormat(C_QUANTITY + 1) = cfNumber
   mGrdData.ColumnFormat(C_STOCK + 1) = cfNumber
   mGrdData.ColumnFormat(C_BUY + 1) = cfNumber
   mGrdData.ColumnFormat(C_UNIT_PRICE + 1) = cfNumberFloat
   mGrdData.ColumnFormat(C_SUM_PRICE + 1) = cfNumberFloat
   mGrdData.ColumnFormat(C_RETURN_QUANTITY + 1) = cfNumber
   
   grdData.Columns(C_QUANTITY + 1).TextAlignment = jgexAlignRight
   grdData.Columns(C_STOCK + 1).TextAlignment = jgexAlignRight
   grdData.Columns(C_BUY + 1).TextAlignment = jgexAlignRight
   grdData.Columns(C_UNIT_PRICE + 1).TextAlignment = jgexAlignRight
   grdData.Columns(C_SUM_PRICE + 1).TextAlignment = jgexAlignRight
   grdData.Columns(C_RETURN_QUANTITY + 1).TextAlignment = jgexAlignRight
      
   mSCREEN_NO = SCREEN_ID & "-" & gCurrBudgetEquipType
   Me.tag = mSCREEN_NO
   
   cmdAccept(0).tag = "CONFIRM"
   cmdAccept(1).tag = "CONFIRM-SPECIFY"
   cmdCancelPay.tag = "CANCEL-CONFIRM"
   cmdSearch.tag = "SEARCH"
   cmdView.tag = "SEARCH"
   
   
   'Call SetTagPermission(Me)
   cmdPAY_DATE.Picture = LoadResPicture("CALENDAR", 0)
   Call InitForm_Style(Me, True, True)
      
   Call InitGrid
   Call SetButton(Initial)
   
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

Private Sub Clear_Field()
   Call Clear_Field_Except("")
End Sub

Private Sub Clear_Field_Except(ByVal TEMP_TEXT As String)
On Error GoTo ErrHandle
Dim obj As control
   
   mChangingByCode_txtWithDrawNo = True
   
   For Each obj In Me
      If (TypeOf obj Is SmartTextBox) And obj.name <> TEMP_TEXT Then
         obj.Text = ""
      End If
   Next
   For Each obj In Me
      If TypeOf obj Is MaskEdBox Then
         obj.Text = gConstMskDate
      End If
   Next
   txtWithDrawNo.tag = ""
   
   mAgrd.Clear
   mGrdData.Rebind
   
   '04/04/2548
   cmdPAY_DATE.enabled = False
   mskPAY_DATE.enabled = False
'  optPayType(0).value = False
'  optPayType(1).value = False
'  optPayType(0).Visible = False
'  optPayType(1).Visible = False
   '04/04/2548
   
   Call SetButton(Initial)
   
BEFORE_EXIT:
   mChangingByCode_txtWithDrawNo = False
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Clear_Field_Except")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetButton(p_iActMode As Enum_ScrMode)
On Error GoTo ErrHandle
Dim obj As control
    Select Case p_iActMode
        Case Initial
            cmdExit.Visible = True
            
'            cmdAccept.Visible = False
'            cmdSearch.Visible = True
            
           
            'cmdAccept.Enabled = cBoolTag(cmdAccept.Tag)
            cmdAccept(0).enabled = False
            cmdAccept(0).Visible = True
            cmdAccept(1).enabled = False
            cmdAccept(1).Visible = True
            cmdCancelPay.enabled = False
            cmdCancelPay.Visible = True
            
            cmdSearch.enabled = cBoolTag(cmdSearch.tag)
            cmdSearch.Visible = True
            cmdView.enabled = cBoolTag(cmdView.tag)
            cmdView.Visible = True
            
            '30/03/2548
            cmdPAY_DATE.enabled = False
            mskPAY_DATE.enabled = False
'            optPayType(0).Enabled = False
'            optPayType(1).Enabled = False
            '30/03/2548
            
        Case Else
            MsgBox "NO CASE"

   End Select

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
'   Call gErrhandler.LogError(MODULE_NAME, "cmdClose_Click")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   Set mGrdData = Nothing
   Set mAgrd = Nothing
   Set mLock = Nothing
   frmMainMenu.show
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub





Private Sub txtWithDrawNo_Change()
If mChangingByCode_txtWithDrawNo Then Exit Sub
On Error GoTo ErrHandle
   Call Clear_Field_Except("txtWithDrawNo")
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtWithDrawNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtWithDrawNo_GotFocus()
On Error GoTo ErrHandle
   If txtWithDrawNo.Text <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtWithDrawNo)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtWithDrawNo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtWithDrawNo_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim pErrCode As Long
   If KeyCode = vbKeyReturn Then
   
      If Not CheckKeyPress_Permission(cmdSearch.tag, KeyCode) Then
         GoTo BEFORE_EXIT
      End If
   
      If Len(txtWithDrawNo.Text) = 0 Then
         Call MsgBox(GetMsg(Missing_Data, lblWithDrawNo), vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
      If optInternal.value = True Then
         If Not E7_GetF104(pErrCode) Then
            Call Clear_Field_Except("txtWithDrawNo")
            If txtWithDrawNo.Visible And txtWithDrawNo.enabled Then
               mLock.UnlockUI
               txtWithDrawNo.SetFocus
            End If
         End If
      
      ElseIf optExternal.value = True Then
         If Not E7_GetF020ForPay(pErrCode) Then
            Call Clear_Field_Except("txtWithDrawNo")
            If txtWithDrawNo.Visible And txtWithDrawNo.enabled Then
               mLock.UnlockUI
               txtWithDrawNo.SetFocus
            End If
         End If
      End If
   
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtWithDrawNo_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub InitGrid()
On Error GoTo ErrHandle
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสยี่ห้อ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขพัสดุ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อพัสดุ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยนับ", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนที่เบิก", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จ่ายจากคลัง", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "โดยซื้อใหม่", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาหน่วยละ", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคารวม", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะจ่าย", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "คืนอะไหล่", 3, jgexAlignRight)
   m_TotalWidth = 23

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)

   Call mAgrd.Init(C_Column)
   Call mGrdData.InitObject(grdData, mAgrd, , True)

   mGrdData.AutoSortColumn = False
   mGrdData.NotColumnResize = True
   grdData.AllowEdit = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub optInternal_Click()
On Error GoTo ErrHandle
   If optInternal.value Then
      Call Clear_Field
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "optInternal_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
       MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optExternal_Click()
On Error GoTo ErrHandle
   If optExternal.value Then
      Call Clear_Field
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optExternal_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
       MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancelPay_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
Dim pF104_ID As String
Dim pF020_ID As String
Dim pErrCode As Long

   If MsgBox("ยกเลิกการจ่าย หรือไม่", vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
      mLock.UnlockUI
      txtWithDrawNo.SetFocus
      GoTo BEFORE_EXIT
   End If

   Screen.MousePointer = vbHourglass
   If optInternal.value Then
      pF104_ID = txtWithDrawNo.tag
      If Not E7_CancelPay(pF104_ID) Then
         GoTo BEFORE_EXIT
      End If
      Call Clear_Field_Except("txtWithDrawNo")
      If Not E7_GetF104(pErrCode) Then
         GoTo BEFORE_EXIT
      End If
      
   ElseIf optExternal.value Then
      pF020_ID = txtWithDrawNo.tag
      If Not E7_CancelF020Pay(pF020_ID) Then
         GoTo BEFORE_EXIT
      End If
      Call Clear_Field_Except("txtWithDrawNo")
      If Not E7_GetF020ForPay(pErrCode) Then
         GoTo BEFORE_EXIT
      End If
      
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Screen.MousePointer = vbDefault
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "optExternal_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
       MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function E7_CancelPay(pF104_ID As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD_In As Long
Dim pSASD_Out As Long

   pSASD_In = gSASc.SASDAlloc

   If Not SASDAddVar(gSASc, pSASD_In, "F104_ID", pF104_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "BUDGET_TYPE", gCurrBudgetType) Then GoTo BEFORE_EXIT

   If Not CallService(gSASc, "E7_CancelPay", pSASD_In, pSASD_Out, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSASc, pSASD_Out) Then GoTo BEFORE_EXIT
   
   E7_CancelPay = True
   
BEFORE_EXIT:
   If pSASD_In <> 0 Then Call SASDFree(gSASc, pSASD_In)
   If pSASD_Out <> 0 Then Call SASDFree(gSASc, pSASD_Out)
   Exit Function
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "E7_CancelPay")
    MsgBox gErrhandler.LastErrMsg
    If Not gErrhandler.WriteErrorStackTrace() Then
        MsgBox gErrhandler.ErrorStack
    End If
    Resume BEFORE_EXIT
End Function

Private Function E7_CancelF020Pay(pF020_ID As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD_In As Long
Dim pSASD_Out As Long

   pSASD_In = gSASc.SASDAlloc

   If Not SASDAddVar(gSASc, pSASD_In, "F020_ID", pF020_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "BUDGET_TYPE", gCurrBudgetType) Then GoTo BEFORE_EXIT

   If Not CallService(gSASc, "E7_CancelF020Pay", pSASD_In, pSASD_Out, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSASc, pSASD_Out) Then GoTo BEFORE_EXIT
   
   E7_CancelF020Pay = True
   
BEFORE_EXIT:
   If pSASD_In <> 0 Then Call SASDFree(gSASc, pSASD_In)
   If pSASD_Out <> 0 Then Call SASDFree(gSASc, pSASD_Out)
   Exit Function
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "E7_CancelF020Pay")
    MsgBox gErrhandler.LastErrMsg
    If Not gErrhandler.WriteErrorStackTrace() Then
        MsgBox gErrhandler.ErrorStack
    End If
    Resume BEFORE_EXIT
End Function

