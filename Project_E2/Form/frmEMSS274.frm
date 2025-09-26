VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS274 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Form1"
   ClientHeight    =   7155
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   10560
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7155
   ScaleWidth      =   10560
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame3 
      BackColor       =   &H00FFFFFF&
      Height          =   885
      Left            =   135
      TabIndex        =   31
      Top             =   4710
      Width           =   10335
      Begin VB.CommandButton cmdUpdateAll 
         Caption         =   "แก้ไขรายการ"
         Height          =   315
         Left            =   8940
         TabIndex        =   32
         Top             =   210
         Width           =   1230
      End
      Begin EMS.SmartTextBox txtAllDiscountAmt 
         Height          =   315
         Left            =   1980
         TabIndex        =   33
         Top             =   210
         Width           =   1680
         _ExtentX        =   2963
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   2
         MaxValue        =   9999999999999.99
         MaxLength       =   20
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         Id              =   ""
         FixLength       =   -1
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
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ส่วนลดเป็นเงิน"
         Height          =   195
         Index           =   24
         Left            =   810
         TabIndex        =   34
         Top             =   210
         Width           =   1065
      End
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   1065
      Left            =   150
      TabIndex        =   7
      Top             =   5580
      Width           =   10335
      Begin VB.CommandButton cmdEditDetail 
         Caption         =   "แก้ไขรายการ"
         Height          =   315
         Left            =   8970
         TabIndex        =   30
         Top             =   540
         Width           =   1230
      End
      Begin EMS.SmartTextBox txtDisCountPerc 
         Height          =   315
         Left            =   1980
         TabIndex        =   14
         Top             =   540
         Width           =   840
         _ExtentX        =   1482
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   2
         MaxValue        =   100
         MaxLength       =   6
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         Id              =   ""
         FixLength       =   -1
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
      Begin EMS.SmartTextBox txtDisCountAmt 
         Height          =   315
         Left            =   3750
         TabIndex        =   15
         Top             =   540
         Width           =   1245
         _ExtentX        =   2196
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   2
         MaxValue        =   9999999999999.99
         MaxLength       =   20
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         Id              =   ""
         FixLength       =   -1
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
      Begin EMS.SmartTextBox txtFineAmt 
         Height          =   315
         Left            =   7050
         TabIndex        =   16
         Top             =   540
         Width           =   1185
         _ExtentX        =   2090
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   2
         MaxValue        =   9999999999999.99
         MaxLength       =   20
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         Id              =   ""
         FixLength       =   -1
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
      Begin EMS.SmartTextBox mskDoh_no 
         Height          =   315
         Left            =   1980
         TabIndex        =   35
         TabStop         =   0   'False
         Top             =   150
         Width           =   1350
         _ExtentX        =   2381
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         Locked          =   -1  'True
         MaxValue        =   100
         MaxLength       =   15
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         Id              =   ""
         FixLength       =   -1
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
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "หมายเลขเครื่องจักรกล"
         Height          =   195
         Index           =   17
         Left            =   345
         TabIndex        =   29
         Top             =   180
         Width           =   1560
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "%"
         Height          =   195
         Index           =   9
         Left            =   2880
         TabIndex        =   13
         Top             =   570
         Width           =   120
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เป็นเงิน"
         Height          =   195
         Index           =   8
         Left            =   3135
         TabIndex        =   12
         Top             =   570
         Width           =   570
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "บาท"
         Height          =   195
         Index           =   7
         Left            =   5055
         TabIndex        =   11
         Top             =   570
         Width           =   285
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ค่าปรับเครื่องจักรกล"
         Height          =   195
         Index           =   6
         Left            =   5580
         TabIndex        =   10
         Top             =   570
         Width           =   1395
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "บาท"
         Height          =   195
         Index           =   5
         Left            =   8280
         TabIndex        =   9
         Top             =   570
         Width           =   285
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ส่วนลดเครื่องจักรกล"
         Height          =   195
         Index           =   4
         Left            =   495
         TabIndex        =   8
         Top             =   570
         Width           =   1410
      End
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   9195
      TabIndex        =   1
      Top             =   6690
      Width           =   1230
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   1320
      Left            =   135
      TabIndex        =   0
      Top             =   45
      Width           =   10335
      Begin EMS.SmartTextBox txtDisCountPercSum 
         Height          =   315
         Left            =   1440
         TabIndex        =   24
         TabStop         =   0   'False
         Top             =   855
         Width           =   525
         _ExtentX        =   926
         _ExtentY        =   556
         Alignment       =   1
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
      Begin EMS.SmartTextBox txtDisCountAmtSum 
         Height          =   315
         Left            =   2820
         TabIndex        =   25
         TabStop         =   0   'False
         Top             =   855
         Width           =   1125
         _ExtentX        =   1984
         _ExtentY        =   556
         Alignment       =   1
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
      Begin EMS.SmartTextBox txtInstalNo 
         Height          =   315
         Left            =   1440
         TabIndex        =   26
         TabStop         =   0   'False
         Top             =   495
         Width           =   525
         _ExtentX        =   926
         _ExtentY        =   556
         Alignment       =   2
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
      Begin EMS.SmartTextBox txtNetAmtSum 
         Height          =   315
         Left            =   6180
         TabIndex        =   27
         TabStop         =   0   'False
         Top             =   855
         Width           =   1155
         _ExtentX        =   2037
         _ExtentY        =   556
         Alignment       =   1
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
      Begin EMS.SmartTextBox txtDocNO 
         Height          =   315
         Left            =   1440
         TabIndex        =   28
         TabStop         =   0   'False
         Top             =   135
         Width           =   1785
         _ExtentX        =   3149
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
      Begin EMS.SmartTextBox mskDate 
         Height          =   315
         Index           =   0
         Left            =   6180
         TabIndex        =   36
         TabStop         =   0   'False
         Top             =   135
         Width           =   1155
         _ExtentX        =   2037
         _ExtentY        =   556
         Alignment       =   2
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
      Begin EMS.SmartTextBox mskDate 
         Height          =   315
         Index           =   1
         Left            =   3540
         TabIndex        =   37
         TabStop         =   0   'False
         Top             =   495
         Width           =   1155
         _ExtentX        =   2037
         _ExtentY        =   556
         Alignment       =   2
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
      Begin EMS.SmartTextBox mskDate 
         Height          =   315
         Index           =   2
         Left            =   6180
         TabIndex        =   38
         TabStop         =   0   'False
         Top             =   495
         Width           =   1155
         _ExtentX        =   2037
         _ExtentY        =   556
         Alignment       =   2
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
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "%"
         Height          =   195
         Index           =   16
         Left            =   2040
         TabIndex        =   23
         Top             =   855
         Width           =   120
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เป็นเงิน"
         Height          =   195
         Index           =   15
         Left            =   2220
         TabIndex        =   22
         Top             =   855
         Width           =   570
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "บาท"
         Height          =   195
         Index           =   14
         Left            =   3990
         TabIndex        =   21
         Top             =   855
         Width           =   285
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   " ค่าเช่าที่เรียกเก็บงวดที่ 1"
         Height          =   195
         Index           =   13
         Left            =   4380
         TabIndex        =   20
         Top             =   855
         Width           =   1740
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "บาท"
         Height          =   195
         Index           =   12
         Left            =   7395
         TabIndex        =   19
         Top             =   855
         Width           =   285
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึง"
         Height          =   195
         Index           =   11
         Left            =   5940
         TabIndex        =   18
         Top             =   525
         Width           =   180
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ลงวันที่"
         Height          =   195
         Index           =   10
         Left            =   5640
         TabIndex        =   17
         Top             =   135
         Width           =   480
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "รอบเก็บเงินวันที่"
         Height          =   195
         Index           =   3
         Left            =   2295
         TabIndex        =   6
         Top             =   525
         Width           =   1155
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ส่วนลด"
         Height          =   195
         Index           =   2
         Left            =   870
         TabIndex        =   5
         Top             =   855
         Width           =   495
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลขที่สัญญาเช่า"
         Height          =   195
         Index           =   1
         Left            =   315
         TabIndex        =   4
         Top             =   135
         Width           =   1050
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "งวดที่"
         Height          =   195
         Index           =   0
         Left            =   990
         TabIndex        =   3
         Top             =   495
         Width           =   375
      End
   End
   Begin GridEX20.GridEX grdData 
      Height          =   3285
      Left            =   150
      TabIndex        =   2
      Top             =   1380
      Width           =   10335
      _ExtentX        =   18230
      _ExtentY        =   5794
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
      FormatStyle(1)  =   "frmEMSS274.frx":0000
      FormatStyle(2)  =   "frmEMSS274.frx":00E0
      FormatStyle(3)  =   "frmEMSS274.frx":023C
      FormatStyle(4)  =   "frmEMSS274.frx":02EC
      FormatStyle(5)  =   "frmEMSS274.frx":03A0
      FormatStyle(6)  =   "frmEMSS274.frx":0478
      FormatStyle(7)  =   "frmEMSS274.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmEMSS274.frx":0550
   End
End
Attribute VB_Name = "frmEMSS274"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS274"
Private Const SCREEN_ID = "EMSS274"
Private Const TITLE_NAME = "ค่าปรับ/ส่วนลด"

Private mSCREEN_NO As String

Private Const CONS_COL_SEQ = 0
Private Const CONS_COL_DOH_NO = 1
Private Const CONS_COL_RENT_TYPE_NAME = 2
Private Const CONS_COL_RENT_COUNT = 3
Private Const CONS_COL_RENT_FROM_DATE = 4
Private Const CONS_COL_RENT_TO_DATE = 5
Private Const CONS_COL_OT_AMT = 6
Private Const CONS_COL_RENT_AMT = 7
Private Const CONS_COL_DRIVE_AMT = 8
Private Const CONS_COL_DISCOUNT_AMT = 9
Private Const CONS_COL_VAT_AMT = 10
Private Const CONS_COL_FINE_AMT = 11
Private Const CONS_COL_NET_RENT_AMT = 12
Private Const CONS_COL_CAL_INSTAL_RENT_D_ID = 13
Private Const CONS_COL_CAL_INSTAL_RENT_ID = 14
Private Const CONS_COL_DOH_ID = 15
Private Const CONS_COL_VAT_FLAG = 16
Private Const CONS_COL_MONTH = 17
Private Const CONS_COL_WEEK = 18
Private Const CONS_COL_DAYS = 19
Private Const CONS_COL_HOUR = 20
Private Const CONS_COL_RENT_TYPE_CODE = 21
Private Const CONS_COL_DISCOUNT_PERCENT = 22
Private Const CONS_COL_COUNT = 23

Private mRentAmt As Double
Private msData() As String
Private mlRowCount As Long
Private m_lMousePointer As Long
Private mCArray As CgrdArray
Private mCGridEX As CGridEX
Private mSave As Boolean
Private mDocNo As String
Private mDocDate As String
Private mInstalNo As String
Private mInstalFromDate As String
Private mInstalToDate As String
Private mDisCountPercent As String
Private mDisCountAmt As String
Private mNetRentAmt As String
Private mCalRentId As String
Private mInstalRentId As String
Private mSASD As Long
Private m_nLockFilling As Long

Public Property Let InstalRentId(value As String)
   mInstalRentId = value
End Property
Public Property Let SASD(value As Long)
   mSASD = value
End Property
Public Property Get SAve() As Boolean
   SAve = mSave
End Property
Public Property Let RentId(value As String)
   mCalRentId = value
End Property
Public Property Let docNo(value As String)
   mDocNo = value
End Property
Public Property Let docDate(value As String)
   mDocDate = value
End Property
Public Property Let InstalNo(value As String)
   mInstalNo = value
End Property
Public Property Let InstalFromDate(value As String)
   mInstalFromDate = value
End Property
Public Property Let InstalToDate(value As String)
   mInstalToDate = value
End Property
Public Property Let DisCountPercent(value As String)
   mDisCountPercent = value
End Property
Public Property Let DisCountAmt(value As String)
   mDisCountAmt = value
End Property
Public Property Let netRentAmt(value As String)
   mNetRentAmt = value
End Property
                            
                            

Private Sub InitGrid()
On Error GoTo ErrHandle
Dim i As Long
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

   Call Grid_Init_Default(grdData, False, True, True)
   
    
  
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทค่าเช่า", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเช่าจำนวน", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "คิดค่าเช่าจากวันที่", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ถึงวันที่", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเช่าที่ทำงานเกินเวลา", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเช่าจากการคำนวณ", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าพนักงานขับ/ควบคุม", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ส่วนลด", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "Vat (บาท)", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าปรับ", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเช่าที่ใช้จริง", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "CAL_INSTAL_RENT_D_ID", 2, jgexAlignRight, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "CAL_INSTAL_RENT_ID", 2, jgexAlignRight, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "DOH_ID", 2, jgexAlignRight, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "VAT_FLAG", 2, jgexAlignRight, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "MONTH", 2, jgexAlignRight, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "WEEK", 2, jgexAlignRight, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "DAYS", 2, jgexAlignRight, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "HOUR", 2, jgexAlignRight, , , False)

   m_TotalWidth = 26

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)

   Call mCArray.init(CONS_COL_COUNT)

   Call mCGridEX.InitObject(grdData, mCArray, , False)
    
   grdData.Columns(CONS_COL_SEQ + 1).Width = 735
   grdData.Columns(CONS_COL_DOH_NO + 1).Width = 1845
   grdData.Columns(CONS_COL_RENT_TYPE_NAME + 1).Width = 1575
   grdData.Columns(CONS_COL_RENT_COUNT + 1).Width = 1170
   grdData.Columns(CONS_COL_RENT_FROM_DATE + 1).Width = 1365
   grdData.Columns(CONS_COL_RENT_TO_DATE + 1).Width = 1275
   grdData.Columns(CONS_COL_OT_AMT + 1).Width = 1750
   grdData.Columns(CONS_COL_RENT_AMT + 1).Width = 1755
   grdData.Columns(CONS_COL_DRIVE_AMT + 1).Width = 1845
   grdData.Columns(CONS_COL_DISCOUNT_AMT + 1).Width = 1320
   grdData.Columns(CONS_COL_VAT_AMT + 1).Width = 1350
   grdData.Columns(CONS_COL_FINE_AMT + 1).Width = 1215
   grdData.Columns(CONS_COL_NET_RENT_AMT + 1).Width = 1395



   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True

BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
    Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub cmdClose_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Unload Me

BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdClose_Click")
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
   Call LoadData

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

Private Sub cmdEditDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call LockFilling
   Dim discountPerc As Double
   Dim netRentAmt As Double
   
   Dim row As Long
   
   row = grdData.row
   discountPerc = Format_Number(txtDisCountPerc.Text, , False)
   netRentAmt = Format_Number(txtDiscountAmt.Text, , False)
   If netRentAmt = 0 And discountPerc <> 0 Then
         netRentAmt = Format_Number(CStr(CDbl(UnFormat_Number(mCArray(row, CONS_COL_RENT_AMT))) + CDbl(UnFormat_Number(mCArray(row, CONS_COL_DRIVE_AMT)))), , False)
         
         txtDiscountAmt.Text = Fix(netRentAmt * (discountPerc / 100))
         
   End If
   
   If Not UpdateInstallRent Then GoTo BEFORE_EXIT
   Call LoadData
   mSave = True
   grdData.row = row
BEFORE_EXIT:
   Call UnLockFilling
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Call UnLockFilling
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEditDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function UpdateInstallRent() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim i As Long

   UpdateInstallRent = False
      
   i = grdData.row
   
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, pSASD, "CAL_INSTAL_RENT_D_ID", mCArray(i, CONS_COL_CAL_INSTAL_RENT_D_ID)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DISCOUNT_PERCENT", Format_Number(mCArray(i, CONS_COL_DISCOUNT_PERCENT), , False)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DISCOUNT_AMT", Format_Number(txtDiscountAmt.Text, , False)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "FINE_AMT", Format_Number(txtFineAmt.Text, , False)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", gUserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "CAL_INSTAL_RENT_ID", mInstalRentId) Then GoTo BEFORE_EXIT


   If Not CallService(gSASc, "E2_UpdCalInstalRentD", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Update(gSASc, rcode) Then GoTo BEFORE_EXIT

      
   UpdateInstallRent = True
BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateInstallRent")
   Err.Raise gErrhandler.LastErrNo, "UpdateInstallRent", gErrhandler.LastErrMsg
End Function



Private Sub cmdUpdateAll_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim i As Long
   
   Dim sDetail As String
   sDetail = " แก้ไขส่วนลด ทั้งงวด"
   If MsgBox(GetMsg(Confirmation, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If

   If Not UpdateAllInstallRent Then GoTo BEFORE_EXIT
   Call LoadData
   
mSave = True
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdUpdateAll_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Function UpdateAllInstallRent() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String

   UpdateAllInstallRent = False
      
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSASc, pSASD, "CAL_INSTAL_RENT_ID", mInstalRentId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ALL_DISCOUNT_AMT", Format_Number(Trim$(txtAllDiscountAmt.Text), , False)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", gUserName) Then GoTo BEFORE_EXIT


   If Not CallService(gSASc, "E2_UpdAllCalInstalRentD", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Update(gSASc, rcode) Then GoTo BEFORE_EXIT

      
   UpdateAllInstallRent = True
BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateInstallRent")
   Err.Raise gErrhandler.LastErrNo, "UpdateInstallRent", gErrhandler.LastErrMsg
End Function

Private Sub Form_Load()
 Set mLock = New clsLockUI
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
   mSCREEN_NO = SCREEN_ID & "-" & gCurrBudgetEquipType
   cmdUpdateAll.tag = "ADJ_ALL"
   cmdEditDetail.tag = "ADJ"
   
   Call InitForm_Style(Me, True, True, True)
   Set mCArray = New CgrdArray
   Set mCGridEX = New CGridEX

   txtDocNo.Text = mDocNo
   mskDate(0).Text = mDocDate
   txtInstalNo.Text = mInstalNo
   mskDate(1).Text = mInstalFromDate
   mskDate(2).Text = mInstalToDate
'   txtDisCountPerc.Text = mDisCountPercent
   txtDiscountAmt.Text = mDisCountAmt
   txtNetAmtSum.Text = mNetRentAmt
   
   mSave = False
   
   Call InitGrid
   Call LoadData
   
   If Format_Number(mNetRentAmt) = 0 Then
      txtAllDiscountAmt.Enabled = False
      cmdUpdateAll.Enabled = False
      txtDisCountPerc.Enabled = False
      txtDiscountAmt.Enabled = False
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
Private Sub LoadData()
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim cls As clsPipeData
Dim i As Long
Dim tmp As String
Call LockFilling

   cmdUpdateAll.Enabled = False
   cmdEditDetail.Enabled = False
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, pSASD, "CAL_INSTAL_RENT_ID", mInstalRentId) Then GoTo BEFORE_EXIT
   If Not CallService(gSASc, "E2_LstCalInstalRentD", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
    
   If Not SASDShow_Return_Get(gSASc, rcode) Then GoTo BEFORE_EXIT
   
   sData = gSASc.SASDGetValue(rcode, "ROW_COUNT")
   Rowcount = val(sData)
   
   
   txtDisCountPercSum.Text = gSASc.SASDGetValue(rcode, "SUM_DISCOUNT_PERCENT")
   txtDisCountAmtSum.Text = Format_Number(gSASc.SASDGetValue(rcode, "SUM_DISCOUNT_AMT"))
   mNetRentAmt = Format_Number(gSASc.SASDGetValue(rcode, "SUM_NET_RENT_AMT"))
   
   txtNetAmtSum.Text = mNetRentAmt
   


   Set cls = New clsPipeData
   If Not cls.init(gSASc, ColumnPipe, Rowcount, CONS_COL_COUNT, rcode) Then GoTo BEFORE_EXIT
   mCArray.Clear
   Call cls.SetValue(CONS_COL_CAL_INSTAL_RENT_D_ID, "CAL_INSTAL_RENT_D_ID")
   Call cls.SetValue(CONS_COL_CAL_INSTAL_RENT_ID, "CAL_INSTAL_RENT_ID")
   Call cls.SetValue(CONS_COL_DOH_ID, "DOH_ID")
   Call cls.SetValue(CONS_COL_DOH_NO, "DOH_NO")
   Call cls.SetValue(CONS_COL_RENT_TYPE_CODE, "RENT_TYPE_CODE")
   Call cls.SetValue(CONS_COL_RENT_FROM_DATE, "RENT_FROM_DATE")
   Call cls.SetValue(CONS_COL_RENT_TO_DATE, "RENT_TO_DATE")
   Call cls.SetValue(CONS_COL_OT_AMT, "OT_AMT")
   Call cls.SetValue(CONS_COL_RENT_AMT, "RENT_AMT")
   Call cls.SetValue(CONS_COL_DRIVE_AMT, "DRIVE_AMT")
   Call cls.SetValue(CONS_COL_DISCOUNT_PERCENT, "DISCOUNT_PERCENT")
   Call cls.SetValue(CONS_COL_DISCOUNT_AMT, "DISCOUNT_AMT")
   Call cls.SetValue(CONS_COL_VAT_FLAG, "VAT_FLAG")
   Call cls.SetValue(CONS_COL_VAT_AMT, "VAT_AMT")
   Call cls.SetValue(CONS_COL_FINE_AMT, "FINE_AMT")
   Call cls.SetValue(CONS_COL_NET_RENT_AMT, "NET_RENT_AMT")
   Call cls.SetValue(CONS_COL_MONTH, "RENT_MONTHS")
   Call cls.SetValue(CONS_COL_WEEK, "RENT_WEEKS")
   Call cls.SetValue(CONS_COL_DAYS, "RENT_DAYS")
   Call cls.SetValue(CONS_COL_HOUR, "RENT_TIMES")


   
   ReDim pData(0 To CONS_COL_COUNT) As String
   
   For i = 1 To Rowcount
      pData(CONS_COL_SEQ) = i
   
      pData(CONS_COL_DOH_NO) = Format_Machine(cls.GetValue(CONS_COL_DOH_NO))
      pData(CONS_COL_RENT_TYPE_NAME) = cls.GetValue(CONS_COL_RENT_TYPE_NAME)
      pData(CONS_COL_RENT_FROM_DATE) = ThaiDate(cls.GetValue(CONS_COL_RENT_FROM_DATE))
      pData(CONS_COL_RENT_TO_DATE) = ThaiDate(cls.GetValue(CONS_COL_RENT_TO_DATE))
      pData(CONS_COL_OT_AMT) = Format_Number(cls.GetValue(CONS_COL_OT_AMT))
      pData(CONS_COL_RENT_AMT) = Format_Number(cls.GetValue(CONS_COL_RENT_AMT))
      pData(CONS_COL_DRIVE_AMT) = Format_Number(cls.GetValue(CONS_COL_DRIVE_AMT))
      pData(CONS_COL_DISCOUNT_AMT) = Format_Number(cls.GetValue(CONS_COL_DISCOUNT_AMT))
      pData(CONS_COL_FINE_AMT) = Format_Number(cls.GetValue(CONS_COL_FINE_AMT))
      
      pData(CONS_COL_VAT_AMT) = Format_Number(cls.GetValue(CONS_COL_VAT_AMT))
      
      pData(CONS_COL_NET_RENT_AMT) = Format_Number(cls.GetValue(CONS_COL_NET_RENT_AMT))
      pData(CONS_COL_CAL_INSTAL_RENT_D_ID) = cls.GetValue(CONS_COL_CAL_INSTAL_RENT_D_ID)
      pData(CONS_COL_CAL_INSTAL_RENT_ID) = cls.GetValue(CONS_COL_CAL_INSTAL_RENT_ID)
      pData(CONS_COL_DOH_ID) = cls.GetValue(CONS_COL_DOH_ID)
      pData(CONS_COL_VAT_FLAG) = cls.GetValue(CONS_COL_VAT_FLAG)
      pData(CONS_COL_MONTH) = cls.GetValue(CONS_COL_MONTH)
      pData(CONS_COL_WEEK) = cls.GetValue(CONS_COL_WEEK)
      pData(CONS_COL_DAYS) = cls.GetValue(CONS_COL_DAYS)
      pData(CONS_COL_HOUR) = cls.GetValue(CONS_COL_HOUR)
      pData(CONS_COL_RENT_TYPE_CODE) = cls.GetValue(CONS_COL_RENT_TYPE_CODE)
      pData(CONS_COL_DISCOUNT_PERCENT) = cls.GetValue(CONS_COL_DISCOUNT_PERCENT)
      Select Case pData(CONS_COL_RENT_TYPE_CODE)
         Case "A": 'รายเดือน
               pData(CONS_COL_RENT_TYPE_NAME) = "รายปี"
               pData(CONS_COL_RENT_COUNT) = pData(CONS_COL_MONTH)
         Case "M": 'รายเดือน
               pData(CONS_COL_RENT_TYPE_NAME) = "รายเดือน"
               pData(CONS_COL_RENT_COUNT) = pData(CONS_COL_MONTH)
         Case "W": 'รายสัปดาห์
               pData(CONS_COL_RENT_TYPE_NAME) = "รายสัปดาห์"
               pData(CONS_COL_RENT_COUNT) = pData(CONS_COL_WEEK)
         Case "D": ' รายวัน
               pData(CONS_COL_RENT_TYPE_NAME) = "รายวัน"
               pData(CONS_COL_RENT_COUNT) = pData(CONS_COL_DAYS)
         Case "H": 'รายชั่วโมง
               pData(CONS_COL_RENT_TYPE_NAME) = "รายชั่วโมง"
               pData(CONS_COL_RENT_COUNT) = pData(CONS_COL_HOUR)
      End Select
      tmp = ""
      
      If val(pData(CONS_COL_MONTH)) > 0 Then
         tmp = tmp & pData(CONS_COL_MONTH) & " เดือน "
      End If
      If val(pData(CONS_COL_WEEK)) > 0 Then
         tmp = tmp & pData(CONS_COL_WEEK) & " สัปดาห์ "
      End If
      If val(pData(CONS_COL_DAYS)) > 0 Then
         tmp = tmp & pData(CONS_COL_DAYS) & " วัน "
      End If
      
      If val(pData(CONS_COL_HOUR)) > 0 And pData(CONS_COL_RENT_TYPE_CODE) = "H" Then
         tmp = tmp & pData(CONS_COL_HOUR) & " ชั่วโมง "
      End If
      pData(CONS_COL_RENT_COUNT) = tmp
      If pData(CONS_COL_VAT_FLAG) = "N" Then pData(CONS_COL_VAT_AMT) = "-"
      mCArray.Add pData
   Next i
   mCGridEX.Rebind
   
   If mCArray.ItemCount > 0 Then
      cmdUpdateAll.Enabled = True
      cmdEditDetail.Enabled = True
   End If
   
BEFORE_EXIT:
   Call UnLockFilling
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Sub
ErrHandle:
   Call UnLockFilling
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "loadData")
   Err.Raise gErrhandler.LastErrNo, "loadData", gErrhandler.LastErrMsg
End Sub
Private Function SendInstalRent() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim i As Long
   
   pSASD = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSASc, pSASD, "CAL_INSTAL_RENT_ID", mCalRentId) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", gUserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_CENTER", gUser.Org_Center) Then GoTo BEFORE_EXIT
   
   For i = 0 To mCArray.ItemCount - 1
      If Not SASDAddVar_Array(gSASc, pSASD, "CAL_INSTAL_RENT_D_ID", mCArray(i + 1, CONS_COL_CAL_INSTAL_RENT_D_ID), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "DISCOUNT_PERCENT", mCArray(i + 1, CONS_COL_DISCOUNT_PERCENT), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "DISCOUNT_AMT", mCArray(i + 1, CONS_COL_DISCOUNT_AMT), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "FINE_AMT", mCArray(i + 1, CONS_COL_FINE_AMT), i) Then GoTo BEFORE_EXIT
   Next i
   If Not SASDAddVar(gSASc, pSASD, "ROW_COUNT", i) Then GoTo BEFORE_EXIT
   

   If Not CallService(gSASc, "E2_UpdCalInstalRentD", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If SASDShow_Return_Update(gSASc, rcode) Then GoTo BEFORE_EXIT
   

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "SendInstalRent")
   Err.Raise gErrhandler.LastErrNo, "SendInstalRent", gErrhandler.LastErrMsg
End Function


Private Sub grdData_Click()
On Error GoTo ErrHandle
   Dim row As Long
   
   row = grdData.row
   If row <> 1 Then GoTo BEFORE_EXIT
   Call FocusGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Function FocusGrid()
On Error GoTo ErrHandle
  Dim row As Long
   
   row = grdData.row
   mskDoh_no.Text = mCArray(row, CONS_COL_DOH_NO)
   txtDiscountAmt.Text = mCArray(row, CONS_COL_DISCOUNT_AMT)
   'txtDisCountPerc.Text = mCArray(row, CONS_COL_DISCOUNT_PERCENT)
   txtFineAmt.Text = mCArray(row, CONS_COL_FINE_AMT)
   mRentAmt = mCArray(row, CONS_COL_RENT_AMT)
   
   If Format_Machine(mskDoh_no.Text, False) <> "" Then
      
      If Format_Number(mRentAmt) = 0 Then
         txtDisCountPerc.Enabled = False
         txtDiscountAmt.Enabled = False
      End If
      If val(mNetRentAmt) = 0 Then
         cmdUpdateAll.Enabled = False
      Else
         cmdUpdateAll.Enabled = True
      End If
      cmdEditDetail.Enabled = True
   Else
      cmdUpdateAll.Enabled = False
      cmdEditDetail.Enabled = False
   End If
   
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FocusGrid")
   Err.Raise gErrhandler.LastErrNo, "FocusGrid", gErrhandler.LastErrMsg
End Function
Private Sub grdData_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
   Dim row As Long
   
   row = grdData.row
   If row < 1 Then GoTo BEFORE_EXIT
   
   Call FocusGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Function EditDetail()
On Error GoTo ErrHandle
   Dim i As Long
   Dim row As Long
   
   Dim newSummary As Double
   Dim Summary As Double
   Dim percSummary As Double
   
   
   row = grdData.row
   If row < 1 Then GoTo BEFORE_EXIT
   If Not ValidateDetail Then GoTo BEFORE_EXIT
   
   mCArray(row, CONS_COL_DISCOUNT_AMT) = Trim$(txtDiscountAmt.Text)
   mCArray(row, CONS_COL_DISCOUNT_PERCENT) = Trim$(txtDisCountPerc.Text)
   mCArray(row, CONS_COL_FINE_AMT) = Trim$(txtFineAmt.Text)
   
   mCGridEX.Rebind
   
   Call CalDiscountPerc
   
   grdData.row = row
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EditDetail")
   Err.Raise gErrhandler.LastErrNo, "EditDetail", gErrhandler.LastErrMsg
End Function
Private Function CalDiscountPerc()
On Error GoTo ErrHandle
   Dim i As Long
   Dim Summary As Double
   Dim sumDiscount As Double
   Dim discount As Double
   sumDiscount = 0
   Summary = 0
   For i = 1 To mCArray.ItemCount
      sumDiscount = sumDiscount + val(Format_Number(mCArray(i, CONS_COL_DISCOUNT_AMT), , False))
      Summary = Summary + val(Format_Number(mCArray(i, CONS_COL_NET_RENT_AMT), , False))
   Next i
   
   If (Summary * sumDiscount > 0) Then
      discount = Format_Number(100 / Summary * sumDiscount)
   End If
   txtDisCountPercSum.Text = discount
   txtDisCountAmtSum.Text = Format_Number(sumDiscount)
   txtNetAmtSum.Text = Format_Number(Summary)
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CalDiscountPerc")
   Err.Raise gErrhandler.LastErrNo, "CalDiscountPerc", gErrhandler.LastErrMsg
End Function

Private Function ValidateDetail() As Boolean
On Error GoTo ErrHandle
   ValidateDetail = False
   If Trim$(txtDiscountAmt.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ส่วนลดเครื่องจักรกล (บาท)", "กรุณาระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtDiscountAmt.Enabled Then txtDiscountAmt.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not IsNumeric(txtDiscountAmt.Text) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ส่วนลดเครื่องจักรกล (บาท)", "กรุณาระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtDiscountAmt.Enabled Then txtDiscountAmt.SetFocus
      GoTo BEFORE_EXIT
   End If


   If Trim$(txtDisCountPerc.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ส่วนลดเครื่องจักรกล (%)", "กรุณาระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtDisCountPerc.Enabled Then txtDisCountPerc.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not IsNumeric(txtDisCountPerc.Text) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ส่วนลดเครื่องจักรกล (%)", "กรุณาระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtDisCountPerc.Enabled Then txtDisCountPerc.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   
   If Trim$(txtFineAmt.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ค่าปรับ", "กรุณาระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtFineAmt.Enabled Then txtFineAmt.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not IsNumeric(txtFineAmt.Text) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ค่าปรับ", "กรุณาระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtFineAmt.Enabled Then txtFineAmt.SetFocus
      GoTo BEFORE_EXIT
   End If
   ValidateDetail = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateDetail")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Sub txtDisCountAmt_Change()
On Error GoTo ErrHandle
   If IsFilling Then GoTo BEFORE_EXIT
   
   Call LockFilling
   txtDisCountPerc.Text = ""
   Call UnLockFilling
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDisCountAmt_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtDisCountPerc_Change()
On Error GoTo ErrHandle

   If IsFilling Then GoTo BEFORE_EXIT
   
   
   Call LockFilling
   txtDiscountAmt.Text = ""
   Call UnLockFilling
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDisCountPerc_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub CalDiscount()
On Error GoTo ErrHandle
   
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CalDiscount")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub




Private Function IsFilling() As Boolean
   IsFilling = (m_nLockFilling > 0)
End Function
Private Sub LockFilling()
   m_nLockFilling = m_nLockFilling + 1
End Sub
Private Sub UnLockFilling()
   m_nLockFilling = m_nLockFilling - 1
   If m_nLockFilling < 0 Then m_nLockFilling = 0
End Sub


