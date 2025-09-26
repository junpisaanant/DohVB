VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmEMSS273 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form2"
   ClientHeight    =   7185
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   12150
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   ScaleHeight     =   7185
   ScaleWidth      =   12150
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame3 
      BackColor       =   &H00FFFFFF&
      Height          =   6570
      Left            =   0
      TabIndex        =   19
      Top             =   0
      Width           =   11655
      Begin VB.ComboBox cboOrderBy 
         Height          =   315
         ItemData        =   "frmEMSS273.frx":0000
         Left            =   8820
         List            =   "frmEMSS273.frx":0002
         Style           =   2  'Dropdown List
         TabIndex        =   2
         Top             =   1170
         Width           =   2430
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Height          =   4875
         Left            =   135
         TabIndex        =   24
         Top             =   1620
         Width           =   11385
         Begin VB.Frame tab3 
            BackColor       =   &H00FFFFC0&
            Height          =   4740
            Left            =   5730
            TabIndex        =   27
            Top             =   90
            Visible         =   0   'False
            Width           =   5460
            Begin VB.ComboBox cboMonth3 
               Height          =   315
               ItemData        =   "frmEMSS273.frx":0004
               Left            =   2600
               List            =   "frmEMSS273.frx":0006
               Style           =   2  'Dropdown List
               TabIndex        =   14
               Top             =   120
               Width           =   1600
            End
            Begin VB.CommandButton cmdInvoid 
               Caption         =   "ออกใบแจ้งหนี้"
               Height          =   375
               Left            =   3540
               TabIndex        =   31
               Top             =   4380
               Width           =   1740
            End
            Begin VB.CommandButton cmdPrintInstal 
               Caption         =   "พิมพ์"
               Height          =   375
               Left            =   1860
               TabIndex        =   17
               Top             =   4380
               Width           =   1605
            End
            Begin VB.CommandButton cmdCancelSend 
               Caption         =   "ยกเลิกส่งฝ่ายบัญชี"
               Height          =   375
               Left            =   60
               TabIndex        =   16
               Top             =   4380
               Width           =   1740
            End
            Begin VB.CheckBox chk3 
               BackColor       =   &H00E8EFE0&
               Caption         =   "ทั้งหมด"
               Height          =   240
               Left            =   450
               TabIndex        =   13
               Top             =   180
               Width           =   1140
            End
            Begin GridEX20.GridEX grdData3 
               Height          =   3825
               Left            =   90
               TabIndex        =   15
               Top             =   450
               Width           =   11130
               _ExtentX        =   19632
               _ExtentY        =   6747
               Version         =   "2.0"
               BoundColumnIndex=   ""
               ReplaceColumnIndex=   ""
               EmptyRows       =   -1  'True
               PreviewRowLines =   3
               HeaderStyle     =   2
               MethodHoldFields=   -1  'True
               GroupByBoxVisible=   0   'False
               RowHeaders      =   -1  'True
               DataMode        =   99
               ColumnHeaderHeight=   285
               IntProp1        =   0
               FormatStylesCount=   7
               FormatStyle(1)  =   "frmEMSS273.frx":0008
               FormatStyle(2)  =   "frmEMSS273.frx":0164
               FormatStyle(3)  =   "frmEMSS273.frx":0214
               FormatStyle(4)  =   "frmEMSS273.frx":02C8
               FormatStyle(5)  =   "frmEMSS273.frx":03A0
               FormatStyle(6)  =   "frmEMSS273.frx":0458
               FormatStyle(7)  =   "frmEMSS273.frx":0538
               ImageCount      =   0
               PrinterProperties=   "frmEMSS273.frx":0558
            End
            Begin VB.Label Label4 
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFC0&
               Caption         =   "ค่าเช่าเดือน"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   1700
               TabIndex        =   35
               Top             =   180
               Width           =   825
            End
         End
         Begin VB.Frame tab2 
            BackColor       =   &H00C0FFC0&
            Height          =   4740
            Left            =   300
            TabIndex        =   26
            Top             =   60
            Visible         =   0   'False
            Width           =   9150
            Begin VB.ComboBox cboMonth2 
               Height          =   315
               ItemData        =   "frmEMSS273.frx":0730
               Left            =   2600
               List            =   "frmEMSS273.frx":0732
               Style           =   2  'Dropdown List
               TabIndex        =   8
               Top             =   120
               Width           =   1600
            End
            Begin VB.CheckBox chk2 
               BackColor       =   &H00E8EFE0&
               Caption         =   "ทั้งหมด"
               Height          =   240
               Left            =   450
               TabIndex        =   7
               Top             =   180
               Width           =   1140
            End
            Begin VB.CommandButton cmdCancelCal 
               Caption         =   " ยกเลิกการคำนวณค่าเช่า"
               Height          =   375
               Left            =   1800
               TabIndex        =   11
               Top             =   4380
               Width           =   2010
            End
            Begin VB.CommandButton cmdCalInstallRentD 
               Caption         =   " ค่าปรับ/ส่วนลด"
               Height          =   375
               Left            =   120
               TabIndex        =   10
               Top             =   4380
               Width           =   1605
            End
            Begin GridEX20.GridEX grdData2 
               Height          =   3825
               Left            =   90
               TabIndex        =   9
               Top             =   450
               Width           =   11130
               _ExtentX        =   19632
               _ExtentY        =   6747
               Version         =   "2.0"
               BoundColumnIndex=   ""
               ReplaceColumnIndex=   ""
               EmptyRows       =   -1  'True
               PreviewRowLines =   3
               HeaderStyle     =   2
               MethodHoldFields=   -1  'True
               GroupByBoxVisible=   0   'False
               RowHeaders      =   -1  'True
               DataMode        =   99
               ColumnHeaderHeight=   285
               IntProp1        =   0
               FormatStylesCount=   7
               FormatStyle(1)  =   "frmEMSS273.frx":0734
               FormatStyle(2)  =   "frmEMSS273.frx":0890
               FormatStyle(3)  =   "frmEMSS273.frx":0940
               FormatStyle(4)  =   "frmEMSS273.frx":09F4
               FormatStyle(5)  =   "frmEMSS273.frx":0ACC
               FormatStyle(6)  =   "frmEMSS273.frx":0B84
               FormatStyle(7)  =   "frmEMSS273.frx":0C64
               ImageCount      =   0
               PrinterProperties=   "frmEMSS273.frx":0C84
            End
            Begin VB.CommandButton cmdSendInstalRent 
               Caption         =   "ยืนยันส่งฝ่ายบัญชี"
               Height          =   375
               Left            =   3870
               TabIndex        =   12
               Top             =   4380
               Width           =   1605
            End
            Begin VB.Label Label3 
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFC0&
               Caption         =   "ค่าเช่าเดือน"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   1700
               TabIndex        =   34
               Top             =   180
               Width           =   825
            End
            Begin VB.Label lblRemark 
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "**งวดนี้ไม่มีค่าเช่าที่ต้องเรียกเก็บ"
               ForeColor       =   &H000000FF&
               Height          =   195
               Left            =   5550
               TabIndex        =   30
               Top             =   4470
               Visible         =   0   'False
               Width           =   2280
            End
         End
         Begin VB.Frame tab1 
            BackColor       =   &H00C0FFFF&
            Height          =   4650
            Left            =   0
            TabIndex        =   25
            Top             =   135
            Width           =   6090
            Begin VB.ComboBox cboMonth1 
               Height          =   315
               ItemData        =   "frmEMSS273.frx":0E5C
               Left            =   2600
               List            =   "frmEMSS273.frx":0E5E
               Style           =   2  'Dropdown List
               TabIndex        =   4
               Top             =   120
               Width           =   1600
            End
            Begin VB.CommandButton cmdCal 
               Caption         =   "คำนวณค่าเช่า"
               Enabled         =   0   'False
               Height          =   375
               Left            =   90
               TabIndex        =   6
               Top             =   4380
               Width           =   1335
            End
            Begin VB.CheckBox chk1 
               BackColor       =   &H00E8EFE0&
               Caption         =   "ทั้งหมด"
               Height          =   240
               Left            =   450
               TabIndex        =   3
               Top             =   180
               Width           =   1140
            End
            Begin GridEX20.GridEX grdData 
               Height          =   3825
               Left            =   90
               TabIndex        =   5
               Top             =   450
               Width           =   11130
               _ExtentX        =   19632
               _ExtentY        =   6747
               Version         =   "2.0"
               BoundColumnIndex=   ""
               ReplaceColumnIndex=   ""
               EmptyRows       =   -1  'True
               PreviewRowLines =   3
               HeaderStyle     =   2
               MethodHoldFields=   -1  'True
               GroupByBoxVisible=   0   'False
               RowHeaders      =   -1  'True
               DataMode        =   99
               ColumnHeaderHeight=   285
               IntProp1        =   0
               FormatStylesCount=   7
               FormatStyle(1)  =   "frmEMSS273.frx":0E60
               FormatStyle(2)  =   "frmEMSS273.frx":0FBC
               FormatStyle(3)  =   "frmEMSS273.frx":106C
               FormatStyle(4)  =   "frmEMSS273.frx":1120
               FormatStyle(5)  =   "frmEMSS273.frx":11F8
               FormatStyle(6)  =   "frmEMSS273.frx":12B0
               FormatStyle(7)  =   "frmEMSS273.frx":1390
               ImageCount      =   0
               PrinterProperties=   "frmEMSS273.frx":13B0
            End
            Begin VB.Label Label2 
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               Caption         =   "ค่าเช่าเดือน"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   1700
               TabIndex        =   33
               Top             =   180
               Width           =   825
            End
         End
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   1050
         Left            =   135
         TabIndex        =   20
         Top             =   150
         Width           =   11385
         Begin VB.CommandButton cmdOrg 
            Caption         =   "..."
            Height          =   300
            Left            =   2295
            Style           =   1  'Graphical
            TabIndex        =   21
            TabStop         =   0   'False
            Top             =   540
            Width           =   315
         End
         Begin VB.CommandButton cmdSearchInstal 
            Caption         =   "แสดงข้อมูล"
            Height          =   375
            Left            =   9990
            TabIndex        =   1
            Top             =   525
            Width           =   1095
         End
         Begin EMS.SmartTextBox txtOrg 
            Height          =   315
            Left            =   2670
            TabIndex        =   22
            TabStop         =   0   'False
            Top             =   540
            Width           =   6195
            _ExtentX        =   10927
            _ExtentY        =   556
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
         Begin MSMask.MaskEdBox mskOrg 
            Height          =   300
            Left            =   1620
            TabIndex        =   0
            Top             =   540
            Width           =   630
            _ExtentX        =   1111
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin VB.Label lblDate 
            Alignment       =   2  'Center
            BackColor       =   &H00FFFFFF&
            Caption         =   "Date"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   222
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   300
            Left            =   3270
            TabIndex        =   29
            Top             =   90
            Width           =   4650
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ศูนย์เครื่องจักรกล"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   270
            TabIndex        =   23
            Top             =   540
            Width           =   1260
         End
      End
      Begin EMS_Control.SmartTab stbDetail 
         Height          =   330
         Left            =   135
         TabIndex        =   28
         Top             =   1260
         Width           =   3390
         _ExtentX        =   5980
         _ExtentY        =   582
         CaptionColor    =   4210752
         BeginProperty CaptionFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         DisableCaptionColor=   14737632
         FocusLineColor  =   0
         MenuStyle       =   0
         FixWidth        =   0   'False
      End
      Begin VB.Label lblOrderBy 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFF0E1&
         BackStyle       =   0  'Transparent
         Caption         =   "เรียงลำดับ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   8040
         TabIndex        =   32
         Top             =   1230
         Width           =   720
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10305
      TabIndex        =   18
      Top             =   6615
      Width           =   1335
   End
End
Attribute VB_Name = "frmEMSS273"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Type data_
   rentContract As String
   docNo As String
   docDate As String
   instalType As String
   InstalNo As String
   instalFrom As String
   instalTo  As String
   rentContractAmount As String
   rentCalAmount As String
   riderAmount As String
   discountAmount As String
   damageAmount As String
   totalAmount As String
   createUser As String
   createDate As String
   updateUser As String
   updateDate As String
   rentStatus As String
   numSave As String
   id As String
   Status As String
End Type
Private rentData(4) As data_
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS273"
Private Const SCREEN_ID = "EMSS273"
Private Const TITLE_NAME = "การคำนวณค่าเช่าส่งฝ่ายบัญชี"
Private Const CHK_TRUE = "1"
Private Const NON_CHK = "0"


Private Const CONS1_COL_CHK = 0
Private Const CONS1_COL_SEQ = 1
Private Const CONS1_COL_RENTER_NAME = 2
Private Const CONS1_COL_DOC_NO = 3
Private Const CONS1_COL_DOC_DATE = 4
Private Const CONS1_COL_INSTAL_NO = 5
Private Const CONS1_COL_ADJ_RENT_NO = 6
Private Const CONS1_COL_INSTAL_FROM_DATE = 7
Private Const CONS1_COL_INSTAL_TO_DATE = 8
Private Const CONS1_COL_NET_INSTAL_RENT_AMT = 9
Private Const CONS1_COL_INSTAL_ID = 10
Private Const CONS1_COL_RENT_ID = 11
Private Const CONS1_COL_RENTER_ID = 12
Private Const CONS1_COL_RENTER_TYPE = 13
Private Const CONS1_COL_INSTAL_RENT_DAYS = 14
Private Const CONS1_COL_BUDGET_EQUIP_TYPE = 15
Private Const CONS1_COL_ADJ_RENT_ID = 16
Private Const CONS1_COL_COUNT = 17


Private Const CONS2_COL_CHK = 0
Private Const CONS2_COL_SEQ = 1
Private Const CONS2_COL_RENTER_NAME = 2
Private Const CONS2_COL_DOC_NO = 3
Private Const CONS2_COL_DOC_DATE = 4
Private Const CONS2_COL_INSTAL_NO = 5
Private Const CONS2_COL_ADJ_RENT_NO = 6
Private Const CONS2_COL_INSTAL_FROM_DATE = 7
Private Const CONS2_COL_INSTAL_TO_DATE = 8
Private Const CONS2_COL_NET_INSTAL_RENT_AMT = 9
Private Const CONS2_COL_OT_AMT = 10
Private Const CONS2_COL_RENT_AMT = 11
Private Const CONS2_COL_DRIVE_AMT = 12
Private Const CONS2_COL_DISCOUNT_AMT = 13
Private Const CONS2_COL_VAT_AMT = 14
Private Const CONS2_COL_FINE_AMT = 15
Private Const CONS2_COL_NET_RENT_AMT = 16
Private Const CONS2_COL_CAL_INSTAL_RENT_ID = 17
Private Const CONS2_COL_INSTAL_ID = 18
Private Const CONS2_COL_RENT_ID = 19
Private Const CONS2_COL_RENTER_ID = 20
Private Const CONS2_COL_RENTER_TYPE = 21
Private Const CONS2_COL_BUDGET_EQUIP_TYPE = 22
Private Const CONS2_COL_INSTAL_RENT_DAYS = 23
Private Const CONS2_COL_DISCOUNT_PERCENT = 24
Private Const CONS2_COL_VAT_PERCENT = 25
Private Const CONS2_COL_ADJ_RENT_ID = 26
Private Const CONS2_COL_VAT_FLAG = 27
Private Const CONS2_COL_COUNT_DOH = 28
Private Const CONS2_COL_MAX_INSTAL_NO = 29
Private Const CONS2_COL_CAL_USER = 30
Private Const CONS2_COL_CAL_DATE = 31
Private Const CONS2_COL_COUNT = 32
  

Private Const CONS3_COL_CHK = 0
Private Const CONS3_COL_SEQ = 1
Private Const CONS3_COL_SEND_DATE = 2
Private Const CONS3_COL_SEND_NO = 3
Private Const CONS3_COL_RENTER_NAME = 4
Private Const CONS3_COL_DOC_NO = 5
Private Const CONS3_COL_DOC_DATE = 6
Private Const CONS3_COL_INSTAL_NO = 7
Private Const CONS3_COL_ADJ_RENT_NO = 8
Private Const CONS3_COL_INSTAL_FROM_DATE = 9
Private Const CONS3_COL_INSTAL_TO_DATE = 10
Private Const CONS3_COL_NET_INSTAL_RENT_AMT = 11
Private Const CONS3_COL_OT_AMT = 12
Private Const CONS3_COL_RENT_AMT = 13
Private Const CONS3_COL_DRIVE_AMT = 14
Private Const CONS3_COL_DISCOUNT_AMT = 15
Private Const CONS3_COL_VAT_AMT = 16
Private Const CONS3_COL_FINE_AMT = 17
Private Const CONS3_COL_NET_RENT_AMT = 18
Private Const CONS3_COL_SIGN_CREATE_NAME = 19
Private Const CONS3_COL_SIGN_CREATE_DATE = 20
Private Const CONS3_COL_SIGN_VERIFY_NAME = 21
Private Const CONS3_COL_SIGN_VERIFY_DATE = 22
Private Const CONS3_COL_INSTAL_ID = 23
Private Const CONS3_COL_RENT_ID = 24
Private Const CONS3_COL_RENTER_ID = 25
Private Const CONS3_COL_SEND_RENT_ID = 26
Private Const CONS3_COL_RENTER_TYPE = 27
Private Const CONS3_COL_BUDGET_EQUIP_TYPE = 28
Private Const CONS3_COL_INSTAL_RENT_DAYS = 29
Private Const CONS3_COL_VAT_FLAG = 30
Private Const CONS3_COL_ADJ_RENT_ID = 31
Private Const CONS3_COL_SIGN_CREATE_POS = 32
Private Const CONS3_COL_SIGN_VERIFY_POS = 33
Private Const CONS3_COL_CAL_INSTAL_RENT_ID = 34
Private Const CONS3_COL_COUNT = 35

Private Const ORDER_BY_1 = "ประเภทผู้เช่า และ ชื่อผู้เช่า"
Private Const ORDER_BY_2 = "รอบเก็บเงินจากวันที่"
Private Const ORDER_BY_3 = "รอบเก็บเงินถึงวันที่"

Private monthName(12) As String 'JANUARY,FEBRUARY,MARCH,APRIL,MAY,JUNE,JULY,AUGUST,SEPTEMBER,OCTOBER,NOVEMBER,DECEMBER

Private CHK(3) As Integer
Dim pData() As String
Private mGridEX As CGridEX
Private mArray As CgrdArray
Private isSearchAll As Boolean
Private mGridEX2 As CGridEX
Private mArray2 As CgrdArray

Private mGridEX3 As CGridEX
Private mArray3 As CgrdArray
Dim isSearch As Boolean
Private iMode As Enum_ScrMode
Private mOrgId As String
Private Sub setTab()
On Error GoTo ErrHandle

   'stbDetail.DrawImage
   stbDetail.Left = 135

   
   Frame2.Left = 135
   Frame2.top = 1575
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTab")
   Err.Raise gErrhandler.LastErrNo, "SetTab", gErrhandler.LastErrMsg
End Sub

Private Sub SetTab_Menu()
On Error GoTo ErrHandle


   Call stbDetail.AddMenu("งวดสัญญาเช่าที่ถึงกำหนด")
   Call stbDetail.AddMenu("รอส่งฝ่ายบัญชี")
   Call stbDetail.AddMenu("ส่งฝ่ายบัญชีแล้ว")
   
   Call InitCboOrderBy
   Call InitCboMonth
   
   stbDetail.DrawImage
   tab1.Width = Frame2.Width
   tab2.Width = Frame2.Width
   tab3.Width = Frame2.Width
   
   tab1.Height = Frame2.Height
   tab2.Height = Frame2.Height
   tab3.Height = Frame2.Height
   tab1.Left = 0
   tab2.Left = 0
   tab3.Left = 0
   
   tab1.top = 0
   tab2.top = 0
   tab3.top = 0
   
   tab1.BackColor = &HE8EFE0
   tab2.BackColor = &HE8EFE0
   tab3.BackColor = &HE8EFE0
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTab")
   Err.Raise gErrhandler.LastErrNo, "SetTab", gErrhandler.LastErrMsg
End Sub

Private Sub cboOrderBy_Change()
On Error GoTo ErrHandle
'   If Not mLock.LockUI Then
'      Exit Sub
'   End If
   If txtOrg.Text = "" Then GoTo BEFORE_EXIT
   Call LoadAllData(True)
'   stbDetail.Selected(0) = True
'   OnStbDetail_Click (0)

BEFORE_EXIT:
'   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboOrderBy_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub cboMonth1_Change()
On Error GoTo ErrHandle
'   If Not mLock.LockUI Then
'      Exit Sub
'   End If
   If txtOrg.Text = "" Then GoTo BEFORE_EXIT
   If mArray.ItemCount >= 1 Then
      chk1.value = 0
      mArray.Clear
      mGridEX.Rebind
   End If
   If Not ValidateData Then GoTo BEFORE_EXIT
   
     If Not LoadDataCurrInstall(True) Then
      mLock.UnlockUI
      iMode = Initial
   Else
      iMode = Ready
   End If
    
   Call SetButton(iMode)
   
   If grdData.Rowcount > 0 Then cmdCal.Enabled = cBoolTag(cmdCal.tag): chk1.Enabled = True
'   stbDetail.Selected(0) = True
'   OnStbDetail_Click (0)

BEFORE_EXIT:
'   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboMonth1_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboMonth2_Change()
On Error GoTo ErrHandle
'   If Not mLock.LockUI Then
'      Exit Sub
'   End If

   If txtOrg.Text = "" Then GoTo BEFORE_EXIT
   If mArray2.ItemCount >= 1 Then
      chk2.value = 0
      mArray2.Clear
      mGridEX2.Rebind
   End If
   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not LoadDataCalInstall Then
      mLock.UnlockUI
      iMode = Initial
   Else
      iMode = Ready
   End If
   
   Call SetButton(iMode)
   
   
   If grdData2.Rowcount > 0 Then
      cmdCalInstallRentD.Enabled = cBoolTag(cmdCalInstallRentD.tag)
      cmdCancelCal.Enabled = cBoolTag(cmdCancelCal.tag)
      cmdSendInstalRent.Enabled = cBoolTag(cmdSendInstalRent.tag)
      chk2.Enabled = True
   End If


'   stbDetail.Selected(0) = True
'   OnStbDetail_Click (0)

BEFORE_EXIT:
'   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboMonth2_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboMonth3_Change()
On Error GoTo ErrHandle
'   If Not mLock.LockUI Then
'      Exit Sub
'   End If
   If txtOrg.Text = "" Then GoTo BEFORE_EXIT
   If mArray3.ItemCount >= 1 Then
      chk3.value = 0
      mArray3.Clear
      mGridEX3.Rebind
   End If
   If Not ValidateData Then GoTo BEFORE_EXIT
   
   If Not LoadDataSendInstal Then
      mLock.UnlockUI
      iMode = Initial
   Else
      iMode = Ready
   End If
   
   Call SetButton(iMode)
   
   If grdData3.Rowcount > 0 Then
      cmdCancelSend.Enabled = cBoolTag(cmdCancelSend.tag)
      cmdPrintInstal.Enabled = cBoolTag(cmdPrintInstal.tag)
      cmdInvoid.Enabled = cBoolTag(cmdInvoid.tag)
      cmdInvoid.Visible = Not gAccImplementFlag
      chk3.Enabled = True
   End If
'   stbDetail.Selected(0) = True
'   OnStbDetail_Click (0)

BEFORE_EXIT:
'   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboMonth3_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboOrderBy_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call cboOrderBy_Change

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboOrderBy_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub cboMonth1_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call cboMonth1_Change

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboMonth1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboMonth2_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call cboMonth2_Change

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboMonth2_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboMonth3_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call cboMonth3_Change

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboMonth3_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chk1_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim tmpRow As Long
   Dim i As Long
   tmpRow = grdData.row
   For i = 1 To mArray.ItemCount
      mArray(i, CONS1_COL_CHK) = chk1.value
   Next i
   mGridEX.Rebind

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chk1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chk2_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim tmpRow As Long
   Dim i As Long
   tmpRow = grdData2.row
   For i = 1 To mArray2.ItemCount
      mArray2(i, CONS2_COL_CHK) = chk2.value
   Next i
   mGridEX2.Rebind

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chk2_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chk3_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim tmpRow As Long
   Dim i As Long
   tmpRow = grdData3.row
   For i = 1 To mArray3.ItemCount
      mArray3(i, CONS3_COL_CHK) = chk3.value
   Next i
   mGridEX3.Rebind

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chk3_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCal_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim sDetail As String
   sDetail = "คำนวณค่าเช่า"
   If MsgBox(GetMsg(Confirmation, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If
   If Not CalRent Then GoTo BEFORE_EXIT
   
   Call LoadAllData(False)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCal_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCalInstallRentD_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not UpdCalInstal Then GoTo BEFORE_EXIT
   Call LoadAllData(False)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCalInstallRentD_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancelCal_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim data() As String
   Dim sDetail As String
   Dim i As Long
   
   For i = 1 To mArray2.ItemCount
      If val(mArray2(i, CONS2_COL_CHK)) = 0 Or mArray2(i, CONS2_COL_ADJ_RENT_NO) <> "" Then GoTo NEXT_LOOP
      
      If mArray2(i, CONS2_COL_INSTAL_NO) <> mArray2(i, CONS2_COL_MAX_INSTAL_NO) Then
         Call GetResMsg(0, GetMsg(Invalid_Data, "งวดสัญญาเช่า", " กรุณาเลือกงวดล่าสุด ( งวดที่" & mArray2(i, CONS2_COL_MAX_INSTAL_NO) & " สัญญาเช่าเลขที่ " & mArray2(i, CONS2_COL_DOC_NO) & ") เท่านั้น"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         grdData2.SetFocus
         grdData2.row = i
         GoTo BEFORE_EXIT
      End If
NEXT_LOOP:
   Next i
      
   
   If Not ValidateDataGridCal2(data) Then GoTo BEFORE_EXIT
   
   sDetail = "ยกเลิกการคำนวณค่าเช่า"
   If MsgBox(GetMsg(Confirmation, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If
   If Not CancelCalRent(data) Then GoTo BEFORE_EXIT
   Call LoadAllData(False)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelCal_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancelSend_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not CancelSendInstal("1") Then GoTo BEFORE_EXIT
    
   Call LoadAllData(False)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelSend_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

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



Private Sub cmdInvoid_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not CancelSendInstal("2") Then GoTo BEFORE_EXIT
    
   Call LoadAllData(False)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdInvoid_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrg_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim frm As frmEMSS229
   Dim sData As String

   Set frm = New frmEMSS229
  
   Load frm
   frm.gService_Type = "P"
   frm.gAmphur_Level = "Y"
   frm.show vbModal
   
   If Not frm.SelectCancel Then
      sData = frm.gORG_CODE & frm.gORG_SUBCODE
      mskOrg.Text = Format_Org(sData)
      txtOrg.Text = frm.gORG_NAME
   End If
   mLock.UnlockUI
   If mskOrg.Enabled Then mskOrg.SetFocus
   Unload frm

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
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
   
   If Not LoadDataCurrInstall Then
      GoTo BEFORE_EXIT
   Else
      iMode = Ready
   End If
   
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   
   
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

Private Function PrintReport()
On Error GoTo ErrHandle

   Dim cls As clsRptEMSR218
   Dim pVSP As SVSP
   
   Load frmPreview
   Set cls = New clsRptEMSR218
   Set pVSP = frmPreview.mSVSP
   

   cls.LET_REPORT_NAME = TITLE_NAME
   
   cls.LET_VSP = pVSP
   cls.LET_SEND_DATE_FR = DateDMY2YMD(mArray3(grdData3.row, CONS3_COL_SEND_DATE))
   cls.LET_SEND_DATE_TO = DateDMY2YMD(mArray3(grdData3.row, CONS3_COL_SEND_DATE))
   cls.LET_RENT_ORG_ID = mOrgId
   cls.LET_RENT_ORG_CODE = mskOrg.Text
   cls.LET_RENT_ORG_NAME = txtOrg.Text
   'cls.INV_FLAG = "Y"
   cls.SEND_NO = mArray3(grdData3.row, CONS3_COL_SEND_NO)
   If cls.PrintReport Then
      Call Openform_Child(frmPreview, frmMain.hwnd, True)
   Else
      If Not frmPreview Is Nothing Then
         Unload frmPreview
      End If
   End If
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintReport")
   Err.Raise gErrhandler.LastErrNo, "PrintReport", gErrhandler.LastErrMsg
End Function

Private Function ValidatePrintData() As Boolean
On Error GoTo ErrHandle
   ValidatePrintData = False
   Dim hasChk As Boolean
   Dim i As Long
   hasChk = False
   For i = 1 To mArray3.ItemCount
      If val(mArray3(i, CONS3_COL_CHK)) <> 0 Then
         If hasChk Then
            Call GetResMsg(0, "ไม่สามารถเลือกงวดค่าเช่ามากกว่า 1 งวดได้", , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            grdData3.SetFocus
            GoTo BEFORE_EXIT
         Else
            hasChk = True
         End If
      End If
   Next i
   
   If Not hasChk Then
      Call GetResMsg(0, "กรุณาเลือกรายการที่ต้องการพิมพ์รายงาน", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      grdData3.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   ValidatePrintData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidatePrintData")
   Err.Raise gErrhandler.LastErrNo, "ValidatePrintData", gErrhandler.LastErrMsg
End Function

Private Sub cmdPrintInstal_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   'If Not ValidatePrintData Then GoTo BEFORE_EXIT
   Call PrintReport

   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrintInstal_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSearchInstal_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   cboMonth1.Text = "ทุกเดือน"
   cboMonth2.Text = "ทุกเดือน"
   cboMonth3.Text = "ทุกเดือน"
   Call LoadAllData(True)
'   stbDetail.Selected(0) = True
'   OnStbDetail_Click (0)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearchInstal_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub cmdSendInstalRent_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not ChkCurrInstalRent Then GoTo BEFORE_EXIT
   If Not SendInstalRent Then GoTo BEFORE_EXIT
   Call LoadAllData(False)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSendInstalRent_Click")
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

   Call Refresh_Tab_Control(Me)
   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = SCREEN_ID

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
mLock.init Me
   If Not mLock.LockUI Then
      Exit Sub
   End If
   isSearchAll = False

   iMode = Initial
   Me.tag = SCREEN_ID & "-" & gCurrBudgetEquipType
   cmdCalInstallRentD.tag = "CAL_INSTALL"
   cmdCancelCal.tag = "CANCEL_CAL_INSTALL"
   cmdSendInstalRent.tag = "SEND_INSTALL"
   cmdCancelSend.tag = "CANCEL_SEND"
   cmdPrintInstal.tag = "PRINT_INSTALL"
   cmdCal.tag = "CAL"
   cmdInvoid.tag = "INVOICE"
   cmdSearchInstal.tag = "SEARCH"
   Call InitForm_Style(Me, True, True, True)
   Call SetButton(iMode)
   
   Call SetTab_Menu
   
   Call setTab
   
   
   Set mGridEX = New CGridEX
   Set mArray = New CgrdArray
   
   Set mGridEX2 = New CGridEX
   Set mArray2 = New CgrdArray
   
   Set mGridEX3 = New CGridEX
   Set mArray3 = New CgrdArray
   Call InitGrid1
   Call initGrid2
   Call initGrid3
      
   lblDate.Caption = CInternalToThaiLongDate(Mid$(gCurrentDateTime, 1, 10))
   
   stbDetail.ShowMenu
   stbDetail.Selected(0) = True
   mskOrg.Text = Format_Org(gUser.ORG_CODE & gUser.Org_SubCode)
   txtOrg.Text = gUser.ORG_NAME
   mOrgId = gUser.ORG_ID
   If gUser.Org_Center <> "Y" Then
'      mskOrg.enabled = False
'      cmdOrg.enabled = False
'      cmdInvoid.enabled = False
   End If
   
   Call LoadAllData(False)
   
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


Private Sub grdData_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim row As Long
   Dim i As Long
   row = grdData.row
   If grdData.COL <> 1 Then GoTo BEFORE_EXIT
      
   If mArray(row, CONS1_COL_CHK) <> "" And mArray(row, CONS1_COL_CHK) = "1" Then
     mArray(row, CONS1_COL_CHK) = "0"
   Else: mArray(row, CONS1_COL_CHK) = "1"
   End If
   
   If grdData.Rowcount < 1 Then GoTo BEFORE_EXIT
   chk1.value = 0
   For i = 1 To mArray.ItemCount
      If mArray(i, CONS1_COL_CHK) = "" Or mArray(i, CONS1_COL_CHK) = "0" Then chk1.value = 0: GoTo BEFORE_EXIT
   Next i

   chk1.value = 1
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Sub grdData2_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim row As Long
   Dim i As Long
   row = grdData2.row
   If grdData2.COL <> 1 Then GoTo BEFORE_EXIT
   
   If val(mArray2(row, CONS2_COL_CHK)) <> 0 Then
     mArray2(row, CONS2_COL_CHK) = "0"
   Else: mArray2(row, CONS2_COL_CHK) = "1"
   End If
   
   If grdData2.Rowcount < 1 Then GoTo BEFORE_EXIT
   chk2.value = 0
   For i = 1 To mArray2.ItemCount
      If mArray2(i, CONS2_COL_CHK) = "" Or mArray2(i, CONS2_COL_CHK) = "0" Then chk2.value = 0: GoTo BEFORE_EXIT
   Next i

   chk2.value = 1
   
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData2_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData2_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
   
   If val(mArray2(grdData2.row, CONS2_COL_COUNT_DOH)) <= 0 And mArray2(grdData2.row, CONS2_COL_COUNT_DOH) <> "" Then
      cmdSendInstalRent.Caption = "รับทราบ"
      lblRemark.Visible = True
      
   Else
      cmdSendInstalRent.Caption = "ยืนยันส่งฝ่ายบัญชี"
      lblRemark.Visible = False
      
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData2_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData3_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim row As Long
   Dim i As Long
   row = grdData3.row
   If grdData3.COL <> 1 Then GoTo BEFORE_EXIT
      
   If val(mArray3(row, CONS3_COL_CHK)) <> 0 Then
     mArray3(row, CONS3_COL_CHK) = "0"
   Else: mArray3(row, CONS3_COL_CHK) = "1"
   End If
   
   If grdData3.Rowcount < 1 Then GoTo BEFORE_EXIT
   chk3.value = 0
   For i = 1 To mArray3.ItemCount
      If mArray3(i, CONS3_COL_CHK) = "" Or mArray3(i, CONS3_COL_CHK) = "0" Then chk3.value = 0: GoTo BEFORE_EXIT
   Next i

   chk3.value = 1
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData3_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   txtOrg.Text = ""
   ClearAllData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightMaskEdBox(mskOrg)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim orgCode As String
   Dim orgSubCode As String
   Dim orgName As String
   
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   
   If Not GetOrg(orgCode, orgSubCode, mOrgId, orgName, mskOrg) Then
      mLock.UnlockUI
      mskOrg.SetFocus
      GoTo BEFORE_EXIT
   End If
   mskOrg.Text = Format_Org(orgCode & orgSubCode)
   txtOrg.Text = orgName


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Function OnStbDetail_Click(Index As Integer)
On Error GoTo ErrHandle

   tab1.Visible = False
   tab2.Visible = False
   tab3.Visible = False
   
   Select Case Index
         Case 0
            tab1.Visible = True
            If grdData.Rowcount > 0 Then cmdCal.Enabled = cBoolTag(cmdCal.tag): chk1.Enabled = True
         Case 1
            tab2.Visible = True
            If grdData2.Rowcount > 0 Then
               cmdCalInstallRentD.Enabled = cBoolTag(cmdCalInstallRentD.tag)
               cmdCancelCal.Enabled = cBoolTag(cmdCancelCal.tag)
               cmdSendInstalRent.Enabled = cBoolTag(cmdSendInstalRent.tag)
               chk2.Enabled = True
            End If

         Case 2
            tab3.Visible = True
            If grdData3.Rowcount > 0 Then
               cmdCancelSend.Enabled = cBoolTag(cmdCancelSend.tag)
               cmdPrintInstal.Enabled = cBoolTag(cmdPrintInstal.tag)
               cmdInvoid.Enabled = cBoolTag(cmdInvoid.tag)
               cmdInvoid.Visible = Not gAccImplementFlag
               chk3.Enabled = True
            End If

   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnStbDetail_Click")
   Err.Raise gErrhandler.LastErrNo, "OnStbDetail_Click", gErrhandler.LastErrMsg
End Function

Private Sub stbDetail_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call OnStbDetail_Click(Index)
BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "stbDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub InitGrid1()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Dim fmtCon As JSFmtCondition

   Call Grid_Init_Default(grdData, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditCheckBox, "", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้เช่า", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่สัญญาเช่า", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลงวันที่", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "งวดที่", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "แก้ไขค่าเช่าครั้งที่", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รอบเก็บเงิน จากวันที่", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ถึงวันที่", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเช่าตามสัญญาเช่า", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "INSTAL_ID", 2, jgexAlignRight, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "RENT_ID", 2, jgexAlignRight, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "RENTER_ID", 2, jgexAlignRight, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "RENTER_TYPE", 2, jgexAlignRight, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "RENTER_NAME", 2, jgexAlignRight, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "INSTAL_RENT_DAYS", 2, jgexAlignRight, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "RENT_ID", 2, jgexAlignRight, , , False)

   m_TotalWidth = 24

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)

   Call mArray.init(CONS1_COL_COUNT)

   Call mGridEX.InitObject(grdData, mArray, , False)
   
   grdData.Columns(CONS1_COL_CHK + 1).Width = 420
   grdData.Columns(CONS1_COL_SEQ + 1).Width = 735
   grdData.Columns(CONS1_COL_RENTER_NAME + 1).Width = 2505
   grdData.Columns(CONS1_COL_DOC_NO + 1).Width = 1575
   grdData.Columns(CONS1_COL_DOC_DATE + 1).Width = 1185
   grdData.Columns(CONS1_COL_INSTAL_NO + 1).Width = 645
   grdData.Columns(CONS1_COL_INSTAL_FROM_DATE + 1).Width = 1980
   grdData.Columns(CONS1_COL_INSTAL_TO_DATE + 1).Width = 1215
   grdData.Columns(CONS1_COL_NET_INSTAL_RENT_AMT + 1).Width = 1710
   grdData.Columns(CONS1_COL_ADJ_RENT_NO + 1).Width = 1350
   
   grdData.FrozenColumns = 1

   mGridEX.Prompt_Add (1)
   mGridEX.AutoSortColumn = False
   mGridEX.NotColumnResize = True
   Set fmtCon = grdData.FmtConditions.Add(CONS1_COL_ADJ_RENT_NO + 1, jgexNotEqual, "")
   fmtCon.FormatStyle.BackColor = &HC0E0FF

   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid2()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Dim fmtCon As JSFmtCondition

   Call Grid_Init_Default(grdData2, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditCheckBox, "", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้เช่า", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่สัญญาเช่า", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลงวันที่", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "งวดที่", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "แก้ไขค่าเช่าครั้งที่", 2, jgexAlignCenter)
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
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "VAT_FLAG", 2, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "COUNT_DOH", 2, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "MAX_INSTAL_NO", 2, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้คำนวณ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่คำนวณ", 2, jgexAlignCenter)

   m_TotalWidth = 26

   Call CrateGrid(grdData2, m_GXColumns, m_TotalWidth)

   Call mArray2.init(CONS2_COL_COUNT)

   Call mGridEX2.InitObject(grdData2, mArray2, , False)
    
   grdData2.Columns(CONS2_COL_CHK + 1).Width = 435
   grdData2.Columns(CONS2_COL_SEQ + 1).Width = 765
   grdData2.Columns(CONS2_COL_RENTER_NAME + 1).Width = 2505
   grdData2.Columns(CONS2_COL_DOC_NO + 1).Width = 1500
   grdData2.Columns(CONS2_COL_DOC_DATE + 1).Width = 1140
   grdData2.Columns(CONS2_COL_INSTAL_NO + 1).Width = 765
   grdData2.Columns(CONS2_COL_INSTAL_FROM_DATE + 1).Width = 1710
   grdData2.Columns(CONS2_COL_INSTAL_TO_DATE + 1).Width = 1035
   
   grdData2.Columns(CONS2_COL_NET_INSTAL_RENT_AMT + 1).Width = 1710
   grdData2.Columns(CONS2_COL_OT_AMT + 1).Width = 1750
   grdData2.Columns(CONS2_COL_RENT_AMT + 1).Width = 1695
   grdData2.Columns(CONS2_COL_DRIVE_AMT + 1).Width = 2085
   grdData2.Columns(CONS2_COL_DISCOUNT_AMT + 1).Width = 1020
   grdData2.Columns(CONS2_COL_VAT_AMT + 1).Width = 1125
   grdData2.Columns(CONS2_COL_FINE_AMT + 1).Width = 1275
   grdData2.Columns(CONS2_COL_NET_RENT_AMT + 1).Width = 1785
   grdData2.Columns(CONS2_COL_ADJ_RENT_NO + 1).Width = 1440
   grdData2.Columns(CONS2_COL_CAL_USER + 1).Width = 1500
   grdData2.Columns(CONS2_COL_CAL_DATE + 1).Width = 1800

   grdData2.FrozenColumns = 1

   mGridEX2.Prompt_Add (1)
   mGridEX2.AutoSortColumn = False
   mGridEX2.NotColumnResize = True
   Set fmtCon = grdData2.FmtConditions.Add(CONS2_COL_ADJ_RENT_NO + 1, jgexNotEqual, "")
   fmtCon.FormatStyle.BackColor = &HC0E0FF

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub



Private Sub initGrid3()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Dim fmtCon As JSFmtCondition

   Call Grid_Init_Default(grdData3, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditCheckBox, "", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันเวลาส่งฝ่ายบัญชี", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ครั้งที่ส่งฝ่ายบัญชี", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้เช่า", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่สัญญาเช่า", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลงวันที่", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "งวดที่", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "แก้ไขค่าเช่าครั้งที่", 2, jgexAlignCenter)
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
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้จัดทำ", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จัดทำ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้ตรวจสอบ", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ตรวจสอบ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "INSTAL_ID", 2, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "RENT_ID", 2, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "RENTER_ID", 2, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "SEND_RENT_ID", 2, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "RENTER_TYPE", 2, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "BUDGET_EQUIP_TYPE", 2, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "INSTAL_RENT_DAYS", 2, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "VAT_FLAG", 2, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ADJ_RENT_ID", 2, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "SIGN_CREATE_POS", 2, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "SIGN_VERIFY_POS", 2, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "CAL_INSTAL_RENT_ID", 2, jgexAlignCenter, , , False)

   m_TotalWidth = 26

   Call CrateGrid(grdData3, m_GXColumns, m_TotalWidth)

   Call mArray3.init(CONS3_COL_COUNT)

   Call mGridEX3.InitObject(grdData3, mArray3, , False)


   grdData3.Columns(CONS3_COL_CHK + 1).Width = 405
   grdData3.Columns(CONS3_COL_SEQ + 1).Width = 675
   grdData3.Columns(CONS3_COL_SEND_DATE + 1).Width = 1740
   grdData3.Columns(CONS3_COL_SEND_NO + 1).Width = 1620
   grdData3.Columns(CONS3_COL_RENTER_NAME + 1).Width = 2400
   grdData3.Columns(CONS3_COL_DOC_NO + 1).Width = 1470
   grdData3.Columns(CONS3_COL_DOC_DATE + 1).Width = 1095
   grdData3.Columns(CONS3_COL_INSTAL_NO + 1).Width = 660
   grdData3.Columns(CONS3_COL_INSTAL_FROM_DATE + 1).Width = 1725
   grdData3.Columns(CONS3_COL_INSTAL_TO_DATE + 1).Width = 1230
   grdData3.Columns(CONS3_COL_NET_INSTAL_RENT_AMT + 1).Width = 1680
   grdData3.Columns(CONS3_COL_OT_AMT + 1).Width = 1750
   grdData3.Columns(CONS3_COL_RENT_AMT + 1).Width = 1785
   grdData3.Columns(CONS3_COL_DRIVE_AMT + 1).Width = 2040
   grdData3.Columns(CONS3_COL_DISCOUNT_AMT + 1).Width = 1635
   grdData3.Columns(CONS3_COL_VAT_AMT + 1).Width = 1800
   grdData3.Columns(CONS3_COL_FINE_AMT + 1).Width = 1515
   grdData3.Columns(CONS3_COL_NET_RENT_AMT + 1).Width = 1860
   grdData3.Columns(CONS3_COL_SIGN_CREATE_NAME + 1).Width = 1575
   grdData3.Columns(CONS3_COL_SIGN_CREATE_DATE + 1).Width = 1065
   grdData3.Columns(CONS3_COL_SIGN_VERIFY_NAME + 1).Width = 2010
   grdData3.Columns(CONS3_COL_SIGN_VERIFY_DATE + 1).Width = 1335
   grdData3.Columns(CONS3_COL_ADJ_RENT_NO + 1).Width = 1455
   grdData3.Columns(CONS3_COL_INSTAL_ID + 1).Width = 915

   grdData3.FrozenColumns = 1

   mGridEX3.Prompt_Add (1)

   mGridEX3.AutoSortColumn = False
   mGridEX3.NotColumnResize = True
   

   Set fmtCon = grdData3.FmtConditions.Add(CONS3_COL_ADJ_RENT_NO + 1, jgexNotEqual, "")
   fmtCon.FormatStyle.BackColor = &HC0E0FF
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub
Private Sub SetButton(p_iActMode As Enum_ScrMode)
On Error GoTo ErrHandle
Dim obj As control

   Select Case p_iActMode
   
      Case Initial
         cmdCalInstallRentD.Enabled = False
         cmdCancelCal.Enabled = False
         cmdCancelSend.Enabled = False
         cmdPrintInstal.Enabled = False
         cmdCal.Enabled = False
         cmdSendInstalRent.Enabled = False
         cmdInvoid.Enabled = False
         chk2.Enabled = False
         chk1.Enabled = False
         chk3.Enabled = False
      Case Ready
         cmdCalInstallRentD.Enabled = cBoolTag(cmdCalInstallRentD.tag)
         cmdCancelCal.Enabled = cBoolTag(cmdCancelCal.tag)
         cmdCancelSend.Enabled = cBoolTag(cmdCancelSend.tag)
         cmdPrintInstal.Enabled = cBoolTag(cmdPrintInstal.tag)
         cmdSearchInstal.Enabled = cBoolTag(cmdSearchInstal.tag)
         cmdCal.Enabled = cBoolTag(cmdCal.tag)
         cmdSendInstalRent.Enabled = cBoolTag(cmdSendInstalRent.tag)
         cmdInvoid.Enabled = cBoolTag(cmdInvoid.tag)
         chk1.Enabled = True
         chk2.Enabled = True
         chk3.Enabled = True
         If grdData2.Rowcount < 1 Then
            cmdCalInstallRentD.Enabled = False
            cmdCancelCal.Enabled = False
            cmdSendInstalRent.Enabled = False
            chk2.Enabled = False
         End If
         If grdData3.Rowcount < 1 Then cmdCancelSend.Enabled = False: cmdPrintInstal.Enabled = False: chk3.Enabled = False: cmdInvoid.Enabled = False
         If grdData.Rowcount < 1 Then cmdCal.Enabled = False: chk1.Enabled = False
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetButton")
   Err.Raise gErrhandler.LastErrNo, "SetButton", gErrhandler.LastErrMsg
End Sub


Private Function AddVar(pSASD As Long) As Boolean
On Error GoTo ErrHandle
Dim orgCodeFrom As String
Dim orgCodeTo As String
Dim orderby As Integer
AddVar = False
   orderby = cboOrderBy.listindex + 1
   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   orgCodeFrom = Format_Org(mskOrg.Text, False)
   orgCodeTo = Format_Org(mskOrg.Text, False)
   'input Data
   If Not SASDAddVar(gSASc, pSASD, "ORG_FULLCODE", orgCodeFrom) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_CENTER", gUser.Org_Center) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORDER_BY", orderby) Then GoTo BEFORE_EXIT

AddVar = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVar")
   Err.Raise gErrhandler.LastErrNo, "AddVar", gErrhandler.LastErrMsg
End Function

Private Function LoadDataCurrInstall(Optional isShowMsg As Boolean = True) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim cls As clsPipeData
Dim i As Long
LoadDataCurrInstall = False

   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "INSTAL_MONTH", GetCboMonth(cboMonth1.Text)) Then GoTo BEFORE_EXIT
   If Not CallService(gSASc, "E2_LstCurrInstalRent", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   
   'Check data
   If isShowMsg Then
      Call SASDShow_Return_Get(gSASc, rcode, , " งวดสัญญาเช่าที่ถึงกำหนด")
   Else
      If gSASc.SASDGetValue(rcode, "RET_CODE") <> "0" Then GoTo BEFORE_EXIT
   End If

   sData = gSASc.SASDGetValue(rcode, "ROW_COUNT")
   Rowcount = val(sData)
   
   Set cls = New clsPipeData
   If Not cls.init(gSASc, ColumnPipe, Rowcount, CONS1_COL_COUNT, rcode) Then GoTo BEFORE_EXIT
   mArray.Clear

   Call cls.SetValue(CONS1_COL_INSTAL_ID, "INSTAL_ID")
   Call cls.SetValue(CONS1_COL_RENT_ID, "RENT_ID")
   Call cls.SetValue(CONS1_COL_RENTER_ID, "RENTER_ID")
   Call cls.SetValue(CONS1_COL_RENTER_TYPE, "RENTER_TYPE")
   Call cls.SetValue(CONS1_COL_RENTER_NAME, "RENTER_NAME")
   Call cls.SetValue(CONS1_COL_DOC_NO, "DOC_NO")
   Call cls.SetValue(CONS1_COL_DOC_DATE, "DOC_DATE")
   Call cls.SetValue(CONS1_COL_BUDGET_EQUIP_TYPE, "BUDGET_EQUIP_TYPE")
   Call cls.SetValue(CONS1_COL_INSTAL_NO, "INSTAL_NO")
   Call cls.SetValue(CONS1_COL_INSTAL_RENT_DAYS, "INSTAL_RENT_DAYS")
   Call cls.SetValue(CONS1_COL_INSTAL_FROM_DATE, "INSTAL_FROM_DATE")
   Call cls.SetValue(CONS1_COL_INSTAL_TO_DATE, "INSTAL_TO_DATE")
   Call cls.SetValue(CONS1_COL_NET_INSTAL_RENT_AMT, "NET_INSTAL_RENT_AMT")
   Call cls.SetValue(CONS1_COL_ADJ_RENT_NO, "ADJ_RENT_NO")
   Call cls.SetValue(CONS1_COL_ADJ_RENT_ID, "ADJ_RENT_ID")

   
   For i = 1 To Rowcount
      ReDim pData(0 To CONS1_COL_COUNT) As String
      pData(CONS1_COL_SEQ) = i
      pData(CONS1_COL_CHK) = NON_CHK
      pData(CONS1_COL_INSTAL_ID) = cls.GetValue(CONS1_COL_INSTAL_ID)
      pData(CONS1_COL_RENT_ID) = cls.GetValue(CONS1_COL_RENT_ID)
      pData(CONS1_COL_RENTER_ID) = cls.GetValue(CONS1_COL_RENTER_ID)
      pData(CONS1_COL_RENTER_TYPE) = cls.GetValue(CONS1_COL_RENTER_TYPE)
      pData(CONS1_COL_RENTER_NAME) = cls.GetValue(CONS1_COL_RENTER_NAME)
      pData(CONS1_COL_DOC_NO) = cls.GetValue(CONS1_COL_DOC_NO)
      pData(CONS1_COL_DOC_DATE) = ThaiDate(cls.GetValue(CONS1_COL_DOC_DATE))
      pData(CONS1_COL_BUDGET_EQUIP_TYPE) = cls.GetValue(CONS1_COL_BUDGET_EQUIP_TYPE)
      pData(CONS1_COL_INSTAL_NO) = cls.GetValue(CONS1_COL_INSTAL_NO)
      pData(CONS1_COL_INSTAL_RENT_DAYS) = cls.GetValue(CONS1_COL_INSTAL_RENT_DAYS)
      pData(CONS1_COL_INSTAL_FROM_DATE) = ThaiDate(cls.GetValue(CONS1_COL_INSTAL_FROM_DATE))
      pData(CONS1_COL_INSTAL_TO_DATE) = ThaiDate(cls.GetValue(CONS1_COL_INSTAL_TO_DATE))
      pData(CONS1_COL_NET_INSTAL_RENT_AMT) = Format_Number(cls.GetValue(CONS1_COL_NET_INSTAL_RENT_AMT))
      pData(CONS1_COL_ADJ_RENT_NO) = cls.GetValue(CONS1_COL_ADJ_RENT_NO)
      pData(CONS1_COL_ADJ_RENT_ID) = cls.GetValue(CONS1_COL_ADJ_RENT_ID)
      
      mArray.Add pData
   Next i
   mGridEX.Rebind
LoadDataCurrInstall = True
BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataCurrInstall")
   Err.Raise gErrhandler.LastErrNo, "LoadDataCurrInstall", gErrhandler.LastErrMsg
End Function

Private Function LoadDataCalInstall(Optional isShowMsg As Boolean = True) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim cls As clsPipeData
Dim i As Long
LoadDataCalInstall = False


   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "INSTAL_MONTH", GetCboMonth(cboMonth2.Text)) Then GoTo BEFORE_EXIT
   If Not CallService(gSASc, "E2_LstCalInstalRent", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If isShowMsg Then
      Call SASDShow_Return_Get(gSASc, rcode, , " รอส่งฝ่ายบัญชี")
   Else
      If gSASc.SASDGetValue(rcode, "RET_CODE") <> "0" Then GoTo BEFORE_EXIT
   End If
   
'   If gSASc.SASDGetValue(rcode, "RET_CODE") <> "0" Then GoTo BEFORE_EXIT
   
   sData = gSASc.SASDGetValue(rcode, "ROW_COUNT")
   Rowcount = val(sData)
   
   Set cls = New clsPipeData
   If Not cls.init(gSASc, ColumnPipe, Rowcount, CONS2_COL_COUNT, rcode) Then GoTo BEFORE_EXIT
   mArray2.Clear
   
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
   Call cls.SetValue(CONS2_COL_COUNT_DOH, "CNT_DOH")
   Call cls.SetValue(CONS2_COL_VAT_PERCENT, "VAT_PERCENT")
   Call cls.SetValue(CONS2_COL_VAT_AMT, "VAT_AMT")
   Call cls.SetValue(CONS2_COL_FINE_AMT, "FINE_AMT")
   Call cls.SetValue(CONS2_COL_NET_RENT_AMT, "NET_RENT_AMT")
   Call cls.SetValue(CONS2_COL_ADJ_RENT_NO, "ADJ_RENT_NO")
   Call cls.SetValue(CONS2_COL_ADJ_RENT_ID, "ADJ_RENT_ID")
   Call cls.SetValue(CONS2_COL_CAL_USER, "CAL_USER")
   Call cls.SetValue(CONS2_COL_CAL_DATE, "CAL_DATE")
   
   
   
   For i = 1 To Rowcount
      ReDim pData(0 To CONS2_COL_COUNT) As String
      pData(CONS2_COL_SEQ) = i
      pData(CONS2_COL_CHK) = NON_CHK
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
      pData(CONS2_COL_NET_RENT_AMT) = Format_Number(cls.GetValue(CONS2_COL_NET_RENT_AMT))  ' 14
      pData(CONS2_COL_ADJ_RENT_NO) = cls.GetValue(CONS2_COL_ADJ_RENT_NO) ' 15
      pData(CONS2_COL_CAL_INSTAL_RENT_ID) = cls.GetValue(CONS2_COL_CAL_INSTAL_RENT_ID) ' 19
      pData(CONS2_COL_INSTAL_ID) = cls.GetValue(CONS2_COL_INSTAL_ID) ' 20
      pData(CONS2_COL_RENT_ID) = cls.GetValue(CONS2_COL_RENT_ID) ' 21
      pData(CONS2_COL_RENTER_ID) = cls.GetValue(CONS2_COL_RENTER_ID) ' 22
      pData(CONS2_COL_RENTER_TYPE) = cls.GetValue(CONS2_COL_RENTER_TYPE) ' 23
      pData(CONS2_COL_RENTER_NAME) = cls.GetValue(CONS2_COL_RENTER_NAME) ' 24
      pData(CONS2_COL_BUDGET_EQUIP_TYPE) = cls.GetValue(CONS2_COL_BUDGET_EQUIP_TYPE) ' 25
      pData(CONS2_COL_INSTAL_RENT_DAYS) = cls.GetValue(CONS2_COL_INSTAL_RENT_DAYS) ' 26
      pData(CONS2_COL_DISCOUNT_PERCENT) = cls.GetValue(CONS2_COL_DISCOUNT_PERCENT) ' 27
      pData(CONS2_COL_VAT_PERCENT) = cls.GetValue(CONS2_COL_VAT_PERCENT) ' 28
      pData(CONS2_COL_ADJ_RENT_ID) = cls.GetValue(CONS2_COL_ADJ_RENT_ID) ' 29
      pData(CONS2_COL_VAT_FLAG) = cls.GetValue(CONS2_COL_VAT_FLAG) ' 32
      If pData(CONS2_COL_VAT_FLAG) = "N" Then pData(CONS2_COL_VAT_AMT) = "-"
      pData(CONS2_COL_COUNT_DOH) = cls.GetValue(CONS2_COL_COUNT_DOH)
      pData(CONS2_COL_CAL_USER) = cls.GetValue(CONS2_COL_CAL_USER)
      pData(CONS2_COL_CAL_DATE) = UserDateToThai(cls.GetValue(CONS2_COL_CAL_DATE))

      mArray2.Add pData
    Next i
    
    If Rowcount > 0 Then FindMaxInstalNO
    
    
    mGridEX2.Rebind
LoadDataCalInstall = True
BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataCalInstall")
   Err.Raise gErrhandler.LastErrNo, "LoadDataCalInstall", gErrhandler.LastErrMsg
End Function

Private Sub FindMaxInstalNO()
On Error GoTo ErrHandle
   Dim i As Long
   Dim j As Long
   Dim maxInstalNo As Long
   Dim docNo As String
   Dim Index As Long
   Dim count As Long
   count = 1
   
   docNo = mArray2(count, CONS2_COL_DOC_NO)
   While (count <= mArray2.ItemCount)
      
      If docNo <> mArray2(count, CONS2_COL_DOC_NO) Then
         mArray2(count, CONS2_COL_MAX_INSTAL_NO) = mArray2(count, CONS2_COL_INSTAL_NO)
         GoTo NEXT_LOOP
      End If
      
      'find max instal no
      maxInstalNo = 0
      For i = count To mArray2.ItemCount
         If docNo <> mArray2(i, CONS2_COL_DOC_NO) Then Exit For
         If maxInstalNo < val(mArray2(i, CONS2_COL_INSTAL_NO)) Then
            maxInstalNo = val(mArray2(i, CONS2_COL_INSTAL_NO))
         End If
      Next i
      
      'init max instal no
      For i = count To mArray2.ItemCount
         If docNo <> mArray2(i, CONS2_COL_DOC_NO) Then Exit For
         mArray2(i, CONS2_COL_MAX_INSTAL_NO) = maxInstalNo
         count = count + 1
      Next i
      count = count - 1
      
NEXT_LOOP:
      count = count + 1
      docNo = mArray2(count, CONS2_COL_DOC_NO)
   Wend

   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FindMaxInstalNO")
   Err.Raise gErrhandler.LastErrNo, "FindMaxInstalNO", gErrhandler.LastErrMsg
End Sub
Private Function LoadDataSendInstal(Optional isShowMsg As Boolean = True) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim cls As clsPipeData
Dim i As Long
LoadDataSendInstal = False

   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "INSTAL_MONTH", GetCboMonth(cboMonth3.Text)) Then GoTo BEFORE_EXIT
   If Not CallService(gSASc, "E2_LstSendInstalRent", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If isShowMsg Then
      Call SASDShow_Return_Get(gSASc, rcode, , " ส่งฝ่ายบัญชีแล้ว")
   Else
      If gSASc.SASDGetValue(rcode, "RET_CODE") <> "0" Then GoTo BEFORE_EXIT
   End If
   
'   If gSASc.SASDGetValue(rcode, "RET_CODE") <> "0" Then GoTo BEFORE_EXIT

   sData = gSASc.SASDGetValue(rcode, "ROW_COUNT")
   Rowcount = val(sData)
   
   Set cls = New clsPipeData
   If Not cls.init(gSASc, ColumnPipe, Rowcount, CONS3_COL_COUNT, rcode) Then GoTo BEFORE_EXIT
   mArray3.Clear
   Call cls.SetValue(CONS3_COL_INSTAL_ID, "INSTAL_ID")
   Call cls.SetValue(CONS3_COL_RENT_ID, "RENT_ID")
   Call cls.SetValue(CONS3_COL_RENTER_ID, "RENTER_ID")
   Call cls.SetValue(CONS3_COL_SEND_RENT_ID, "SEND_RENT_ID")
   Call cls.SetValue(CONS3_COL_SEND_DATE, "SEND_DATE")
   Call cls.SetValue(CONS3_COL_SEND_NO, "SEND_NO")
   Call cls.SetValue(CONS3_COL_RENTER_TYPE, "RENTER_TYPE")
   Call cls.SetValue(CONS3_COL_RENTER_NAME, "RENTER_NAME")
   Call cls.SetValue(CONS3_COL_DOC_NO, "DOC_NO")
   Call cls.SetValue(CONS3_COL_DOC_DATE, "DOC_DATE")
   Call cls.SetValue(CONS3_COL_BUDGET_EQUIP_TYPE, "BUDGET_EQUIP_TYPE")
   Call cls.SetValue(CONS3_COL_INSTAL_NO, "INSTAL_NO")
   Call cls.SetValue(CONS3_COL_INSTAL_RENT_DAYS, "INSTAL_RENT_DAYS")
   Call cls.SetValue(CONS3_COL_INSTAL_FROM_DATE, "INSTAL_FROM_DATE")
   Call cls.SetValue(CONS3_COL_INSTAL_TO_DATE, "INSTAL_TO_DATE")
   Call cls.SetValue(CONS3_COL_NET_INSTAL_RENT_AMT, "NET_INSTAL_RENT_AMT")
   Call cls.SetValue(CONS3_COL_OT_AMT, "OT_AMT")
   Call cls.SetValue(CONS3_COL_RENT_AMT, "RENT_AMT")
   Call cls.SetValue(CONS3_COL_DRIVE_AMT, "DRIVE_AMT")
   Call cls.SetValue(CONS3_COL_DISCOUNT_AMT, "DISCOUNT_AMT")
   Call cls.SetValue(CONS3_COL_VAT_FLAG, "VAT_FLAG")
   Call cls.SetValue(CONS3_COL_VAT_AMT, "VAT_AMT")
   Call cls.SetValue(CONS3_COL_FINE_AMT, "FINE_AMT")
   Call cls.SetValue(CONS3_COL_NET_RENT_AMT, "NET_RENT_AMT")
   Call cls.SetValue(CONS3_COL_ADJ_RENT_NO, "ADJ_RENT_NO")
   Call cls.SetValue(CONS3_COL_ADJ_RENT_ID, "ADJ_RENT_ID")
   Call cls.SetValue(CONS3_COL_SIGN_CREATE_NAME, "SIGN_CREATE_NAME")
   Call cls.SetValue(CONS3_COL_SIGN_CREATE_POS, "SIGN_CREATE_POS")
   Call cls.SetValue(CONS3_COL_SIGN_CREATE_DATE, "SIGN_CREATE_DATE")
   Call cls.SetValue(CONS3_COL_SIGN_VERIFY_NAME, "SIGN_VERIFY_NAME")
   Call cls.SetValue(CONS3_COL_SIGN_VERIFY_POS, "SIGN_VERIFY_POS")
   Call cls.SetValue(CONS3_COL_SIGN_VERIFY_DATE, "SIGN_VERIFY_DATE")
   Call cls.SetValue(CONS3_COL_CAL_INSTAL_RENT_ID, "CAL_INSTAL_RENT_ID")
   
   
   
   For i = 1 To Rowcount
      ReDim pData(0 To CONS3_COL_COUNT) As String
      pData(CONS3_COL_SEQ) = i
      pData(CONS3_COL_CHK) = NON_CHK
      pData(CONS3_COL_INSTAL_ID) = cls.GetValue(CONS3_COL_INSTAL_ID)
      pData(CONS3_COL_RENT_ID) = cls.GetValue(CONS3_COL_RENT_ID)
      pData(CONS3_COL_RENTER_ID) = cls.GetValue(CONS3_COL_RENTER_ID)
      pData(CONS3_COL_SEND_RENT_ID) = cls.GetValue(CONS3_COL_SEND_RENT_ID)
      pData(CONS3_COL_SEND_DATE) = ThaiDate(cls.GetValue(CONS3_COL_SEND_DATE))
      pData(CONS3_COL_SEND_NO) = cls.GetValue(CONS3_COL_SEND_NO)
      pData(CONS3_COL_RENTER_TYPE) = cls.GetValue(CONS3_COL_RENTER_TYPE)
      pData(CONS3_COL_RENTER_NAME) = cls.GetValue(CONS3_COL_RENTER_NAME)
      pData(CONS3_COL_DOC_NO) = cls.GetValue(CONS3_COL_DOC_NO)
      pData(CONS3_COL_DOC_DATE) = ThaiDate(cls.GetValue(CONS3_COL_DOC_DATE))
      pData(CONS3_COL_BUDGET_EQUIP_TYPE) = cls.GetValue(CONS3_COL_BUDGET_EQUIP_TYPE)
      pData(CONS3_COL_INSTAL_NO) = cls.GetValue(CONS3_COL_INSTAL_NO)
      pData(CONS3_COL_INSTAL_RENT_DAYS) = cls.GetValue(CONS3_COL_INSTAL_RENT_DAYS)
      pData(CONS3_COL_INSTAL_FROM_DATE) = ThaiDate(cls.GetValue(CONS3_COL_INSTAL_FROM_DATE))
      pData(CONS3_COL_INSTAL_TO_DATE) = ThaiDate(cls.GetValue(CONS3_COL_INSTAL_TO_DATE))
      pData(CONS3_COL_NET_INSTAL_RENT_AMT) = Format_Number(cls.GetValue(CONS3_COL_NET_INSTAL_RENT_AMT))
      pData(CONS3_COL_OT_AMT) = Format_Number(cls.GetValue(CONS3_COL_OT_AMT))
      pData(CONS3_COL_RENT_AMT) = Format_Number(cls.GetValue(CONS3_COL_RENT_AMT))
      pData(CONS3_COL_DRIVE_AMT) = Format_Number(cls.GetValue(CONS3_COL_DRIVE_AMT))
      pData(CONS3_COL_DISCOUNT_AMT) = Format_Number(cls.GetValue(CONS3_COL_DISCOUNT_AMT))
      pData(CONS3_COL_VAT_FLAG) = cls.GetValue(CONS3_COL_VAT_FLAG)
      pData(CONS3_COL_VAT_AMT) = Format_Number(cls.GetValue(CONS3_COL_VAT_AMT))
      pData(CONS3_COL_FINE_AMT) = Format_Number(cls.GetValue(CONS3_COL_FINE_AMT))
      pData(CONS3_COL_NET_RENT_AMT) = Format_Number(cls.GetValue(CONS3_COL_NET_RENT_AMT))
      pData(CONS3_COL_ADJ_RENT_NO) = cls.GetValue(CONS3_COL_ADJ_RENT_NO)
      pData(CONS3_COL_ADJ_RENT_ID) = cls.GetValue(CONS3_COL_ADJ_RENT_ID)
      pData(CONS3_COL_SIGN_CREATE_NAME) = cls.GetValue(CONS3_COL_SIGN_CREATE_NAME)
      pData(CONS3_COL_SIGN_CREATE_POS) = cls.GetValue(CONS3_COL_SIGN_CREATE_POS)
      pData(CONS3_COL_SIGN_CREATE_DATE) = ThaiDate(cls.GetValue(CONS3_COL_SIGN_CREATE_DATE))
      pData(CONS3_COL_SIGN_VERIFY_NAME) = cls.GetValue(CONS3_COL_SIGN_VERIFY_NAME)
      pData(CONS3_COL_SIGN_VERIFY_POS) = cls.GetValue(CONS3_COL_SIGN_VERIFY_POS)
      pData(CONS3_COL_SIGN_VERIFY_DATE) = ThaiDate(cls.GetValue(CONS3_COL_SIGN_VERIFY_DATE))
      pData(CONS3_COL_CAL_INSTAL_RENT_ID) = cls.GetValue(CONS3_COL_CAL_INSTAL_RENT_ID)
      If pData(CONS3_COL_VAT_FLAG) <> "Y" Then pData(CONS3_COL_VAT_AMT) = "-"
      mArray3.Add pData
   Next i
   mGridEX3.Rebind
LoadDataSendInstal = True
BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataSendInstal")
   Err.Raise gErrhandler.LastErrNo, "LoadDataSendInstal", gErrhandler.LastErrMsg
End Function
Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
ValidateData = False

   If mskOrg.Text = gConstOrgFormat Then
      Call GetResMsg(0, GetMsg(Missing_Data, Label1.Caption, "โปรดระบุ "), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      mskOrg.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Org(mskOrg, True, Label1.Caption) Then
      mLock.UnlockUI
      mskOrg.SetFocus
      GoTo BEFORE_EXIT
   End If
   
ValidateData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "VAlidateData")
   Err.Raise gErrhandler.LastErrNo, "VAlidateData", gErrhandler.LastErrMsg
End Function
Private Function LoadAllData(Optional isShowMsg As Boolean = True) As Boolean
On Error GoTo ErrHandle
   
   Call ClearAllData
   If Not ValidateData Then GoTo BEFORE_EXIT
   If txtOrg.Text = "" Then
      Dim orgCode As String
      Dim orgSubCode As String
      Dim orgName As String
      
      If Not GetOrg(orgCode, orgSubCode, mOrgId, orgName, mskOrg) Then
         mskOrg.SetFocus
         GoTo BEFORE_EXIT
      End If
      
      mskOrg.Text = Format_Org(orgCode & orgSubCode)
      txtOrg.Text = orgName
   End If
      
'   If Not LoadDataCurrInstall(False) And Not LoadDataCalInstall And Not LoadDataSendInstal Then
'      mLock.UnlockUI
'      iMode = initial
'   Else
'      iMode = Ready
'   End If

  If Not LoadDataCurrInstall(False) Then

   Else
      iMode = Ready
   End If
   
   If Not LoadDataCalInstall(False) Then

   Else
      iMode = Ready
   End If
   
   If Not LoadDataSendInstal(False) Then

   Else
      iMode = Ready
   End If
   If isShowMsg Then
      If mArray.ItemCount < 1 And mArray2.ItemCount < 1 And mArray3.ItemCount < 1 Then
          LoadDataCurrInstall (True)
          iMode = Initial
      End If
   End If
   
   Call SetButton(iMode)
   
BEFORE_EXIT:
   mLock.UnlockUI
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadAllData")
   Err.Raise gErrhandler.LastErrNo, "LoadAllData", gErrhandler.LastErrMsg
End Function
Private Function ClearAllData()
On Error GoTo ErrHandle
   
   If mArray.ItemCount < 1 And mArray2.ItemCount < 1 And mArray3.ItemCount < 1 Then
      iMode = Initial
      Call SetButton(iMode)
   End If
   If mArray.ItemCount >= 1 Then
      chk1.value = 0
      mArray.Clear
      mGridEX.Rebind
   End If
   If mArray2.ItemCount >= 1 Then
      chk2.value = 0
      mArray2.Clear
      mGridEX2.Rebind
   End If
   If mArray3.ItemCount >= 1 Then
      chk3.value = 0
      mArray3.Clear
      mGridEX3.Rebind
   End If
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearAllData")
   Err.Raise gErrhandler.LastErrNo, "ClearAllData", gErrhandler.LastErrMsg
End Function
Private Function AddVarGrid3(pSASD As Long, sCaption As String)
On Error GoTo ErrHandle
Dim i As Long

AddVarGrid3 = False

   Dim varIndex As Long
   varIndex = 0
   For i = 0 To mArray3.ItemCount - 1
      If mArray3(i + 1, CONS3_COL_CHK) = "1" Or mArray3(i + 1, CONS3_COL_CHK) = "-1" Then
         If Not SASDAddVar_Array(gSASc, pSASD, "CAL_INSTAL_RENT_ID", mArray3(i + 1, CONS3_COL_CAL_INSTAL_RENT_ID), varIndex) Then GoTo BEFORE_EXIT
         varIndex = varIndex + 1
      End If
   Next i
   
   If varIndex <= 0 Then
      
      Call GetResMsg(0, "กรุณาเลือกรายการที่ต้องการ" & sCaption, , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      grdData3.SetFocus
      grdData3.COL = 1
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "ROW_COUNT", varIndex) Then GoTo BEFORE_EXIT
   
AddVarGrid3 = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVarGrid3")
   Err.Raise gErrhandler.LastErrNo, "AddVarGrid3", gErrhandler.LastErrMsg
End Function
Private Function CancelSendInstal(Mode As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim sCaption As String
CancelSendInstal = False
   
   Dim frm As frmEMSS273_3
   Set frm = New frmEMSS273_3
   '1 = cancel
'2 = invoid
   If Mode = 1 Then
      sCaption = cmdCancelSend.Caption
   Else
      sCaption = cmdInvoid.Caption
   End If
   frm.Mode = Mode
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
   If Not AddVarGrid3(pSASD, sCaption) Then GoTo BEFORE_EXIT
   
   
   frm.SetPSASD = pSASD
   
   Load frm
   frm.show vbModal
   
   If frm.CancelClick Then GoTo BEFORE_EXIT
   
   
CancelSendInstal = True
BEFORE_EXIT:
   Unload frm
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "CalcelSendInstal")
   Err.Raise gErrhandler.LastErrNo, "CalcelSendInstal", gErrhandler.LastErrMsg
End Function

Private Function UpdCalInstal() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim selRow As Long
Dim i As Long

UpdCalInstal = False
   
   selRow = grdData2.row
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "CAL_INSTAL_RENT_ID", mArray2(selRow, CONS2_COL_CAL_INSTAL_RENT_ID)) Then GoTo BEFORE_EXIT
   
   Dim frm As frmEMSS274
   Set frm = New frmEMSS274
   
   
   
   frm.SASD = pSASD
   frm.InstalRentId = mArray2(selRow, CONS2_COL_CAL_INSTAL_RENT_ID)
   frm.RentId = mArray2(selRow, CONS2_COL_RENT_ID)
   frm.docNo = mArray2(selRow, CONS2_COL_DOC_NO)
   frm.docDate = mArray2(selRow, CONS2_COL_DOC_DATE)
   frm.InstalNo = mArray2(selRow, CONS2_COL_INSTAL_NO)
   frm.InstalToDate = mArray2(selRow, CONS2_COL_INSTAL_TO_DATE)
   frm.InstalFromDate = mArray2(selRow, CONS2_COL_INSTAL_FROM_DATE)
   frm.DisCountPercent = mArray2(selRow, CONS2_COL_DISCOUNT_PERCENT)
   frm.DisCountAmt = mArray2(selRow, CONS2_COL_DISCOUNT_AMT)
      
   Load frm
   frm.show vbModal
   
   If Not frm.SAve Then GoTo BEFORE_EXIT

UpdCalInstal = True
BEFORE_EXIT:
   Unload frm
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "UpdCalInstal")
   Err.Raise gErrhandler.LastErrNo, "UpdCalInstal", gErrhandler.LastErrMsg
End Function

Private Function SendInstalRent() As Boolean
On Error GoTo ErrHandle
   Dim frm As frmEMSS273_2
   Dim data() As String
   Dim haveChk As Boolean
   SendInstalRent = False
  
  If Not ValidateDataGridCal(data) Then GoTo BEFORE_EXIT
  
   Set frm = New frmEMSS273_2
   frm.CAL_INSTAL_RENT_ID = data
   frm.ORG_CODE_FROM = Format_Org(mskOrg.Text, False)
   frm.ORG_CODE_TO = Format_Org(mskOrg.Text, False)
   Load frm
   If Not frm.LoadComplete Then GoTo BEFORE_EXIT
   frm.show vbModal
   
   If frm.CancelClick Then GoTo BEFORE_EXIT
   
   SendInstalRent = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SendInstalRent")
   Err.Raise gErrhandler.LastErrNo, "SendInstalRent", gErrhandler.LastErrMsg
End Function
Private Function ValidateDataGridCal(data() As String) As Boolean
On Error GoTo ErrHandle
Dim haveChk As Boolean
Dim count As Long
Dim renter As String
ValidateDataGridCal = False
 haveChk = False
   Dim i As Long
   count = 0
   For i = 1 To mArray2.ItemCount
      
      If renter <> "" And renter <> mArray2(i, CONS2_COL_RENTER_ID) And val(mArray2(i, CONS2_COL_CHK)) <> 0 Then
         Call GetResMsg(0, "รายการที่เลือกไม่ถูกต้อง สามารถเลือกได้ครั้งละผู้เช่าเท่านั้น", , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         grdData2.SetFocus
         grdData2.COL = 1
         GoTo BEFORE_EXIT
      End If
      
      If val(mArray2(i, CONS2_COL_CHK)) <> 0 Then renter = mArray2(i, CONS2_COL_RENTER_ID)
         
      If val(mArray2(i, CONS2_COL_CHK)) <> 0 Then
         ReDim Preserve data(count) As String
         data(count) = mArray2(i, CONS2_COL_CAL_INSTAL_RENT_ID)
         haveChk = True
         count = count + 1
      End If
      
   Next i
   If Not haveChk Then
      Call GetResMsg(0, "กรุณาเลือกรายการที่ต้องการส่งฝ่ายบัญชี", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      grdData2.SetFocus
      grdData2.COL = 1
      GoTo BEFORE_EXIT
   End If
   
   
  ValidateDataGridCal = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateDataGridCal")
   Err.Raise gErrhandler.LastErrNo, "ValidateDataGridCal", gErrhandler.LastErrMsg
End Function
Private Function ValidateDataGridCal2(data() As String) As Boolean
On Error GoTo ErrHandle
Dim haveChk As Boolean
Dim count As Long
Dim renter As String
ValidateDataGridCal2 = False
 haveChk = False
   Dim i As Long
   count = 0
   For i = 1 To mArray2.ItemCount
      
      If renter <> "" And renter <> mArray2(i, CONS2_COL_RENTER_ID) And val(mArray2(i, CONS2_COL_CHK)) <> 0 Then
         Call GetResMsg(0, "รายการที่เลือกไม่ถูกต้อง สามารถเลือกได้ครั้งละผู้เช่าเท่านั้น", , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         grdData2.SetFocus
         grdData2.COL = 1
         GoTo BEFORE_EXIT
      End If
      
      If val(mArray2(i, CONS2_COL_CHK)) <> 0 Then renter = mArray2(i, CONS2_COL_RENTER_ID)
         
      If val(mArray2(i, CONS2_COL_CHK)) <> 0 Then
         ReDim Preserve data(count) As String
         data(count) = mArray2(i, CONS2_COL_CAL_INSTAL_RENT_ID)
         haveChk = True
         count = count + 1
      End If
      
   Next i
   If Not haveChk Then
      Call GetResMsg(0, "กรุณาเลือกรายการที่ต้องการยกเลิกการคำนวณค่าเช่า", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      grdData2.SetFocus
      grdData2.COL = 1
      GoTo BEFORE_EXIT
   End If
   
   
  ValidateDataGridCal2 = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateDataGridCal2")
   Err.Raise gErrhandler.LastErrNo, "ValidateDataGridCal2", gErrhandler.LastErrMsg
End Function
Private Function CancelCalRent(data() As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
 
Dim varIndex As Long
Dim i As Long
   CancelCalRent = False
   pSASD = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   varIndex = 0
   For i = 0 To mArray2.ItemCount - 1
      If mArray2(i + 1, CONS2_COL_CHK) = "1" Or mArray2(i + 1, CONS2_COL_CHK) = "-1" Then
         If Not SASDAddVar_Array(gSASc, pSASD, "ORG_ID", gUser.ORG_ID, varIndex) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "INSTAL_ID", mArray2(i + 1, CONS2_COL_INSTAL_ID), varIndex) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "USER_NAME", gUserName, varIndex) Then GoTo BEFORE_EXIT
         varIndex = varIndex + 1
      End If
   Next i
   
   If Not SASDAddVar(gSASc, pSASD, "ROW_COUNT", varIndex) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSASc, "E2_CancelCalInstalRent", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Update(gSASc, rcode) Then GoTo BEFORE_EXIT


   CancelCalRent = True
BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "CancelCalRent")
   Err.Raise gErrhandler.LastErrNo, "CancelCalRent", gErrhandler.LastErrMsg
End Function

Private Function CalRent(Optional CONFIRM_NO_EC1 As String = "N") As Boolean
On Error GoTo ErrHandle
CalRent = False
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim haveChk As Boolean
Dim varIndex As Long
Dim retCode As String
Dim msgTh As String

Dim i As Long

   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, pSASD, "CONFIRM_NO_EC1", CONFIRM_NO_EC1) Then GoTo BEFORE_EXIT

   haveChk = False
   If mArray.ItemCount < 1 Then
      Call GetResMsg(0, GetMsg(Missing_Data, "เลขที่สัญญาเช่า", "โปรดระบุ "), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      grdData.SetFocus
      GoTo BEFORE_EXIT
   End If
   varIndex = 0
   For i = 0 To mArray.ItemCount - 1
      If mArray(i + 1, CONS1_COL_CHK) = "1" Or mArray(i + 1, CONS1_COL_CHK) = "-1" Then
         If Not SASDAddVar_Array(gSASc, pSASD, "INSTAL_ID", mArray(i + 1, CONS1_COL_INSTAL_ID), varIndex) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "ADJ_RENT_NO", mArray(i + 1, CONS1_COL_ADJ_RENT_NO), varIndex) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "ADJ_RENT_ID", mArray(i + 1, CONS1_COL_ADJ_RENT_ID), varIndex) Then GoTo BEFORE_EXIT
         varIndex = varIndex + 1
      End If
   Next i
   If varIndex <= 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, "เลขที่สัญญาเช่า", "โปรดระบุ "), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      grdData.SetFocus
      grdData.COL = 1
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "ROW_COUNT", varIndex) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSASc, "E2_CalInstalRent", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   retCode = gSASc.SASDGetValue(rcode, "RET_CODE")
   msgTh = gSASc.SASDGetValue(rcode, RET_MSG_TH)
   sData = gSASc.SASDGetValue(rcode, "CONFIRM_NO_EC1")
   
   If retCode = RET_ERROR_CUSTOM And msgTh <> "" And sData = "Y" Then
         Call MsgBox(msgTh, vbExclamation, "ไม่สามารถคำนวณค่าเช่าได้")
'         If MsgBox(msgTh, vbExclamation, MSG_TITLE_EXCLAMATION) = vbYes Then
'         Call CallSASDFree(gSASc, pSASD, rcode)
'         If Not CalRent("Y") Then GoTo BEFORE_EXIT
         CalRent = True
         GoTo BEFORE_EXIT
'      End If
   Else
      'Check data
      If Not SASDShow_Return_Update(gSASc, rcode) Then GoTo BEFORE_EXIT
   End If
CalRent = True
BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "CalRent")
   Err.Raise gErrhandler.LastErrNo, "CalRent", gErrhandler.LastErrMsg
End Function

Private Sub InitCboOrderBy()
On Error GoTo ErrHandle
   cboOrderBy.Clear
   
         cboOrderBy.AddItem ORDER_BY_1
         cboOrderBy.AddItem ORDER_BY_2
         cboOrderBy.AddItem ORDER_BY_3
         cboOrderBy.listindex = 0

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitCboOrderBy")
   Err.Raise gErrhandler.LastErrNo, "InitCboOrderBy", gErrhandler.LastErrMsg
End Sub


Private Sub InitCboMonth()
On Error GoTo ErrHandle
   Dim i As Integer
   cboMonth1.Clear
   cboMonth2.Clear
   cboMonth3.Clear
   
   monthName(0) = OCTOBER
   monthName(1) = NOVEMBER
   monthName(2) = DECEMBER
   monthName(3) = JANUARY
   monthName(4) = FEBRUARY
   monthName(5) = MARCH
   monthName(6) = APRIL
   monthName(7) = MAY
   monthName(8) = JUNE
   monthName(9) = JULY
   monthName(10) = AUGUST
   monthName(11) = SEPTEMBER

   cboMonth1.AddItem "ทุกเดือน"
   cboMonth2.AddItem "ทุกเดือน"
   cboMonth3.AddItem "ทุกเดือน"

   For i = 0 To 11
      cboMonth1.AddItem monthName(i)
      cboMonth2.AddItem monthName(i)
      cboMonth3.AddItem monthName(i)
   Next
         cboMonth1.listindex = 0
         cboMonth2.listindex = 0
         cboMonth3.listindex = 0

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitCboMonth")
   Err.Raise gErrhandler.LastErrNo, "InitCboMonth", gErrhandler.LastErrMsg
End Sub

Private Function GetCboMonth(month As String) As String

   If month = OCTOBER Then
      GetCboMonth = "10"
   ElseIf month = NOVEMBER Then
      GetCboMonth = "11"
   ElseIf month = DECEMBER Then
      GetCboMonth = "12"
   ElseIf month = JANUARY Then
      GetCboMonth = "01"
   ElseIf month = FEBRUARY Then
      GetCboMonth = "02"
   ElseIf month = MARCH Then
      GetCboMonth = "03"
   ElseIf month = APRIL Then
      GetCboMonth = "04"
   ElseIf month = MAY Then
      GetCboMonth = "05"
   ElseIf month = JUNE Then
      GetCboMonth = "06"
   ElseIf month = JULY Then
      GetCboMonth = "07"
   ElseIf month = AUGUST Then
      GetCboMonth = "08"
   ElseIf month = SEPTEMBER Then
      GetCboMonth = "09"
   Else: GetCboMonth = ""
   End If
    
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetCboMonth")
   Err.Raise gErrhandler.LastErrNo, "GetCboMonth", gErrhandler.LastErrMsg
End Function

Private Function ChkCurrInstalRent() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim orgCode As String
Dim sMsg As String

ChkCurrInstalRent = False

   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   orgCode = Format_Org(mskOrg.Text, False)
   'input Data
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_FULLCODE", orgCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "INSTAL_MONTH", GetCboMonth(cboMonth2.Text)) Then GoTo BEFORE_EXIT
   If Not CallService(gSASc, "E2_ChkCurrInstalRent", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
   If gSASc.SASDGetValue(rcode, "RET_CODE") <> "0" Then GoTo BEFORE_EXIT
   sData = gSASc.SASDGetValue(rcode, "ROW_COUNT")
   Rowcount = val(sData)
   
   If Rowcount > 0 Then
      sMsg = "ยังมีงวดสัญญาเช่าที่ถึงกำหนดยังไม่ได้คำนวณค่าเช่า"
      If GetCboMonth(cboMonth2.Text) <> "" Then
         sMsg = "ยังมีงวดสัญญาเช่าของเดือน " & cboMonth2.Text & " ที่ถึงกำหนดยังไม่ได้คำนวณค่าเช่า"
      End If
      If MsgBox(sMsg & " ต้องการยืนยันการส่งฝ่ายบัญชีหรือไม่", vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) <> vbYes Then
         GoTo BEFORE_EXIT
      End If
   End If

ChkCurrInstalRent = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChkCurrInstalRent")
   Err.Raise gErrhandler.LastErrNo, "ChkCurrInstalRent", gErrhandler.LastErrMsg
End Function
