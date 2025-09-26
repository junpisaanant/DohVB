VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmACCS207 
   BackColor       =   &H80000014&
   BorderStyle     =   0  'None
   Caption         =   "ข้อมูลรายงานค่าเช่าเครื่องจักรกล"
   ClientHeight    =   7425
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11985
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Picture         =   "frmACCS207.frx":0000
   ScaleHeight     =   7425
   ScaleWidth      =   11985
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdProcess 
      Caption         =   "ประมวลผลใบแจ้งหนี้ค่าเช่า (EF15)"
      Height          =   375
      Left            =   0
      TabIndex        =   0
      Top             =   6720
      Width           =   2640
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9240
      TabIndex        =   22
      Top             =   6720
      Width           =   1185
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10530
      TabIndex        =   2
      Top             =   6720
      Width           =   1185
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10530
      TabIndex        =   23
      Top             =   6720
      Width           =   1185
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6675
      Index           =   0
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Width           =   11715
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Left            =   4590
         TabIndex        =   31
         TabStop         =   0   'False
         Top             =   180
         Width           =   4065
         _ExtentX        =   7170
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
      Begin VB.CommandButton cmdOrg 
         Caption         =   "..."
         Enabled         =   0   'False
         Height          =   320
         Left            =   4200
         TabIndex        =   30
         Top             =   185
         Width           =   375
      End
      Begin VB.CommandButton cmdShowData 
         Caption         =   "แสดงข้อมูล"
         Height          =   315
         Left            =   10230
         TabIndex        =   27
         Top             =   180
         Width           =   1290
      End
      Begin VB.Frame fraTab 
         BackColor       =   &H00C0C0FF&
         Height          =   2595
         Index           =   1
         Left            =   120
         TabIndex        =   8
         Top             =   3630
         Width           =   11400
         Begin EMS.SmartTextBox txtRecPos 
            Height          =   315
            Left            =   1530
            TabIndex        =   9
            Top             =   660
            Width           =   3390
            _ExtentX        =   5980
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
            MaxValue        =   0
            MaxLength       =   100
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
         Begin EMS.SmartTextBox txtExaminerPos 
            Height          =   315
            Left            =   1530
            TabIndex        =   10
            Top             =   1380
            Width           =   3390
            _ExtentX        =   5980
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
            MaxValue        =   0
            MaxLength       =   100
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
         Begin EMS.SmartTextBox txtSignatoryPos3 
            Height          =   315
            Left            =   7560
            TabIndex        =   11
            Top             =   1380
            Width           =   3510
            _ExtentX        =   6191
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
         Begin EMS.SmartTextBox txtSignatoryPos1 
            Height          =   315
            Left            =   7560
            TabIndex        =   12
            Top             =   660
            Width           =   3510
            _ExtentX        =   6191
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
            MaxValue        =   0
            MaxLength       =   100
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
         Begin EMS.SmartTextBox txtSignatoryPos2 
            Height          =   315
            Left            =   7560
            TabIndex        =   13
            Top             =   1020
            Width           =   3510
            _ExtentX        =   6191
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
            MaxValue        =   0
            MaxLength       =   100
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
         Begin EMS.ComboSelect cboExaminerName 
            Height          =   315
            Left            =   1530
            TabIndex        =   24
            Top             =   1020
            Width           =   3390
            _ExtentX        =   5980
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
            RoleName        =   "ผู้ตรวจสอบ"
         End
         Begin EMS.ComboSelect cboRecName 
            Height          =   315
            Left            =   1530
            TabIndex        =   25
            Top             =   300
            Width           =   3390
            _ExtentX        =   5980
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
            RoleName        =   "ผู้บันทึก"
         End
         Begin EMS.ComboSelect cboSignatoryName 
            Height          =   315
            Left            =   7560
            TabIndex        =   26
            Top             =   300
            Width           =   3510
            _ExtentX        =   6191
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
            RoleName        =   "ผู้ลงนาม"
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            BackColor       =   &H80000013&
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อผู้บันทึก"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   735
            TabIndex        =   21
            Top             =   300
            Width           =   735
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            BackColor       =   &H80000013&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่งผู้บันทึก"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   330
            TabIndex        =   20
            Top             =   660
            Width           =   1140
         End
         Begin VB.Label lblAuditPosition 
            AutoSize        =   -1  'True
            BackColor       =   &H80000013&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่งผู้ตรวจสอบ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   105
            TabIndex        =   19
            Top             =   1380
            Width           =   1365
         End
         Begin VB.Label lblAuditUser 
            AutoSize        =   -1  'True
            BackColor       =   &H80000013&
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อผู้ตรวจสอบ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   510
            TabIndex        =   18
            Top             =   1020
            Width           =   960
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            BackColor       =   &H80000013&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่งบรรทัด 3"
            Height          =   195
            Left            =   6285
            TabIndex        =   17
            Top             =   1380
            Width           =   1230
         End
         Begin VB.Label lblSaveUser 
            AutoSize        =   -1  'True
            BackColor       =   &H80000013&
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อผู้ลงนาม"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   6750
            TabIndex        =   16
            Top             =   300
            Width           =   765
         End
         Begin VB.Label lblSavePosition1 
            AutoSize        =   -1  'True
            BackColor       =   &H80000013&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่งบรรทัด 1"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   6300
            TabIndex        =   15
            Top             =   660
            Width           =   1215
         End
         Begin VB.Label lblSavePosition2 
            AutoSize        =   -1  'True
            BackColor       =   &H80000013&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่งบรรทัด 2"
            Height          =   195
            Left            =   6285
            TabIndex        =   14
            Top             =   1020
            Width           =   1230
         End
      End
      Begin VB.CheckBox ChkAll 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลือกทั้งหมด"
         Height          =   240
         Left            =   135
         TabIndex        =   6
         Top             =   225
         Width           =   1185
      End
      Begin EMS_Control.SmartTab SmartTab1 
         Height          =   375
         Left            =   120
         TabIndex        =   7
         Top             =   3450
         Width           =   8625
         _ExtentX        =   15214
         _ExtentY        =   661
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
      Begin GridEX20.GridEX grdData_SendRent 
         Height          =   2835
         Left            =   150
         TabIndex        =   5
         Top             =   555
         Width           =   11400
         _ExtentX        =   20108
         _ExtentY        =   5001
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         PreviewRowLines =   3
         TabKeyBehavior  =   1
         HeaderStyle     =   2
         MethodHoldFields=   -1  'True
         AllowEdit       =   0   'False
         BorderStyle     =   3
         GroupByBoxVisible=   0   'False
         ItemCount       =   1
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmACCS207.frx":0342
         FormatStyle(2)  =   "frmACCS207.frx":0422
         FormatStyle(3)  =   "frmACCS207.frx":057E
         FormatStyle(4)  =   "frmACCS207.frx":062E
         FormatStyle(5)  =   "frmACCS207.frx":06E2
         FormatStyle(6)  =   "frmACCS207.frx":07BA
         FormatStyle(7)  =   "frmACCS207.frx":0872
         ImageCount      =   0
         PrinterProperties=   "frmACCS207.frx":0892
      End
      Begin VB.Frame fraTab 
         BackColor       =   &H00FFFFC0&
         Height          =   2745
         Index           =   0
         Left            =   105
         TabIndex        =   3
         Top             =   3840
         Width           =   11400
         Begin GridEX20.GridEX grdData_Process 
            Height          =   2460
            Left            =   210
            TabIndex        =   4
            Top             =   210
            Width           =   10980
            _ExtentX        =   19368
            _ExtentY        =   4339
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
            FormatStyle(1)  =   "frmACCS207.frx":0A6A
            FormatStyle(2)  =   "frmACCS207.frx":0B4A
            FormatStyle(3)  =   "frmACCS207.frx":0CA6
            FormatStyle(4)  =   "frmACCS207.frx":0D56
            FormatStyle(5)  =   "frmACCS207.frx":0E0A
            FormatStyle(6)  =   "frmACCS207.frx":0EE2
            FormatStyle(7)  =   "frmACCS207.frx":0F9A
            ImageCount      =   0
            PrinterProperties=   "frmACCS207.frx":0FBA
         End
      End
      Begin MSMask.MaskEdBox mskOrg 
         Height          =   315
         Left            =   3480
         TabIndex        =   28
         Top             =   185
         Width           =   705
         _ExtentX        =   1244
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ศูนย์ฯ ผู้ให้เช่า"
         Height          =   195
         Left            =   2040
         TabIndex        =   29
         Top             =   225
         Width           =   1335
      End
   End
End
Attribute VB_Name = "frmACCS207"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME As String = "frmACCS207"
Private Const SCREEN_ID  As String = "ACCS207"
Private Const TITLE_NAME  As String = "ประมวลผลใบแจ้งหนี้ค่าเช่า (EF15)"

' Grid Format ----------------
Private Const SR_FLAG_M  As String = "1" ' SUM = 0
Private Const SR_FLAG_G  As String = "2" ' SAME GROUP
Private Const SR_FLAG_C  As String = "3" ' (SUM = 0) + (SAME GROUP)
Private Const SR_SUM_GROUP  As String = "5" 'Record ผลรวม

Private Const SENDRENT_FMT_FORE_COLOR As Long = &HFF
Private Const SENDRENT_FMT_BACK_COLOR As Long = &HC0E0FF

' IF WILL HAVE MORE CONDITION POINT INCREASE BY 2^x
Private Const SR_FLAG_M_PNT As Integer = 1
Private Const SR_FLAG_G_PNT  As Integer = 2
' ----------------------------

Private mLock As ClsLockUI
Private mCGridEx_SendRent As CGridEX
Private mCGridEx_process  As CGridEX
Private mCArray_sendRent  As CgrdArray
Private mCArray_process  As CgrdArray
Private iMode As Enum_ScrMode
Private bLoadCOmplete  As Boolean
Private bSave  As Boolean
Private insInvId As String

Private Enum COL_PROCESS
   P_RENT_MONTH_NAME
   INVOICE_DATE
   RENTER_NAME
   RENT_W_AMT
   RENT_V_AMT
   RENT_C_AMT
   RENT_O_AMT
   RENT_S_AMT
   FINE_AMT
   VAT_AMT
   TOT_AMT
   RENT_ORG_ID
   ORG_TASK
   SEND_RENT_ID
   SEND_DATE
   renter_id
   VAT_PERCENT
   BUDGET_YEAR
   RENT_MONTH
   RENT_YEAR
   count
End Enum

Private Enum COL_SENDRENT
   CHK = 0
   SEND_DATE
   RENT_MONTH_NAME
   RENT_DOC_NO
   BUDGET_YEAR
   renter_code
   RENTER_FULLNAME
   RENT_W_AMT
   RENT_M_AMT
   RENT_V_AMT
   RENT_C_AMT
   RENT_O_AMT
   RENT_S_AMT
   FINE_AMT
   RENT_VAT_AMT
   TOT_RENT_AMT
   SEND_RENT_ID
   FMT_CON
   ORDER_NO
   RENT_ORG_NAME
   ORG_TASK
   VAT_PERCENT
   CAL_INSTAL_RENT_ID
   TOTAL_AMT
   RENT_ORG_ID
   C_COUNT
End Enum

Private m_OPTION_STATUS As Boolean
Private bFromS251 As Boolean
Private bFromM201 As Boolean
Private bRentOrgId As String
Private bRentOrgCode As String
Private bRentOrgName As String
Private cRenter  As clsRenter

Public Property Let pFrom201(val As Boolean)
   bFromM201 = val
End Property

Public Property Let pFrom251(val As Boolean)
   bFromS251 = val
End Property

Public Property Let pRentOrgId(val As String)
   bRentOrgId = val
End Property

Public Property Let pRentOrgCode(val As String)
   bRentOrgCode = val
End Property

Public Property Let pRentOrgName(val As String)
   bRentOrgName = val
End Property

Public Property Get LOAD_COPLETE() As Boolean
   LOAD_COPLETE = bLoadCOmplete
End Property

Public Property Let gOPTION_STATUS(pData As Boolean)
   m_OPTION_STATUS = pData
End Property

'================================= Sub Program =================================

Private Sub DoExit()
   On Error GoTo ErrHandle
      
   Dim frm206 As frmACCS206
   Set frm206 = New frmACCS206
   frm206.pFrom201 = bFromM201
   frm206.pFrom251 = bFromS251
   If bSave Then
      frm206.pDOC_DATE_FR = gCurrentDate
      frm206.pDOC_DATE_TO = gCurrentDate
      frm206.pINV_ID = insInvId
   End If
   Load frm206
   Call Openform_Child(frm206)
   
   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub SetGridForEdit()
   mCGridEx_SendRent.Prompt_Clear
   mCGridEx_SendRent.Prompt_Add (COL_SENDRENT.CHK + 1)
End Sub

Private Sub initGrid(Optional bHaveVat As Boolean = True)
   On Error GoTo ErrHandle
   Dim ColCount_1    As Long, ColCount_2 As Long
   Dim GXColumns_1() As GXColumn, GXColumns_2() As GXColumn
   Dim m_TotalWidth  As Long

   Dim grdFmtCons As JSFmtConditions
   Dim fmtCon As JSFmtConditions
   
   Call Grid_Init_Default(grdData_SendRent, False, True, True)
   Call Grid_Init_Default(grdData_Process, False, True, True)

   Call AddGridColumn(GXColumns_1, ColCount_1, jgexCheckBox, jgexEditCheckBox, "", 1, jgexAlignCenter)
   Call AddGridColumn(GXColumns_1, ColCount_1, jgexText, jgexEditNone, "วันที่ส่งค่าเช่าให้งานบัญชี", 5, jgexAlignCenter)
   Call AddGridColumn(GXColumns_1, ColCount_1, jgexText, jgexEditNone, "ค่าเช่าของเดือน / ปี", 3, jgexAlignLeft)
   Call AddGridColumn(GXColumns_1, ColCount_1, jgexText, jgexEditNone, "อ้างอิงสัญญาเช่าเลขที่", 4, jgexAlignLeft)
   Call AddGridColumn(GXColumns_1, ColCount_1, jgexText, jgexEditNone, "ค่าเช่าของปีงบประมาณ", 4, jgexAlignCenter)
   Call AddGridColumn(GXColumns_1, ColCount_1, jgexText, jgexEditNone, "รหัสผู้เช่า", 2, jgexAlignCenter)
   Call AddGridColumn(GXColumns_1, ColCount_1, jgexText, jgexEditNone, "ผู้เช่า", 4, jgexAlignLeft)
   Call AddGridColumn(GXColumns_1, ColCount_1, jgexText, jgexEditNone, "ค่าเช่ารหัส W", 3, jgexAlignRight)
   Call AddGridColumn(GXColumns_1, ColCount_1, jgexText, jgexEditNone, "ค่าเช่ารหัส M", 3, jgexAlignRight)
   Call AddGridColumn(GXColumns_1, ColCount_1, jgexText, jgexEditNone, "ค่าเช่ารหัส V", 3, jgexAlignRight)
   Call AddGridColumn(GXColumns_1, ColCount_1, jgexText, jgexEditNone, "ค่าเช่ารหัส C", 3, jgexAlignRight)
   Call AddGridColumn(GXColumns_1, ColCount_1, jgexText, jgexEditNone, "ค่าเช่ารหัส O", 3, jgexAlignRight)
   Call AddGridColumn(GXColumns_1, ColCount_1, jgexText, jgexEditNone, "ค่าเช่ารหัส S", 3, jgexAlignRight)
   Call AddGridColumn(GXColumns_1, ColCount_1, jgexText, jgexEditNone, "ค่าปรับ", 3, jgexAlignRight, , , False)
   Call AddGridColumn(GXColumns_1, ColCount_1, jgexText, jgexEditNone, "Vat (บาท)", 3, jgexAlignRight, , , bHaveVat)
   Call AddGridColumn(GXColumns_1, ColCount_1, jgexText, jgexEditNone, "รวม", 3, jgexAlignRight)
   
   ' --- ---- DEBUG ---- ---
   Call AddGridColumn(GXColumns_1, ColCount_1, jgexText, jgexEditNone, "SEND_RENT_ID", 3, jgexAlignRight, , , False)
   ' --- --------------- ---
   
   ' --- Format Condition ---
   Call AddGridColumn(GXColumns_1, ColCount_1, jgexText, jgexEditNone, "FMT_CON", 3, jgexAlignCenter, , , False)
   Call AddGridColumn(GXColumns_1, ColCount_1, jgexText, jgexEditNone, "ORDER_NO", 0, jgexAlignCenter, , , False)
   ' ------------------------
   
   Call AddGridColumn(GXColumns_2, ColCount_2, jgexText, jgexEditNone, "ค่าเช่าของเดือน / ปี", 3, jgexAlignLeft)
   Call AddGridColumn(GXColumns_2, ColCount_2, jgexText, jgexEditNone, "วันที่แจ้งหนี้", 3, jgexAlignCenter)
   Call AddGridColumn(GXColumns_2, ColCount_2, jgexText, jgexEditNone, "ผู้เช่า", 4, jgexAlignLeft)
   Call AddGridColumn(GXColumns_2, ColCount_2, jgexText, jgexEditNone, "แจ้งหนี้รหัส W", 3, jgexAlignRight)
   Call AddGridColumn(GXColumns_2, ColCount_2, jgexText, jgexEditNone, "แจ้งหนี้รหัส V", 3, jgexAlignRight)
   Call AddGridColumn(GXColumns_2, ColCount_2, jgexText, jgexEditNone, "แจ้งหนี้รหัส C", 3, jgexAlignRight)
   Call AddGridColumn(GXColumns_2, ColCount_2, jgexText, jgexEditNone, "แจ้งหนี้รหัส O", 3, jgexAlignRight)
   Call AddGridColumn(GXColumns_2, ColCount_2, jgexText, jgexEditNone, "แจ้งหนี้รหัส S", 3, jgexAlignRight)
   Call AddGridColumn(GXColumns_2, ColCount_2, jgexText, jgexEditNone, "แจ้งหนี้ค่าปรับ", 3, jgexAlignRight, , , False)
   Call AddGridColumn(GXColumns_2, ColCount_2, jgexText, jgexEditNone, "Vat (บาท)", 3, jgexAlignRight, , , bHaveVat)
   Call AddGridColumn(GXColumns_2, ColCount_2, jgexText, jgexEditNone, "รวมแจ้งหนี้", 3, jgexAlignRight)

   m_TotalWidth = 27
   Call CrateGrid(grdData_SendRent, GXColumns_1, m_TotalWidth, 300)
   Call CrateGrid(grdData_Process, GXColumns_2, m_TotalWidth, 300)
   
   grdData_SendRent.Columns(1).Width = 600
   grdData_SendRent.Columns(2).Width = 1810
   grdData_SendRent.Columns(3).Width = 1590
   grdData_SendRent.Columns(4).Width = 1725
   grdData_SendRent.Columns(5).Width = 1725
   grdData_SendRent.Columns(6).Width = 1095
   grdData_SendRent.Columns(7).Width = 3300
   grdData_SendRent.Columns(8).Width = 1725
   grdData_SendRent.Columns(9).Width = 1725
   grdData_SendRent.Columns(10).Width = 1725
   grdData_SendRent.Columns(11).Width = 1725
   grdData_SendRent.Columns(12).Width = 1725
   grdData_SendRent.Columns(13).Width = 1725
   grdData_SendRent.Columns(14).Width = 1725
   grdData_SendRent.Columns(15).Width = 1725

   grdData_Process.Columns(1).Width = 1735
   grdData_Process.Columns(2).Width = 1425
   grdData_Process.Columns(3).Width = 3700
   grdData_Process.Columns(4).Width = 1735
   grdData_Process.Columns(5).Width = 1735
   grdData_Process.Columns(6).Width = 1735
   grdData_Process.Columns(7).Width = 1735
   grdData_Process.Columns(8).Width = 1735
   grdData_Process.Columns(9).Width = 1735
   grdData_Process.Columns(10).Width = 1735
   grdData_Process.Columns(11).Width = 1735

   Call mCArray_sendRent.Init(COL_SENDRENT.C_COUNT)
   Call mCArray_process.Init(COL_PROCESS.count)

   Call mCGridEx_SendRent.InitObject(grdData_SendRent, mCArray_sendRent, , False)
   Call mCGridEx_process.InitObject(grdData_Process, mCArray_process, , False)

   grdData_SendRent.AllowEdit = True
   grdData_Process.AllowEdit = False
   
   mCGridEx_SendRent.AutoSortColumn = False
   mCGridEx_process.AutoSortColumn = False
   
   mCGridEx_SendRent.AutoSortColumn = False
   mCGridEx_process.NotColumnResize = True
   
   mCGridEx_SendRent.AutoSortColumn = False
   mCGridEx_process.NotColumnResize = True

   ' GrdData Format Condition ------------------------------------------------------------------
   Set grdFmtCons = grdData_SendRent.FmtConditions
   With grdFmtCons
''      With .Add(COL_SENDRENT.FMT_CON + 1, jgexEqual, SR_FLAG_M).FormatStyle
''         '.ForeColor = SENDRENT_FMT_FORE_COLOR
''      End With
''      With .Add(COL_SENDRENT.FMT_CON + 1, jgexEqual, SR_FLAG_G).FormatStyle
''         '.BackColor = SENDRENT_FMT_BACK_COLOR
''      End With
''      With .Add(COL_SENDRENT.FMT_CON + 1, jgexEqual, SR_FLAG_C).FormatStyle
''         .BackColor = SENDRENT_FMT_BACK_COLOR
''         .ForeColor = SENDRENT_FMT_FORE_COLOR
''      End With
       With .Add(COL_SENDRENT.ORDER_NO + 1, jgexEqual, SR_SUM_GROUP).FormatStyle
         .BackColor = SENDRENT_FMT_BACK_COLOR
         .ForeColor = SENDRENT_FMT_FORE_COLOR
         .FontBold = True
         .TextAlignment = jgexAlignRight
      End With
   End With
   
   Set fmtCon = grdData_Process.FmtConditions
   With fmtCon
       With .Add(COL_PROCESS.RENTER_NAME + 1, jgexEqual, "รวมแจ้งหนี้ทั้งสิ้น").FormatStyle
         .BackColor = &HC0FFFF
         .ForeColor = &HFF0000
         .FontBold = True
         .TextAlignment = jgexAlignRight
      End With
   End With
      
   Call SetGridForEdit
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function A2_ProcessInvoice() As Boolean
   On Error GoTo ErrHandle
   Dim pSASD  As Long
   Dim rcode As Long
   Dim i As Long
   Dim RowCount As Long
   Dim cls As clsPipeData
   Dim pData()  As String

   pSASD = gSaSc.SASDAlloc
   
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A2_ProcessInvoice", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode, , , False) Then GoTo BEFORE_EXIT
   RowCount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))
   mCArray_process.Clear
   Set cls = New clsPipeData
   Call cls.Init(gSaSc, ColumnPipe, RowCount, COL_PROCESS.count, rcode)
   
   Call cls.SetValue(COL_PROCESS.RENT_ORG_ID, "RENT_ORG_ID")
   Call cls.SetValue(COL_PROCESS.ORG_TASK, "ORG_TASK")
   Call cls.SetValue(COL_PROCESS.SEND_RENT_ID, "SEND_RENT_ID")
   Call cls.SetValue(COL_PROCESS.INVOICE_DATE, "INVOICE_DATE")
   Call cls.SetValue(COL_PROCESS.SEND_DATE, "SEND_DATE")
   Call cls.SetValue(COL_PROCESS.renter_id, "RENTER_ID")
   Call cls.SetValue(COL_PROCESS.RENTER_NAME, "RENTER_NAME")
   Call cls.SetValue(COL_PROCESS.RENT_W_AMT, "RENT_W_AMT")
   Call cls.SetValue(COL_PROCESS.RENT_V_AMT, "RENT_V_AMT")
   Call cls.SetValue(COL_PROCESS.RENT_C_AMT, "RENT_C_AMT")
   Call cls.SetValue(COL_PROCESS.RENT_O_AMT, "RENT_O_AMT")
   Call cls.SetValue(COL_PROCESS.RENT_S_AMT, "RENT_S_AMT")
   Call cls.SetValue(COL_PROCESS.FINE_AMT, "FINE_AMT")
   Call cls.SetValue(COL_PROCESS.VAT_PERCENT, "VAT_PERCENT")
   Call cls.SetValue(COL_PROCESS.VAT_AMT, "VAT_AMT")
   Call cls.SetValue(COL_PROCESS.TOT_AMT, "TOT_AMT")
   Call cls.SetValue(COL_PROCESS.BUDGET_YEAR, "BUDGET_YEAR")
   Call cls.SetValue(COL_PROCESS.RENT_MONTH, "RENT_MONTH")
   Call cls.SetValue(COL_PROCESS.RENT_YEAR, "RENT_YEAR")
   Call cls.SetValue(COL_PROCESS.P_RENT_MONTH_NAME, "RENT_MONTH_NAME")
   
   For i = 1 To RowCount
      ReDim pData(COL_PROCESS.count) As String
      pData(COL_PROCESS.RENT_ORG_ID) = cls.GetValue(COL_PROCESS.RENT_ORG_ID)
      pData(COL_PROCESS.ORG_TASK) = cls.GetValue(COL_PROCESS.ORG_TASK)
      pData(COL_PROCESS.SEND_RENT_ID) = cls.GetValue(COL_PROCESS.SEND_RENT_ID)
      pData(COL_PROCESS.INVOICE_DATE) = ThaiDate(cls.GetValue(COL_PROCESS.INVOICE_DATE))
      pData(COL_PROCESS.SEND_DATE) = ThaiDate(cls.GetValue(COL_PROCESS.SEND_DATE))
      pData(COL_PROCESS.renter_id) = cls.GetValue(COL_PROCESS.renter_id)
      pData(COL_PROCESS.RENTER_NAME) = cls.GetValue(COL_PROCESS.RENTER_NAME)
      pData(COL_PROCESS.RENT_W_AMT) = Format_Money(cls.GetValue(COL_PROCESS.RENT_W_AMT))
      pData(COL_PROCESS.RENT_V_AMT) = Format_Money(cls.GetValue(COL_PROCESS.RENT_V_AMT))
      pData(COL_PROCESS.RENT_C_AMT) = Format_Money(cls.GetValue(COL_PROCESS.RENT_C_AMT))
      pData(COL_PROCESS.RENT_O_AMT) = Format_Money(cls.GetValue(COL_PROCESS.RENT_O_AMT))
      pData(COL_PROCESS.RENT_S_AMT) = Format_Money(cls.GetValue(COL_PROCESS.RENT_S_AMT))
      pData(COL_PROCESS.FINE_AMT) = Format_Money(cls.GetValue(COL_PROCESS.FINE_AMT))
      pData(COL_PROCESS.VAT_PERCENT) = cls.GetValue(COL_PROCESS.VAT_PERCENT)
      pData(COL_PROCESS.VAT_AMT) = Format_Money(cls.GetValue(COL_PROCESS.VAT_AMT))
      pData(COL_PROCESS.TOT_AMT) = Format_Money(cls.GetValue(COL_PROCESS.TOT_AMT))
      pData(COL_PROCESS.BUDGET_YEAR) = cls.GetValue(COL_PROCESS.BUDGET_YEAR)
      pData(COL_PROCESS.RENT_MONTH) = cls.GetValue(COL_PROCESS.RENT_MONTH)
      pData(COL_PROCESS.RENT_YEAR) = cls.GetValue(COL_PROCESS.RENT_YEAR)
      pData(COL_PROCESS.P_RENT_MONTH_NAME) = cls.GetValue(COL_PROCESS.P_RENT_MONTH_NAME)
      mCArray_process.Add pData
   Next i
   
   cboRecName.Text = gSaSc.SASDGetValue(rcode, "REC_NAME")
   txtRecPos.Text = gSaSc.SASDGetValue(rcode, "REC_POS")
   cboExaminerName.Text = gSaSc.SASDGetValue(rcode, "EXAMINER_NAME")
   txtExaminerPos.Text = gSaSc.SASDGetValue(rcode, "EXAMINER_POS")
   cboSignatoryName.Text = gSaSc.SASDGetValue(rcode, "SIGNATORY_NAME")
   txtSignatoryPos1.Text = gSaSc.SASDGetValue(rcode, "SIGNATORY_POS1")
   txtSignatoryPos2.Text = gSaSc.SASDGetValue(rcode, "SIGNATORY_POS2")
   txtSignatoryPos3.Text = gSaSc.SASDGetValue(rcode, "SIGNATORY_POS3")
   
   Call CalculateTotInv
   A2_ProcessInvoice = True
   
BEFORE_EXIT:
   mCGridEx_process.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_ProcessInvoice")
   err.Raise gErrhandler.LastErrNo, "A2_ProcessInvoice", gErrhandler.LastErrMsg
End Function

Private Sub cboExaminerName_Change()
   On Error GoTo ErrHandle
   
   txtExaminerPos.Text = cboExaminerName.Text2
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboExaminerName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboExaminerName_Click()
   On Error GoTo ErrHandle

   txtExaminerPos.Text = cboExaminerName.Text2
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboExaminerName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboRecName_Change()
   On Error GoTo ErrHandle

   txtRecPos.Text = cboRecName.Text2
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboRecName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboRecName_Click()
   On Error GoTo ErrHandle

   txtRecPos.Text = cboRecName.Text2
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboRecName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'Private Sub ClearRenter(Optional pAll As Boolean = False)
'   On Error GoTo ErrHandle
'
'   Set cRenter = Nothing
'
''   If pAll Then
''      txtRenterCode.Text = ""
''   End If
'
''   txtRenterCode.tag = ""
'   txtRenterName.Text = ""
'
'   Call ClearGrid_Sendrent
'
'   bLoadCOmplete = False
'   Call SetButton(Initial)
'
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "ClearRenter")
'   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
'End Sub

Private Sub cboSignatoryName_Change()
   On Error GoTo ErrHandle
   
   txtSignatoryPos1.Text = cboSignatoryName.Text2
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboSignatoryName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboSignatoryName_Click()
   On Error GoTo ErrHandle

   txtSignatoryPos1.Text = cboSignatoryName.Text2
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboSignatoryName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ChkAll_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
   On Error GoTo ErrHandle
   
   Dim row As Long
   Dim i   As Long
   
   row = grdData_SendRent.row
   For i = 1 To mCArray_sendRent.ItemCount
      If mCArray_sendRent.data(i, COL_SENDRENT.ORDER_NO) <> SR_SUM_GROUP Then
         mCArray_sendRent.data(i, COL_SENDRENT.CHK) = ChkAll.value
      End If
   Next
   
   mCGridEx_SendRent.Rebind
   grdData_SendRent.row = row
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChkAll_MouseUp")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancel_Click()
   On Error GoTo ErrHandle
   
   Call ClearGrid_Process
   Call SetButton(Ready)
   mLock.UnlockUI
   grdData_SendRent.SetFocus
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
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

   If Not OnCmdOrgClick(mskOrg, txtOrgName) Then
      GoTo BEFORE_EXIT
   End If
   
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

Private Sub cmdProcess_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not ValidateData_Process Then GoTo BEFORE_EXIT
   If Not A2_ProcessInvoice Then GoTo BEFORE_EXIT
   
   Call SetButton(Add)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdProcess_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateData() As Boolean
   On Error GoTo ErrHandle
   Dim cls As clsValidateCboOfficer
   ValidateData = False
   
   If cboRecName.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ชื่อผู้บันทึก"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call SmartTab1.Click_Tab(1)
      If cboRecName.Enabled Then cboRecName.SetFocus
      GoTo BEFORE_EXIT
   End If

   If txtRecPos.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ตำแหน่งผู้บันทึก"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call SmartTab1.Click_Tab(1)
      If txtRecPos.Enabled Then txtRecPos.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If cboExaminerName.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ชื่อผู้ตรวจสอบ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call SmartTab1.Click_Tab(1)
      If cboExaminerName.Enabled Then cboExaminerName.SetFocus
      GoTo BEFORE_EXIT
   End If

   If txtExaminerPos.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ตำแหน่งผู้ตรวจสอบ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call SmartTab1.Click_Tab(1)
      If txtExaminerPos.Enabled Then txtExaminerPos.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If cboSignatoryName.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ชื่อผู้ลงนาม"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call SmartTab1.Click_Tab(1)
      If cboSignatoryName.Enabled Then cboSignatoryName.SetFocus
      GoTo BEFORE_EXIT
   End If

   If txtSignatoryPos1.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ตำแหน่งผู้ลงนาม 1"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call SmartTab1.Click_Tab(1)
      If txtSignatoryPos1.Enabled Then txtSignatoryPos1.SetFocus
      GoTo BEFORE_EXIT
   End If
   Set cls = New clsValidateCboOfficer
   
   If Not cls.AddCombo(cboRecName, True) Then
      mLock.UnlockUI
      Call SmartTab1.Click_Tab(1)
      If cboRecName.Enabled Then cboRecName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not cls.AddCombo(cboExaminerName, True) Then
      mLock.UnlockUI
      Call SmartTab1.Click_Tab(1)
      If cboExaminerName.Enabled Then cboExaminerName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not cls.AddCombo(cboSignatoryName, True) Then
      mLock.UnlockUI
      Call SmartTab1.Click_Tab(1)
      If cboSignatoryName.Enabled Then cboSignatoryName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not cls.Validate Then GoTo BEFORE_EXIT
      
   ValidateData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub cmdSave_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   insInvId = ""
   
   If Not ValidateData Then GoTo BEFORE_EXIT
   
   If Not A2_InsInvoice Then GoTo BEFORE_EXIT
   Call ClearGrid_Sendrent
   Call ClearGrid_Process
   Call GetData
   Call SetButton(Ready)
   bSave = True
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

'==================================== Event =====================================
Private Sub SetTabIndex()
   On Error GoTo ErrHandle
   
   Dim i As Long
   i = 0
   ChkAll.TabIndex = i
   i = i + 1
   mskOrg.TabIndex = i
   i = i + 1
   cmdOrg.TabIndex = i
   i = i + 1
   txtOrgName.TabIndex = i
   i = i + 1
   cmdShowData.TabIndex = i
   i = i + 1
   grdData_SendRent.TabIndex = i
   i = i + 1
   cmdProcess.TabIndex = i
   i = i + 1
   cboRecName.TabIndex = i
   i = i + 1
   txtRecPos.TabIndex = i
   i = i + 1
   cboExaminerName.TabIndex = i
   i = i + 1
   txtExaminerPos.TabIndex = i
   i = i + 1
   cboSignatoryName.TabIndex = i
   i = i + 1
   txtSignatoryPos1.TabIndex = i
   i = i + 1
   txtSignatoryPos2.TabIndex = i
   i = i + 1
   txtSignatoryPos3.TabIndex = i
   i = i + 1
   cmdSave.TabIndex = i
   i = i + 1
   cmdCancel.TabIndex = i
   i = i + 1
   cmdExit.TabIndex = i
   i = i + 1
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabindex")
   err.Raise gErrhandler.LastErrNo, "SetTabindex", gErrhandler.LastErrMsg
End Sub


Private Sub cmdShowData_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If mskOrg.Text <> gConstOrgFormat Then
      If Not AccValidate_Org_Ex(mskOrg, txtOrgName, "ศูนย์ฯ ผู้ให้เช่า", False) Then
         mLock.UnlockUI
         mskOrg.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If

   If Not A2_LstSendRent(True) Then
      bLoadCOmplete = False
      Call SetButton(Initial)
   Else
      bLoadCOmplete = True
      Call SetButton(Ready)
   End If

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

Private Sub Form_Load()
   On Error GoTo ErrHandle
   Set mLock = New ClsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Set mCGridEx_SendRent = New CGridEX
   Set mCGridEx_process = New CGridEX
   Set mCArray_sendRent = New CgrdArray
   Set mCArray_process = New CgrdArray
   
   Call InitForm_Style(Me, True, True)
   Call initGrid
   Call SetTab
   Call InitCboOffice
   
   
   If Not gUser.IsOrgCenter Then
      mskOrg.Text = Format_Org(gUser.org_fullcode)
      txtOrgName.Text = gUser.org_name
      mskOrg.tag = gUser.ORG_ID
      mskOrg.Enabled = False
      cmdOrg.Enabled = False
      
   ElseIf bFromS251 = True Then
      mskOrg.Text = Format_Org(bRentOrgCode)
      txtOrgName.Text = bRentOrgName
      mskOrg.tag = bRentOrgId
      mskOrg.Enabled = True
      cmdOrg.Enabled = True
   End If
   
   Call GetData
   
   bSave = False
   bLoadCOmplete = True
   
   Call SetTabIndex
   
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

Private Sub SetTab()
   On Error GoTo ErrHandle
   
   Dim i As Long
   
   Call SmartTab1.AddMenu("ใบแจ้งหนี้ค่าเช่าที่ได้จากการประมวลผล")
   Call SmartTab1.AddMenu("ผู้ลงนาม")
   
   For i = 0 To fraTab.count - 1
      With fraTab(i)
         .Top = 3840
         .Width = 11400
         .Height = 2745
         .Left = 105
         .BackColor = COLOR_TAB_PANEL
         .Visible = False
      End With
   Next i
   
   SmartTab1.DrawImage
   SmartTab1.ShowMenu
   
   mLock.UnlockUI
   Call SmartTab1.Click_Tab(0)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTab")
   err.Raise gErrhandler.LastErrNo, "SetTab", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Activate()
   On Error GoTo ErrHandle

   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = SCREEN_ID
   Call Refresh_Tab_Control(Me)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
   On Error GoTo ErrHandle
   
   cmdExit.Enabled = False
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

Private Function CountChkbox() As Long
   On Error GoTo ErrHandle
   
   Dim i     As Long
   Dim count As Long
   count = 0
   For i = 0 To mCArray_sendRent.ItemCount
      
      If val(mCArray_sendRent(i, COL_SENDRENT.CHK)) <> 0 Then
         count = count + 1
      End If
   Next i
   CountChkbox = count
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CountChkbox")
   err.Raise gErrhandler.LastErrNo, "CountChkbox", gErrhandler.LastErrMsg
End Function

Private Sub grdData_SendRent_Change()
   On Error GoTo ErrHandle

   Dim iSelectedRow  As Integer
   Dim sSendRentID As String
   Dim iGrdRow As Integer

   Dim sIsChecked  As String
   Dim iCountChecked As Integer

   If iMode <> Ready Then GoTo BEFORE_EXIT
   If grdData_SendRent.row > grdData_SendRent.ItemCount Then GoTo BEFORE_EXIT
   If grdData_SendRent.COL <> COL_SENDRENT.CHK + 1 Then GoTo BEFORE_EXIT
   
   iSelectedRow = grdData_SendRent.row
   sSendRentID = mCArray_sendRent(iSelectedRow, COL_SENDRENT.SEND_RENT_ID)
   If mCArray_sendRent(iSelectedRow, COL_SENDRENT.CHK) <> vbUnchecked Then
      sIsChecked = vbUnchecked
   ElseIf mCArray_sendRent(iSelectedRow, COL_SENDRENT.ORDER_NO) <> SR_SUM_GROUP Then
      sIsChecked = vbChecked
   End If
   
   ' วนเลือก Record ที่ SendRentID เหมือนกัน ---------------------------------
   For iGrdRow = 1 To mCArray_sendRent.ItemCount
      If mCArray_sendRent(iGrdRow, COL_SENDRENT.SEND_RENT_ID) = sSendRentID And mCArray_sendRent(iGrdRow, COL_SENDRENT.ORDER_NO) <> "5" Then
         mCArray_sendRent(iGrdRow, COL_SENDRENT.CHK) = sIsChecked

         mCGridEx_SendRent.RefreshRowIndex (iGrdRow)
         iCountChecked = iCountChecked + 1
      End If
   Next iGrdRow
   ' -------------------------------------------------------------------------
   
   If CountChkbox = mCArray_sendRent.ItemCount Then
      ChkAll.value = vbChecked
   Else
      ChkAll.value = vbUnchecked
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_SendRent_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_SendRent_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim iSelectedRow  As Integer
   iSelectedRow = grdData_SendRent.row
   
   If mCArray_sendRent(iSelectedRow, COL_SENDRENT.ORDER_NO) = SR_SUM_GROUP Then GoTo BEFORE_EXIT
   If Not ChkAll.Enabled Then GoTo BEFORE_EXIT
   If grdData_SendRent.COL <> COL_SENDRENT.CHK + 1 Then GoTo BEFORE_EXIT
   Call mCGridEx_SendRent.RefreshRowIndex(grdData_SendRent.row)
   
   If val(grdData_SendRent.value(COL_SENDRENT.CHK + 1)) <> 0 Then
      If CountChkbox = mCArray_sendRent.ItemCount Then ChkAll.value = vbChecked
   Else
      ChkAll.value = vbUnchecked
   End If
   
BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_SendRent_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_SendRent_RowColChange(ByVal lastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim iSelectedRow  As Integer
   iSelectedRow = grdData_SendRent.row
   
   If mCArray_sendRent(iSelectedRow, COL_SENDRENT.ORDER_NO) = SR_SUM_GROUP Then
      grdData_SendRent.row = lastRow
   End If
   
BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_Change()
On Error GoTo ErrHandle

   mskOrg.tag = ""
   txtOrgName.Text = ""
   
   Call ClearGrid_Sendrent
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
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

   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   Dim cls As clsOrg
   Set cls = New clsOrg
   
   If Not GetOrg_Acc(cls, mskOrg) Then
      GoTo BEFORE_EXIT
   End If
   
   mskOrg.Text = cls.org_fullcode
   mskOrg.tag = cls.ORG_ID
   txtOrgName.Text = cls.org_name
   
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

Private Sub SmartTab1_Click(Index As Integer)
   On Error GoTo ErrHandle
   
   Dim i As Long
   For i = 0 To fraTab.count - 1
      With fraTab(i)
         .Visible = False
      End With
   Next i
   fraTab(Index).Visible = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SmartTab1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function A2_InsInvoice() As Boolean
   On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   
   pSASD = gSaSc.SASDAlloc
   
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
   If Not AddVar_Insert(pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A2_InsInvoice", pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSaSc, rcode, , , False) Then GoTo BEFORE_EXIT
   
   insInvId = gSaSc.SASDGetValue(rcode, "FS_INV_ID")
   
   Call GetResMsg(0, GetMsg(Add_Data_Ready), , vbInformation, MSG_TITLE_INFORMATION)
   
   
   A2_InsInvoice = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_InsInvoice")
   err.Raise gErrhandler.LastErrNo, "A2_InsInvoice", gErrhandler.LastErrMsg
End Function

Private Function A2_LstSendRent(Optional pShowErr As Boolean = False) As Boolean
   On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount  As Long
   Dim sData As String
   Dim i  As Long
   Dim pCode As String
   Dim cls  As clsPipeData
   Dim pData() As String
   Dim dblTotalAmt As Double
   Dim bHaveVat As Boolean
   
   Dim FmtPointCount  As Integer
   
   Dim strLastSendRentID As String
   Dim blnSR_FLAG_G As Boolean
   
   A2_LstSendRent = False

   mCArray_sendRent.Clear
   pSASD = gSaSc.SASDAlloc
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
   
   If mskOrg.Text <> gConstOrgFormat Then
      If Not SASDAddVar(gSaSc, pSASD, "RENT_ORG_ID", mskOrg.tag) Then GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSaSc, "A2_LstSendRent", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode, , , pShowErr) Then GoTo BEFORE_EXIT
   
   RowCount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))
   Set cls = New clsPipeData
   Call cls.Init(gSaSc, ColumnPipe, RowCount, COL_SENDRENT.C_COUNT, rcode)
   Call cls.SetValue(COL_SENDRENT.SEND_RENT_ID, "SEND_RENT_ID")
   Call cls.SetValue(COL_SENDRENT.SEND_DATE, "SEND_DATE")
   Call cls.SetValue(COL_SENDRENT.RENT_DOC_NO, "RENT_DOC_NO")
   Call cls.SetValue(COL_SENDRENT.RENT_ORG_ID, "RENT_ORG_ID")
   Call cls.SetValue(COL_SENDRENT.RENT_ORG_NAME, "RENT_ORG_NAME")
   Call cls.SetValue(COL_SENDRENT.ORG_TASK, "ORG_TASK")
   Call cls.SetValue(COL_SENDRENT.RENT_MONTH_NAME, "RENT_MONTH_NAME")
   Call cls.SetValue(COL_SENDRENT.BUDGET_YEAR, "BUDGET_YEAR")
   Call cls.SetValue(COL_SENDRENT.renter_code, "RENTER_CODE")
   Call cls.SetValue(COL_SENDRENT.RENTER_FULLNAME, "RENTER_FULLNAME")
   Call cls.SetValue(COL_SENDRENT.RENT_W_AMT, "RENT_W_AMT")
   Call cls.SetValue(COL_SENDRENT.RENT_M_AMT, "RENT_M_AMT")
   Call cls.SetValue(COL_SENDRENT.RENT_V_AMT, "RENT_V_AMT")
   Call cls.SetValue(COL_SENDRENT.RENT_C_AMT, "RENT_C_AMT")
   Call cls.SetValue(COL_SENDRENT.RENT_O_AMT, "RENT_O_AMT")
   Call cls.SetValue(COL_SENDRENT.RENT_S_AMT, "RENT_S_AMT")
   
   Call cls.SetValue(COL_SENDRENT.FINE_AMT, "FINE_AMT")
   Call cls.SetValue(COL_SENDRENT.VAT_PERCENT, "VAT_PERCENT")
   Call cls.SetValue(COL_SENDRENT.RENT_VAT_AMT, "TOT_VAT_AMT")
   
   Call cls.SetValue(COL_SENDRENT.CAL_INSTAL_RENT_ID, "CAL_INSTAL_RENT_ID")
   Call cls.SetValue(COL_SENDRENT.TOT_RENT_AMT, "TOT_RENT_AMT")
   Call cls.SetValue(COL_SENDRENT.TOTAL_AMT, "TOTAL_AMT")
   Call cls.SetValue(COL_SENDRENT.ORDER_NO, "ORDER_NO")
   
   bHaveVat = False
   For i = 1 To RowCount
      FmtPointCount = 0
      ReDim pData(COL_SENDRENT.C_COUNT) As String

      pData(COL_SENDRENT.CHK) = "0"
      
      pData(COL_SENDRENT.SEND_RENT_ID) = cls.GetValue(COL_SENDRENT.SEND_RENT_ID)
      pData(COL_SENDRENT.SEND_DATE) = ThaiDate(cls.GetValue(COL_SENDRENT.SEND_DATE))
      pData(COL_SENDRENT.RENT_DOC_NO) = cls.GetValue(COL_SENDRENT.RENT_DOC_NO)
      pData(COL_SENDRENT.RENT_ORG_ID) = cls.GetValue(COL_SENDRENT.RENT_ORG_ID)
      pData(COL_SENDRENT.RENT_ORG_NAME) = cls.GetValue(COL_SENDRENT.RENT_ORG_NAME)
      pData(COL_SENDRENT.ORG_TASK) = cls.GetValue(COL_SENDRENT.ORG_TASK)
      pData(COL_SENDRENT.RENT_MONTH_NAME) = cls.GetValue(COL_SENDRENT.RENT_MONTH_NAME)
      pData(COL_SENDRENT.BUDGET_YEAR) = cls.GetValue(COL_SENDRENT.BUDGET_YEAR)
      pData(COL_SENDRENT.renter_code) = cls.GetValue(COL_SENDRENT.renter_code)
      pData(COL_SENDRENT.RENTER_FULLNAME) = cls.GetValue(COL_SENDRENT.RENTER_FULLNAME)
      pData(COL_SENDRENT.RENT_W_AMT) = Format_Money(cls.GetValue(COL_SENDRENT.RENT_W_AMT))
      pData(COL_SENDRENT.RENT_M_AMT) = Format_Money(cls.GetValue(COL_SENDRENT.RENT_M_AMT))
      pData(COL_SENDRENT.RENT_V_AMT) = Format_Money(cls.GetValue(COL_SENDRENT.RENT_V_AMT))
      pData(COL_SENDRENT.RENT_C_AMT) = Format_Money(cls.GetValue(COL_SENDRENT.RENT_C_AMT))
      pData(COL_SENDRENT.RENT_O_AMT) = Format_Money(cls.GetValue(COL_SENDRENT.RENT_O_AMT))
      pData(COL_SENDRENT.RENT_S_AMT) = Format_Money(cls.GetValue(COL_SENDRENT.RENT_S_AMT))
      pData(COL_SENDRENT.RENT_VAT_AMT) = Format_Money(cls.GetValue(COL_SENDRENT.RENT_VAT_AMT))
      pData(COL_SENDRENT.FINE_AMT) = Format_Money(cls.GetValue(COL_SENDRENT.FINE_AMT))
      pData(COL_SENDRENT.VAT_PERCENT) = cls.GetValue(COL_SENDRENT.VAT_PERCENT)
      pData(COL_SENDRENT.CAL_INSTAL_RENT_ID) = cls.GetValue(COL_SENDRENT.CAL_INSTAL_RENT_ID)
      pData(COL_SENDRENT.TOT_RENT_AMT) = Format_Money(cls.GetValue(COL_SENDRENT.TOT_RENT_AMT))
      pData(COL_SENDRENT.TOTAL_AMT) = Format_Money(cls.GetValue(COL_SENDRENT.TOTAL_AMT))
      pData(COL_SENDRENT.ORDER_NO) = cls.GetValue(COL_SENDRENT.ORDER_NO)
 
      If val(Unformat_Money(pData(COL_SENDRENT.RENT_W_AMT))) + val(Unformat_Money(pData(COL_SENDRENT.RENT_V_AMT))) + _
         val(Unformat_Money(pData(COL_SENDRENT.RENT_C_AMT))) + val(Unformat_Money(pData(COL_SENDRENT.RENT_O_AMT))) + _
         val(Unformat_Money(pData(COL_SENDRENT.RENT_S_AMT))) = 0 Then
         
         FmtPointCount = FmtPointCount + SR_FLAG_M_PNT
      End If
      
      If val(Unformat_Money(pData(COL_SENDRENT.RENT_VAT_AMT))) <> 0 Then
         bHaveVat = True
      End If
      
      ' เช็คว่ามี SendRentID เดียวกัน จะระบายสีให้เหมือนกัน
      If strLastSendRentID <> pData(COL_SENDRENT.SEND_RENT_ID) Then
         blnSR_FLAG_G = Not blnSR_FLAG_G ' คนละ SendRentID กัน
      End If
      If blnSR_FLAG_G Then FmtPointCount = FmtPointCount + SR_FLAG_G_PNT
      
      strLastSendRentID = pData(COL_SENDRENT.SEND_RENT_ID)
      
      Select Case FmtPointCount
         Case SR_FLAG_M_PNT
            pData(COL_SENDRENT.FMT_CON) = SR_FLAG_M
         Case SR_FLAG_G_PNT
            pData(COL_SENDRENT.FMT_CON) = SR_FLAG_G
         Case SR_FLAG_M_PNT + SR_FLAG_G_PNT
            pData(COL_SENDRENT.FMT_CON) = SR_FLAG_C
      End Select
      ' --------------------------------------------------------

      mCArray_sendRent.Add pData
   Next i
   
   Call initGrid(bHaveVat)
   
   A2_LstSendRent = True
   
BEFORE_EXIT:
   mCGridEx_SendRent.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_LstSendRent")
   err.Raise gErrhandler.LastErrNo, "A2_LstSendRent", gErrhandler.LastErrMsg
End Function

Private Sub SetButton(mode As Enum_ScrMode)
   On Error GoTo ErrHandle
   
   If mode = Ready And mCArray_sendRent.ItemCount <= 0 Then mode = Initial
   iMode = mode
   Call SetMode(Me, iMode)
   Select Case mode
      Case Initial
         cmdProcess.Visible = False
         grdData_SendRent.Enabled = True
         grdData_Process.Enabled = False
         
         ChkAll.Enabled = False
         cmdShowData.Enabled = False
         grdData_SendRent.AllowEdit = False
         
         mskOrg.Enabled = True
         cmdOrg.Enabled = True
         cmdShowData.Enabled = True
         
         Call EnabledControl(False)
         
      Case Add, edit
         cmdProcess.Visible = True
         cmdProcess.Enabled = False
         grdData_SendRent.Enabled = True
         grdData_Process.Enabled = True
         
         ChkAll.Enabled = False
         cmdShowData.Enabled = False
         grdData_SendRent.AllowEdit = False
         
         mskOrg.Enabled = False
         cmdOrg.Enabled = False
         cmdShowData.Enabled = False
         
         Call EnabledControl(True)
         
      Case Ready
         grdData_SendRent.Enabled = True
         grdData_Process.Enabled = False
         cmdProcess.Visible = True
         cmdProcess.Enabled = True
         
         ChkAll.Enabled = True
         cmdShowData.Enabled = True
         grdData_SendRent.AllowEdit = True
         
         mskOrg.Enabled = True
         cmdOrg.Enabled = True
         cmdShowData.Enabled = True
         
         Call EnabledControl(False)
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetButton")
   err.Raise gErrhandler.LastErrNo, "SetButton", gErrhandler.LastErrMsg
End Sub

Private Sub GetData()
   On Error GoTo ErrHandle
   
   If Not A2_LstSendRent Then
      bLoadCOmplete = False
      Call SetButton(Initial)
   Else
      bLoadCOmplete = True
      Call SetButton(Ready)
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData_Process() As Boolean
   On Error GoTo ErrHandle
   Dim i As Long
   Dim bHaveChk As Boolean

   Dim j  As Long
   Dim bNotCheckAllSameGroup As Boolean
   Dim sSendRentID As String
   Dim rec As Long
   
   rec = mCArray_sendRent.ItemCount
   
   ValidateData_Process = False
   bHaveChk = False
   
   For i = 0 To mCArray_sendRent.ItemCount - 1
      If mCArray_sendRent(i + 1, COL_SENDRENT.CHK) <> vbUnchecked Then
         bHaveChk = True
         Exit For
      End If
   Next i
   
   sSendRentID = ""

   For i = 1 To mCArray_sendRent.ItemCount - 1
      If mCArray_sendRent(i, COL_SENDRENT.CHK) <> vbUnchecked Then
         If Not sSendRentID = mCArray_sendRent(i, COL_SENDRENT.SEND_RENT_ID) Then
            sSendRentID = mCArray_sendRent(i, COL_SENDRENT.SEND_RENT_ID)
            
            For j = 1 To mCArray_sendRent.ItemCount - 1
               If sSendRentID = mCArray_sendRent(j, COL_SENDRENT.SEND_RENT_ID) And mCArray_sendRent(j, COL_SENDRENT.CHK) = vbUnchecked Then
                  bNotCheckAllSameGroup = True
                  Exit For
               End If
'               If mCArray_sendRent(rec, COL_SENDRENT.TOT_RENT_AMT) = "-" And Not mCArray_sendRent(j, COL_SENDRENT.CHK) = vbUnchecked Then
'                  Call MsgBox(GetMsg(Invalid_Data, "ผลรวมของหนี้เป็น 0 ไม่สามารถออกใบแจ้งหนี้ได้"), vbExclamation, MSG_TITLE_EXCLAMATION)
'                  mLock.UnlockUI:
'                  If grdData_SendRent.Visible And grdData_SendRent.Enabled Then
'                     grdData_SendRent.SetFocus
'                     grdData_SendRent.row = j
'                  End If
'                  GoTo BEFORE_EXIT
'               End If
            Next j
        End If
      End If
      If bNotCheckAllSameGroup Then Exit For
   Next i
                  
   If bNotCheckAllSameGroup Then
      Call GetResMsg(0, "กรุณาเลือกรายการกลุ่มเดียวกันทั้งหมด", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI:

      If grdData_SendRent.Enabled Then
         grdData_SendRent.SetFocus
         grdData_SendRent.COL = COL_SENDRENT.CHK
         grdData_SendRent.row = j
      End If

      GoTo BEFORE_EXIT
   End If
   
   If Not bHaveChk Then
      Call GetResMsg(0, "กรุณาเลือกรายการที่ต้องการ ประมวลผลใบแจ้งหนี้ค่าเช่า (EF15) อย่างน้อย 1 รายการ", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI:

      If grdData_SendRent.Enabled Then
         grdData_SendRent.SetFocus
         grdData_SendRent.COL = COL_SENDRENT.CHK
      End If

      GoTo BEFORE_EXIT
   End If
   
   If val(Unformat_Money(mCArray_sendRent(rec, COL_SENDRENT.TOT_RENT_AMT))) = 0 And Not mCArray_sendRent(j, COL_SENDRENT.CHK) = vbUnchecked Then
          Call MsgBox(GetMsg(Invalid_Data, "ผลรวมของหนี้เป็น 0 ไม่สามารถออกใบแจ้งหนี้ได้"), vbExclamation, MSG_TITLE_EXCLAMATION)
           mLock.UnlockUI:
        If grdData_SendRent.Visible And grdData_SendRent.Enabled Then
                    grdData_SendRent.SetFocus
                    grdData_SendRent.row = j
        End If
        GoTo BEFORE_EXIT
   End If

   ValidateData_Process = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData_Process")
   err.Raise gErrhandler.LastErrNo, "ValidateData_Process", gErrhandler.LastErrMsg
End Function

Private Function AddVar_Insert(pSASD As Long) As Boolean
   On Error GoTo ErrHandle
   
   Dim i As Long

   If Not SASDAddVar(gSaSc, pSASD, "RECORD_COUNT", mCArray_process.ItemCount - 1) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REC_NAME", Trim$(cboRecName.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REC_POS", Trim$(txtRecPos.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EXAMINER_NAME", Trim$(cboExaminerName.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EXAMINER_POS", Trim$(txtExaminerPos.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SIGNATORY_NAME", Trim$(cboSignatoryName.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SIGNATORY_POS1", Trim$(txtSignatoryPos1.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SIGNATORY_POS2", Trim$(txtSignatoryPos2.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SIGNATORY_POS3", Trim$(txtSignatoryPos3.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "INV_DOC_DATE", gCurrentDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   
   For i = 1 To mCArray_process.ItemCount - 1

      With mCArray_process

         If Not SASDAddVar_Array(gSaSc, pSASD, "RENTER_ID", .data(i, COL_PROCESS.renter_id), i - 1) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "RENT_ORG_ID", .data(i, COL_PROCESS.RENT_ORG_ID), i - 1) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "BUDGET_YEAR", .data(i, COL_PROCESS.BUDGET_YEAR), i - 1) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "SEND_RENT_ID", .data(i, COL_PROCESS.SEND_RENT_ID), i - 1) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "RENT_W_AMT", Unformat_Money(.data(i, COL_PROCESS.RENT_W_AMT)), i - 1) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "RENT_V_AMT", Unformat_Money(.data(i, COL_PROCESS.RENT_V_AMT)), i - 1) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "RENT_C_AMT", Unformat_Money(.data(i, COL_PROCESS.RENT_C_AMT)), i - 1) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "RENT_O_AMT", Unformat_Money(.data(i, COL_PROCESS.RENT_O_AMT)), i - 1) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "RENT_S_AMT", Unformat_Money(.data(i, COL_PROCESS.RENT_S_AMT)), i - 1) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "FINE_AMT", Unformat_Money(.data(i, COL_PROCESS.FINE_AMT)), i - 1) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "VAT_PERCENT", Unformat_Money(.data(i, COL_PROCESS.VAT_PERCENT), 0), i - 1) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "VAT_AMT", Unformat_Money(.data(i, COL_PROCESS.VAT_AMT)), i - 1) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "RENT_MONTH", .data(i, COL_PROCESS.RENT_MONTH), i - 1) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "RENT_YEAR", .data(i, COL_PROCESS.RENT_YEAR), i - 1) Then GoTo BEFORE_EXIT
      End With

   Next i
   
   AddVar_Insert = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVar_Insert")
   err.Raise gErrhandler.LastErrNo, "AddVar_Insert", gErrhandler.LastErrMsg
End Function

Private Function AddVar(pSASD As Long) As Boolean
   On Error GoTo ErrHandle
   Dim i           As Long
   Dim sSendRentID As String
   Dim count       As Long

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CENTER", gUser.ORG_CENTER) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_NAME", gUser.org_name) Then GoTo BEFORE_EXIT
   count = 0
   For i = 0 To mCArray_sendRent.ItemCount - 1
      sSendRentID = mCArray_sendRent(i + 1, COL_SENDRENT.SEND_RENT_ID)
      If mCArray_sendRent(i + 1, COL_SENDRENT.CHK) <> vbUnchecked Then
         If Not SASDAddVar_Array(gSaSc, pSASD, "SEND_RENT_ID", sSendRentID, count) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "CAL_INSTAL_RENT_ID", mCArray_sendRent(i + 1, COL_SENDRENT.CAL_INSTAL_RENT_ID), count) Then GoTo BEFORE_EXIT
         count = count + 1
      End If
   Next i
   
   If Not SASDAddVar(gSaSc, pSASD, "SEND_RENT_ID_COUNT", count) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RECORD_COUNT_P", count) Then GoTo BEFORE_EXIT
   
   AddVar = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVar")
   err.Raise gErrhandler.LastErrNo, "AddVar", gErrhandler.LastErrMsg
End Function

Private Sub EnabledControl(val As Boolean)
   On Error GoTo ErrHandle
   
   cboExaminerName.Enabled = val
   cboRecName.Enabled = val
   cboSignatoryName.Enabled = val
   txtExaminerPos.Locked = Not val
   txtRecPos.Locked = Not val
   txtSignatoryPos1.Locked = Not val
   txtSignatoryPos2.Locked = Not val
   txtSignatoryPos3.Locked = Not val

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EnabledControl")
   err.Raise gErrhandler.LastErrNo, "EnabledControl", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid_Sendrent()
   On Error GoTo ErrHandle

   If mCArray_sendRent.ItemCount <= 0 Then GoTo BEFORE_EXIT
      
   mCArray_sendRent.Clear
   mCGridEx_SendRent.Rebind
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid_Sendrent")
   err.Raise gErrhandler.LastErrNo, "ClearGrid_Sendrent", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid_Process()
   On Error GoTo ErrHandle

   cboExaminerName.Text = ""
   cboRecName.Text = ""
   cboSignatoryName.Text = ""
   txtExaminerPos.Text = ""
   txtRecPos.Text = ""
   txtSignatoryPos1.Text = ""
   txtSignatoryPos2.Text = ""
   txtSignatoryPos3.Text = ""
      
   Call SmartTab1.Click_Tab(0)
      
   If mCArray_process.ItemCount <= 0 Then GoTo BEFORE_EXIT
   
   mCArray_process.Clear
   mCGridEx_process.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid_Process")
   err.Raise gErrhandler.LastErrNo, "ClearGrid_Process", gErrhandler.LastErrMsg
End Sub

Private Sub InitCboOffice()
   On Error GoTo ErrHandle

   cboExaminerName.Clone = gCboOfficer
   cboExaminerName.LockLevel = cbsOffice
   cboRecName.Clone = gCboOfficer
   cboRecName.LockLevel = cbsOffice
   cboSignatoryName.Clone = gCboOfficer
   cboSignatoryName.LockLevel = cbsOffice

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitCboOffice")
   err.Raise gErrhandler.LastErrNo, "InitCboOffice", gErrhandler.LastErrMsg
End Sub

Private Sub CalculateTotInv(Optional isGetData As Boolean = False)
On Error GoTo ErrHandle

   Dim i As Long
   Dim totW As Double
   Dim totC As Double
   Dim totV As Double
   Dim totO As Double
   Dim totS As Double
   Dim totVAT As Double
   Dim totFine As Double
   Dim totalAmt As Double
   Dim pData() As String
   
   totW = 0
   totC = 0
   totV = 0
   totO = 0
   totS = 0
   totVAT = 0
   totalAmt = 0
   totFine = 0
   
   If mCArray_process.ItemCount <= 0 Then GoTo BEFORE_EXIT
   
   For i = 1 To mCArray_process.ItemCount
       totW = totW + val(Unformat_Money(mCArray_process(i, COL_PROCESS.RENT_W_AMT)))
       totC = totC + val(Unformat_Money(mCArray_process(i, COL_PROCESS.RENT_C_AMT)))
       totV = totV + val(Unformat_Money(mCArray_process(i, COL_PROCESS.RENT_V_AMT)))
       totO = totO + val(Unformat_Money(mCArray_process(i, COL_PROCESS.RENT_O_AMT)))
       totS = totS + val(Unformat_Money(mCArray_process(i, COL_PROCESS.RENT_S_AMT)))
       totVAT = totVAT + val(Unformat_Money(mCArray_process(i, COL_PROCESS.VAT_AMT)))
       totFine = totFine + val(Unformat_Money(mCArray_process(i, COL_PROCESS.FINE_AMT)))
       totalAmt = totalAmt + val(Unformat_Money(mCArray_process(i, COL_PROCESS.TOT_AMT)))
   Next i
   
   If totalAmt <= 0 Then
      GoTo BEFORE_EXIT
   End If
   
   ReDim pData(COL_PROCESS.count) As String
   pData(COL_PROCESS.RENT_ORG_ID) = ""
   pData(COL_PROCESS.ORG_TASK) = ""
   pData(COL_PROCESS.SEND_RENT_ID) = ""
   pData(COL_PROCESS.INVOICE_DATE) = ""
   pData(COL_PROCESS.SEND_DATE) = ""
   pData(COL_PROCESS.renter_id) = ""
   pData(COL_PROCESS.RENTER_NAME) = "รวมแจ้งหนี้ทั้งสิ้น"
   pData(COL_PROCESS.RENT_W_AMT) = Format_Money(str(totW))
   pData(COL_PROCESS.RENT_C_AMT) = Format_Money(str(totC))
   pData(COL_PROCESS.RENT_V_AMT) = Format_Money(str(totV))
   pData(COL_PROCESS.RENT_O_AMT) = Format_Money(str(totO))
   pData(COL_PROCESS.RENT_S_AMT) = Format_Money(str(totS))
   pData(COL_PROCESS.FINE_AMT) = Format_Money(str(totFine))
   pData(COL_PROCESS.VAT_PERCENT) = ""
   pData(COL_PROCESS.VAT_AMT) = Format_Money(str(totVAT))
   pData(COL_PROCESS.TOT_AMT) = Format_Money(str(totalAmt))
   pData(COL_PROCESS.BUDGET_YEAR) = ""
      
   mCArray_process.Add pData
   mCGridEx_process.Rebind
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CalculateTotInv")
   err.Raise gErrhandler.LastErrNo, "CalculateTotInv", gErrhandler.LastErrMsg
End Sub
