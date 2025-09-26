VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmACCS209 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7305
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   12150
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7305
   ScaleWidth      =   12150
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdOrg 
      Caption         =   "..."
      Enabled         =   0   'False
      Height          =   320
      Left            =   3930
      TabIndex        =   29
      Top             =   120
      Width           =   375
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9270
      TabIndex        =   7
      Top             =   6720
      Width           =   1185
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10530
      TabIndex        =   2
      Top             =   6705
      Width           =   1185
   End
   Begin VB.CommandButton cmdProcess 
      Caption         =   "ประมวลผล"
      Height          =   375
      Left            =   0
      TabIndex        =   1
      Top             =   6705
      Width           =   1425
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6765
      Left            =   0
      TabIndex        =   0
      Top             =   -90
      Width           =   11715
      Begin EMS.SmartTextBox txtRentYear 
         Height          =   315
         Left            =   5160
         TabIndex        =   35
         Top             =   570
         Width           =   795
         _ExtentX        =   1402
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
         MaxLength       =   2575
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
      Begin VB.ComboBox cboMonth 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   3210
         Style           =   2  'Dropdown List
         TabIndex        =   33
         Top             =   570
         Width           =   1485
      End
      Begin VB.Frame fraTab 
         BackColor       =   &H00C0FFC0&
         Height          =   2640
         Index           =   0
         Left            =   90
         TabIndex        =   5
         Top             =   3960
         Width           =   9735
         Begin GridEX20.GridEX grdData_process 
            Height          =   2115
            Left            =   150
            TabIndex        =   6
            Top             =   240
            Width           =   11025
            _ExtentX        =   19447
            _ExtentY        =   3731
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
            FormatStyle(1)  =   "frmACCS209.frx":0000
            FormatStyle(2)  =   "frmACCS209.frx":00E0
            FormatStyle(3)  =   "frmACCS209.frx":023C
            FormatStyle(4)  =   "frmACCS209.frx":02EC
            FormatStyle(5)  =   "frmACCS209.frx":03A0
            FormatStyle(6)  =   "frmACCS209.frx":0478
            FormatStyle(7)  =   "frmACCS209.frx":0530
            ImageCount      =   0
            PrinterProperties=   "frmACCS209.frx":0550
         End
      End
      Begin VB.CommandButton cmdShowData 
         Caption         =   "แสดงข้อมูล"
         Height          =   345
         Left            =   8250
         TabIndex        =   31
         Top             =   180
         Width           =   1425
      End
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Left            =   4320
         TabIndex        =   30
         TabStop         =   0   'False
         Top             =   210
         Width           =   3500
         _ExtentX        =   6165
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
      Begin VB.Frame fraTab 
         BackColor       =   &H00C0C0FF&
         Height          =   2640
         Index           =   1
         Left            =   390
         TabIndex        =   10
         Top             =   3960
         Width           =   11400
         Begin EMS.SmartTextBox txtRecPos 
            Height          =   315
            Left            =   1545
            TabIndex        =   11
            Top             =   630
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
            Left            =   1545
            TabIndex        =   12
            Top             =   1350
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
            Left            =   7530
            TabIndex        =   13
            Top             =   1350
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
            Left            =   7530
            TabIndex        =   14
            Top             =   630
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
            Left            =   7530
            TabIndex        =   15
            Top             =   990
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
            Left            =   1545
            TabIndex        =   16
            Top             =   990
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
            RoleName        =   "ชื่อผู้ตรวจสอบ"
         End
         Begin EMS.ComboSelect cboRecName 
            Height          =   315
            Left            =   1545
            TabIndex        =   17
            Top             =   270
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
            RoleName        =   "ชื่อผู้บันทึก"
         End
         Begin EMS.ComboSelect cboSignatoryName 
            Height          =   315
            Left            =   7530
            TabIndex        =   18
            Top             =   270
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
            RoleName        =   "ชื่อผู้ลงนาม"
         End
         Begin VB.Label lblSavePosition2 
            AutoSize        =   -1  'True
            BackColor       =   &H80000013&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่งบรรทัด 2"
            Height          =   195
            Left            =   6225
            TabIndex        =   26
            Top             =   990
            Width           =   1230
         End
         Begin VB.Label lblSavePosition1 
            AutoSize        =   -1  'True
            BackColor       =   &H80000013&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่งบรรทัด 1"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   6225
            TabIndex        =   25
            Top             =   630
            Width           =   1215
         End
         Begin VB.Label lblSaveUser 
            AutoSize        =   -1  'True
            BackColor       =   &H80000013&
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อผู้ลงนาม"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   6675
            TabIndex        =   24
            Top             =   270
            Width           =   765
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            BackColor       =   &H80000013&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่งบรรทัด 3"
            Height          =   195
            Left            =   6225
            TabIndex        =   23
            Top             =   1380
            Width           =   1230
         End
         Begin VB.Label lblAuditUser 
            AutoSize        =   -1  'True
            BackColor       =   &H80000013&
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อผู้ตรวจสอบ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   510
            TabIndex        =   22
            Top             =   990
            Width           =   960
         End
         Begin VB.Label lblAuditPosition 
            AutoSize        =   -1  'True
            BackColor       =   &H80000013&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่งผู้ตรวจสอบ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   105
            TabIndex        =   21
            Top             =   1380
            Width           =   1365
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
            Top             =   630
            Width           =   1140
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            BackColor       =   &H80000013&
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อผู้บันทึก"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   735
            TabIndex        =   19
            Top             =   270
            Width           =   735
         End
      End
      Begin EMS_Control.SmartTab stbMainMenu 
         Height          =   450
         Left            =   90
         TabIndex        =   9
         Top             =   3540
         Width           =   11460
         _ExtentX        =   20214
         _ExtentY        =   794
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
      Begin GridEX20.GridEX grdData_sendrentAdj 
         Height          =   2505
         Left            =   90
         TabIndex        =   4
         Top             =   930
         Width           =   11535
         _ExtentX        =   20346
         _ExtentY        =   4419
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
         FormatStyle(1)  =   "frmACCS209.frx":0728
         FormatStyle(2)  =   "frmACCS209.frx":0808
         FormatStyle(3)  =   "frmACCS209.frx":0964
         FormatStyle(4)  =   "frmACCS209.frx":0A14
         FormatStyle(5)  =   "frmACCS209.frx":0AC8
         FormatStyle(6)  =   "frmACCS209.frx":0BA0
         FormatStyle(7)  =   "frmACCS209.frx":0C58
         ImageCount      =   0
         PrinterProperties=   "frmACCS209.frx":0C78
      End
      Begin VB.CheckBox ChkAll 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลือกทั้งหมด"
         Height          =   285
         Left            =   135
         TabIndex        =   3
         Top             =   210
         Value           =   1  'Checked
         Visible         =   0   'False
         Width           =   1275
      End
      Begin MSMask.MaskEdBox mskOrg 
         Height          =   315
         Left            =   3210
         TabIndex        =   28
         Top             =   210
         Width           =   705
         _ExtentX        =   1244
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ปี"
         Height          =   195
         Left            =   4710
         TabIndex        =   34
         Top             =   630
         Width           =   375
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ค่าเช่าประจำเดือน"
         Height          =   195
         Left            =   1860
         TabIndex        =   32
         Top             =   630
         Width           =   1275
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ศูนย์ฯ ผู้ให้เช่า"
         Height          =   195
         Left            =   2100
         TabIndex        =   27
         Top             =   270
         Width           =   1035
      End
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10530
      TabIndex        =   8
      Top             =   6705
      Width           =   1185
   End
End
Attribute VB_Name = "frmACCS209"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

Private Const MODULE_NAME = "frmACCS209"
Private Const SCREEN_ID = "ACCS209"
Private Const TITLE_NAME = "ประมวลผลใบเพิ่มหนี้ / ลดหนี้ / แก้ไขรหัสค่าเช่า"

Private Const MENU_NAME_0 = " ใบเพิ่มหนี้/ลดหนี้/แก้ไขรหัสค่าเช่าที่ได้จากการประมวลผล "
Private Const MENU_NAME_1 = "ผู้ลงนาม"
Private Const SR_SUM_GROUP  As String = "2" 'Record ผลรวม

Private mLock As ClsLockUI


Private mCGridEx_sendrentAdj As CGridEX
Private mCGridEx_process As CGridEX
Private mCArray_sendrentAdj As CgrdArray
Private mCArray_process As CgrdArray
Private bSave As Boolean
Private iMode As Enum_ScrMode
Private bFromLoad As Boolean
Private bLoadCOmplete As Boolean
Private insDccId As String
   
Private Enum COL_PROCESS
   DCC_DATE = 0
   DCC_RENT_MONTH_NAME
   DCC_DOC_TYPE_NAME
   RENTER_NAME
   INV_DOC_NO
   DIF_W_AMT
   DIF_V_AMT
   DIF_C_AMT
   DIF_O_AMT
   DIF_S_AMT
   DIF_VAT_AMT
   DIF_FINE_AMT
   DIF_TOT_AMT
   RENT_ORG_ID
   ORG_TASK
   SEND_RENT_ID
   SEND_DATE
   renter_id
   CORRECT_W_AMT
   CORRECT_V_AMT
   CORRECT_C_AMT
   CORRECT_O_AMT
   CORRECT_S_AMT
   CORRECT_FINE_AMT
   VAT_PERCENT
   CORRECT_VAT_AMT
   CORRECT_TOT_AMT
   DCC_DOC_TYPE
   INV_ID
   BUDGET_YEAR
   REF_FLAG
   OLD_W_AMT
   OLD_V_AMT
   OLD_C_AMT
   OLD_O_AMT
   OLD_S_AMT
   OLD_VAT_AMT
   DCC_RENT_MONTH
   DCC_RENT_YEAR
   REF_INV_ID
   REF_DCC_ID
   count
End Enum

Private Enum COL_SENDRENT_ADJ
   CHK = 0
   SEND_DATE
   RENT_MONTH_NAME
   BUDGET_YEAR
   renter_code
   RENTER_FULLNAME
   RENT_W_AMT
   RENT_M_AMT
   RENT_V_AMT
   RENT_C_AMT
   RENT_O_AMT
   RENT_S_AMT
   RENT_VAT_AMT
   FINE_AMT
   TOT_RENT_AMT
   ORDER_NO
   HAVE_ADJ
   SEND_RENT_ID
   RENT_ORG_ID
   RENT_ORG_NAME
   ORG_TASK
   VAT_PERCENT
   CAL_INSTAL_RENT_ID
   count
End Enum

Private bFromS251 As Boolean
Private bFromM201 As Boolean
Private bRentOrgId As String
Private bRentOrgCode As String
Private bRentOrgName As String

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

Private Sub SetTab()
On Error GoTo ErrHandle
   
   Dim i As Long
   
   Call stbMainMenu.AddMenu(MENU_NAME_0)
   Call stbMainMenu.AddMenu(MENU_NAME_1)
   stbMainMenu.Top = 3560
   stbMainMenu.ZOrder (1)
   For i = 0 To fraTab.count - 1
      With fraTab(i)
         .Top = 3960
         .Width = 11400
         .Height = 2640
         .Left = 105
         .BackColor = COLOR_TAB_PANEL
         .Visible = False
      End With
   Next i
   
   stbMainMenu.DrawImage
   stbMainMenu.ShowMenu

   Call stbMainMenu.Click_Tab(0)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTab")
   err.Raise gErrhandler.LastErrNo, "SetTab", gErrhandler.LastErrMsg
End Sub

Private Sub DoExit()
On Error GoTo ErrHandle
      
   Dim frm208 As frmACCS208
   Set frm208 = New frmACCS208
   frm208.pFrom201 = bFromM201
   frm208.pFrom251 = bFromS251
   frm208.pFrom209 = bSave
   frm208.pDCC_ID = insDccId
   Load frm208
   
   Call Openform_Child(frm208)
   
   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub ListCheckBox(ByVal mCase As Integer)
On Error GoTo ErrHandle

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ListCheckBox")
   err.Raise gErrhandler.LastErrNo, "ListCheckBox", gErrhandler.LastErrMsg
End Sub


Private Function ValidateData_Process() As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim bHaveChk As Boolean
   bHaveChk = False
'   For i = 0 To mCArray_sendrentAdj.ItemCount - 1
'      If val(mCArray_sendrentAdj(i + 1, COL_SENDRENT_ADJ.CHK)) <> 0 Then
'         bHaveChk = True
'         Exit For
'      End If
'   Next i
'
'   If Not bHaveChk Then
'      Call GetResMsg(0, "กรุณาเลือกรายการที่ต้องการ ประมวลผลใบแจ้งหนี้ค่าเช่า (EF15) อย่างน้อย 1 รายการ", , vbExclamation, MSG_TITLE_EXCLAMATION)
'      mLock.UnlockUI:
'      If grdData_sendrentAdj.Enabled Then
'         grdData_sendrentAdj.SetFocus
'         grdData_sendrentAdj.col = COL_SENDRENT_ADJ.CHK
'      End If
'      GoTo BEFORE_EXIT
'   End If
'
   ValidateData_Process = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData_Process")
   err.Raise gErrhandler.LastErrNo, "ValidateData_Process", gErrhandler.LastErrMsg
End Function

Private Sub cboExaminerName_Change()
On Error GoTo ErrHandle
   txtExaminerPos.Text = cboExaminerName.Position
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
   txtExaminerPos.Text = cboExaminerName.Position
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboExaminerName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboMonth_Click()
On Error GoTo ErrHandle
  
   Call ClearGrid_SendrentAdj
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboMonth_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboRecName_Change()
On Error GoTo ErrHandle
   txtRecPos.Text = cboRecName.Position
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
txtRecPos.Text = cboRecName.Position
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboRecName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboSignatoryName_Change()
On Error GoTo ErrHandle
   txtSignatoryPos1.Text = cboSignatoryName.Position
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
   txtSignatoryPos1.Text = cboSignatoryName.Position
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboSignatoryName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearGrid_Process
   Call SetButton(Ready)
   Call GetData
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ProcessData() As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim sSendRentID As String

   For i = 1 To mCArray_sendrentAdj.ItemCount - 1
      If sSendRentID = mCArray_sendrentAdj(i, COL_SENDRENT_ADJ.SEND_RENT_ID) Then GoTo NEXT_LOOP
      If mCArray_sendrentAdj(i, COL_SENDRENT_ADJ.ORDER_NO) = SR_SUM_GROUP Then GoTo NEXT_LOOP
      sSendRentID = mCArray_sendrentAdj(i, COL_SENDRENT_ADJ.SEND_RENT_ID)
      If Not A2_ProcessDnCnCc(sSendRentID, (i = 1)) Then
         mCArray_sendrentAdj(i, COL_SENDRENT_ADJ.HAVE_ADJ) = "N"
         mCGridEx_sendrentAdj.Rebind
      End If
      'Call A2_ProcessDnCnCc(sSendRentId, (i = 1))
NEXT_LOOP:
   Next i
   
   ProcessData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ProcessData")
   err.Raise gErrhandler.LastErrNo, "ProcessData", gErrhandler.LastErrMsg
End Function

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
   Call ProcessData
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
      Call stbMainMenu.Click_Tab(1)
      If cboRecName.Enabled Then cboRecName.SetFocus
      GoTo BEFORE_EXIT
   End If

   If txtRecPos.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ตำแหน่งผู้บันทึก"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call stbMainMenu.Click_Tab(1)
      If txtRecPos.Enabled Then txtRecPos.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If cboExaminerName.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ชื่อผู้ตรวจสอบ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call stbMainMenu.Click_Tab(1)
      If cboExaminerName.Enabled Then cboExaminerName.SetFocus
      GoTo BEFORE_EXIT
   End If

   If txtExaminerPos.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ตำแหน่งผู้ตรวจสอบ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call stbMainMenu.Click_Tab(1)
      If txtExaminerPos.Enabled Then txtExaminerPos.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If cboSignatoryName.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ชื่อผู้ลงนาม"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call stbMainMenu.Click_Tab(1)
      If cboSignatoryName.Enabled Then cboSignatoryName.SetFocus
      GoTo BEFORE_EXIT
   End If

   If txtSignatoryPos1.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ตำแหน่งผู้ลงนาม 1"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call stbMainMenu.Click_Tab(1)
      If txtSignatoryPos1.Enabled Then txtSignatoryPos1.SetFocus
      GoTo BEFORE_EXIT
   End If
   Set cls = New clsValidateCboOfficer
   
   If Not cls.AddCombo(cboRecName, True) Then
      mLock.UnlockUI
      Call stbMainMenu.Click_Tab(1)
      If cboRecName.Enabled Then cboRecName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not cls.AddCombo(cboExaminerName, True) Then
      mLock.UnlockUI
      Call stbMainMenu.Click_Tab(1)
      If cboExaminerName.Enabled Then cboExaminerName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not cls.AddCombo(cboSignatoryName, True) Then
      mLock.UnlockUI
      Call stbMainMenu.Click_Tab(1)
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

Private Sub ClearGrid_Sendrent()
On Error GoTo ErrHandle

   If mCArray_sendrentAdj.ItemCount <= 0 Then GoTo BEFORE_EXIT
      
      
   mCArray_sendrentAdj.Clear
   mCGridEx_sendrentAdj.Rebind
   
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
   
   If mCArray_process.ItemCount <= 0 Then GoTo BEFORE_EXIT
      
      
   mCArray_process.Clear
   mCGridEx_process.Rebind
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid_Sendrent")
   err.Raise gErrhandler.LastErrNo, "ClearGrid_Sendrent", gErrhandler.LastErrMsg
End Sub

Private Sub cmdSave_Click()
On Error GoTo ErrHandle

   If Not ValidateData Then GoTo BEFORE_EXIT
   
   If Not A2_InsDnCnCc Then GoTo BEFORE_EXIT
   Call ClearGrid_Sendrent
   Call ClearGrid_Process
   Call GetData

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

Private Function AddVar_Insert(pSASD As Long) As Boolean
On Error GoTo ErrHandle
   
Dim i As Long
Dim recCount As Long
Dim sIndex As Long

'   If Not SASDAddVar(gSaSc, pSASD, "RECORD_COUNT", mCArray_process.ItemCount - 1) Then GoTo BEFORE_EXIT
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
   If Not SASDAddVar(gSaSc, pSASD, "DCC_DOC_DATE", gCurrentDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CURR_BUDGET_YEAR", gUser.Default_Budget_Year) Then GoTo BEFORE_EXIT
   
   recCount = 0
   For i = 1 To mCArray_process.ItemCount - 1
      With mCArray_process
      
         If .data(i, COL_PROCESS.DCC_RENT_MONTH_NAME) <> "" Then
            recCount = recCount + 1
            If Not SASDAddVar_Array(gSaSc, pSASD, "REF_FLAG", .data(i, COL_PROCESS.REF_FLAG), recCount - 1) Then GoTo BEFORE_EXIT
            If Not SASDAddVar_Array(gSaSc, pSASD, "BUDGET_YEAR", .data(i, COL_PROCESS.BUDGET_YEAR), recCount - 1) Then GoTo BEFORE_EXIT
            If Not SASDAddVar_Array(gSaSc, pSASD, "DCC_DOC_TYPE", .data(i, COL_PROCESS.DCC_DOC_TYPE), recCount - 1) Then GoTo BEFORE_EXIT
            If Not SASDAddVar_Array(gSaSc, pSASD, "STATUS", IIf(.data(i, COL_PROCESS.DCC_DOC_TYPE) <> "DN", "N", "Y"), recCount - 1) Then GoTo BEFORE_EXIT
            If Not SASDAddVar_Array(gSaSc, pSASD, "RENTER_ID", .data(i, COL_PROCESS.renter_id), recCount - 1) Then GoTo BEFORE_EXIT
            If Not SASDAddVar_Array(gSaSc, pSASD, "RENT_ORG_ID", .data(i, COL_PROCESS.RENT_ORG_ID), recCount - 1) Then GoTo BEFORE_EXIT
            If Not SASDAddVar_Array(gSaSc, pSASD, "ORG_TASK", .data(i, COL_PROCESS.ORG_TASK), recCount - 1) Then GoTo BEFORE_EXIT
            If Not SASDAddVar_Array(gSaSc, pSASD, "INV_ID", IIf(val(.data(i, COL_PROCESS.INV_ID)) <= 0, "", .data(i, COL_PROCESS.INV_ID)), recCount - 1) Then GoTo BEFORE_EXIT
            If Not SASDAddVar_Array(gSaSc, pSASD, "SEND_RENT_ID", .data(i, COL_PROCESS.SEND_RENT_ID), recCount - 1) Then GoTo BEFORE_EXIT
            If Not SASDAddVar_Array(gSaSc, pSASD, "CORRECT_W_AMT", Unformat_Money(.data(i, COL_PROCESS.CORRECT_W_AMT)), recCount - 1) Then GoTo BEFORE_EXIT
            If Not SASDAddVar_Array(gSaSc, pSASD, "CORRECT_V_AMT", Unformat_Money(.data(i, COL_PROCESS.CORRECT_V_AMT)), recCount - 1) Then GoTo BEFORE_EXIT
            If Not SASDAddVar_Array(gSaSc, pSASD, "CORRECT_C_AMT", Unformat_Money(.data(i, COL_PROCESS.CORRECT_C_AMT)), recCount - 1) Then GoTo BEFORE_EXIT
            If Not SASDAddVar_Array(gSaSc, pSASD, "CORRECT_O_AMT", Unformat_Money(.data(i, COL_PROCESS.CORRECT_O_AMT)), recCount - 1) Then GoTo BEFORE_EXIT
            If Not SASDAddVar_Array(gSaSc, pSASD, "CORRECT_S_AMT", Unformat_Money(.data(i, COL_PROCESS.CORRECT_S_AMT)), recCount - 1) Then GoTo BEFORE_EXIT
            If Not SASDAddVar_Array(gSaSc, pSASD, "CORRECT_FINE_AMT", Unformat_Money(.data(i, COL_PROCESS.CORRECT_FINE_AMT)), recCount - 1) Then GoTo BEFORE_EXIT
            If Not SASDAddVar_Array(gSaSc, pSASD, "CORRECT_VAT_AMT", Unformat_Money(.data(i, COL_PROCESS.CORRECT_VAT_AMT)), recCount - 1) Then GoTo BEFORE_EXIT
            If Not SASDAddVar_Array(gSaSc, pSASD, "CORRECT_TOT_AMT", Unformat_Money(.data(i, COL_PROCESS.CORRECT_TOT_AMT)), recCount - 1) Then GoTo BEFORE_EXIT
            If Not SASDAddVar_Array(gSaSc, pSASD, "VAT_PERCENT", Unformat_Money(.data(i, COL_PROCESS.VAT_PERCENT), 0), recCount - 1) Then GoTo BEFORE_EXIT
            If Not SASDAddVar_Array(gSaSc, pSASD, "DIF_W_AMT", Unformat_Money(.data(i, COL_PROCESS.DIF_W_AMT)), recCount - 1) Then GoTo BEFORE_EXIT
            If Not SASDAddVar_Array(gSaSc, pSASD, "DIF_V_AMT", Unformat_Money(.data(i, COL_PROCESS.DIF_V_AMT)), recCount - 1) Then GoTo BEFORE_EXIT
            If Not SASDAddVar_Array(gSaSc, pSASD, "DIF_C_AMT", Unformat_Money(.data(i, COL_PROCESS.DIF_C_AMT)), recCount - 1) Then GoTo BEFORE_EXIT
            If Not SASDAddVar_Array(gSaSc, pSASD, "DIF_O_AMT", Unformat_Money(.data(i, COL_PROCESS.DIF_O_AMT)), recCount - 1) Then GoTo BEFORE_EXIT
            If Not SASDAddVar_Array(gSaSc, pSASD, "DIF_S_AMT", Unformat_Money(.data(i, COL_PROCESS.DIF_S_AMT)), recCount - 1) Then GoTo BEFORE_EXIT
            If Not SASDAddVar_Array(gSaSc, pSASD, "DIF_FINE_AMT", Unformat_Money(.data(i, COL_PROCESS.DIF_FINE_AMT)), recCount - 1) Then GoTo BEFORE_EXIT
            If Not SASDAddVar_Array(gSaSc, pSASD, "DIF_VAT_AMT", Unformat_Money(.data(i, COL_PROCESS.DIF_VAT_AMT)), recCount - 1) Then GoTo BEFORE_EXIT
            If Not SASDAddVar_Array(gSaSc, pSASD, "OLD_W_AMT", Unformat_Money(.data(i, COL_PROCESS.OLD_W_AMT)), recCount - 1) Then GoTo BEFORE_EXIT
            If Not SASDAddVar_Array(gSaSc, pSASD, "OLD_V_AMT", Unformat_Money(.data(i, COL_PROCESS.OLD_V_AMT)), recCount - 1) Then GoTo BEFORE_EXIT
            If Not SASDAddVar_Array(gSaSc, pSASD, "OLD_C_AMT", Unformat_Money(.data(i, COL_PROCESS.OLD_C_AMT)), recCount - 1) Then GoTo BEFORE_EXIT
            If Not SASDAddVar_Array(gSaSc, pSASD, "OLD_O_AMT", Unformat_Money(.data(i, COL_PROCESS.OLD_O_AMT)), recCount - 1) Then GoTo BEFORE_EXIT
            If Not SASDAddVar_Array(gSaSc, pSASD, "OLD_S_AMT", Unformat_Money(.data(i, COL_PROCESS.OLD_S_AMT)), recCount - 1) Then GoTo BEFORE_EXIT
            If Not SASDAddVar_Array(gSaSc, pSASD, "OLD_VAT_AMT", Unformat_Money(.data(i, COL_PROCESS.OLD_VAT_AMT)), recCount - 1) Then GoTo BEFORE_EXIT
            If Not SASDAddVar_Array(gSaSc, pSASD, "RENT_MONTH", .data(i, COL_PROCESS.DCC_RENT_MONTH), recCount - 1) Then GoTo BEFORE_EXIT
            If Not SASDAddVar_Array(gSaSc, pSASD, "RENT_YEAR", .data(i, COL_PROCESS.DCC_RENT_YEAR), recCount - 1) Then GoTo BEFORE_EXIT
            If Not SASDAddVar_Array(gSaSc, pSASD, "REF_INV_ID", .data(i, COL_PROCESS.REF_INV_ID), recCount - 1) Then GoTo BEFORE_EXIT
            If Not SASDAddVar_Array(gSaSc, pSASD, "REF_DCC_ID", .data(i, COL_PROCESS.REF_DCC_ID), recCount - 1) Then GoTo BEFORE_EXIT
         End If
      End With
   Next i
   
   If Not SASDAddVar(gSaSc, pSASD, "RECORD_COUNT", recCount) Then GoTo BEFORE_EXIT
   
   sIndex = 0
   For i = 0 To mCArray_sendrentAdj.ItemCount - 2
      If mCArray_sendrentAdj(i + 1, COL_SENDRENT_ADJ.ORDER_NO) = SR_SUM_GROUP Then GoTo NEXT_LOOP
      If Not SASDAddVar_Array(gSaSc, pSASD, "CAL_INSTAL_RENT_ID", mCArray_sendrentAdj(i + 1, COL_SENDRENT_ADJ.CAL_INSTAL_RENT_ID), sIndex) Then
        GoTo BEFORE_EXIT
      Else
        sIndex = sIndex + 1
      End If
NEXT_LOOP:
   Next i
   
   If Not SASDAddVar(gSaSc, pSASD, "RECORD_COUNT_P", sIndex) Then GoTo BEFORE_EXIT
   
   AddVar_Insert = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVar_Insert")
   err.Raise gErrhandler.LastErrNo, "AddVar_Insert", gErrhandler.LastErrMsg
End Function


Private Function A2_InsDnCnCc() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   
   pSASD = gSaSc.SASDAlloc
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
   If Not AddVar_Insert(pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A2_InsDnCnCc", pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSaSc, rcode, , , False) Then GoTo BEFORE_EXIT
   
   insDccId = gSaSc.SASDGetValue(rcode, "FS_DCC_ID")
   
   Call GetResMsg(0, GetMsg(Add_Data_Ready), , vbInformation, MSG_TITLE_INFORMATION)
   A2_InsDnCnCc = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_InsDnCnCc")
   err.Raise gErrhandler.LastErrNo, "A2_InsDnCnCc", gErrhandler.LastErrMsg
End Function

Private Sub cmdShowData_Click()
 On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If txtOrgName.Text <> "" Then
      If Not AccValidate_Org_Ex(mskOrg, txtOrgName, "หน่วยงานผู้ให้เช่า", False) Then
         mLock.UnlockUI
         mskOrg.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
     
   If Not A2_LstSendRentAdj Then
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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   
   Set mCArray_process = Nothing
   Set mCArray_sendrentAdj = Nothing
   Set mCGridEx_process = Nothing
   Set mCGridEx_sendrentAdj = Nothing
   Set mLock = Nothing
   Set frmACCS209 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_process_RowFormat(RowBuffer As GridEX20.JSRowData)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_process_RowFormat")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid(Optional bHaveVat As Boolean = True)
   On Error GoTo ErrHandle
   Dim m_ColCount_1 As Long, m_ColCount_2 As Long
   Dim m_GXColumns_1() As GXColumn, m_GXColumns_2() As GXColumn
   Dim m_TotalWidth As Long
   Dim fmtCon As JSFmtConditions
   Dim grdFmtCons As JSFmtConditions
   
   Call Grid_Init_Default(grdData_sendrentAdj, False, True, True)
   Call Grid_Init_Default(grdData_process, False, True, True)
   
   Call AddGridColumn(m_GXColumns_1, m_ColCount_1, jgexCheckBox, jgexEditCheckBox, "", 1, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns_1, m_ColCount_1, jgexText, jgexEditNone, "วันที่ส่งค่าเช่าให้งานบัญชี", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns_1, m_ColCount_1, jgexText, jgexEditNone, "ค่าเช่าของเดือน/ปี", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns_1, m_ColCount_1, jgexText, jgexEditNone, "ค่าเช่าของปีงบประมาณ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns_1, m_ColCount_1, jgexText, jgexEditNone, "รหัสผู้เช่า", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns_1, m_ColCount_1, jgexText, jgexEditNone, "ผู้เช่า", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns_1, m_ColCount_1, jgexText, jgexEditNone, "ค่าเช่ารหัส W", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns_1, m_ColCount_1, jgexText, jgexEditNone, "ค่าเช่ารหัส M", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns_1, m_ColCount_1, jgexText, jgexEditNone, "ค่าเช่ารหัส V", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns_1, m_ColCount_1, jgexText, jgexEditNone, "ค่าเช่ารหัส C", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns_1, m_ColCount_1, jgexText, jgexEditNone, "ค่าเช่ารหัส O", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns_1, m_ColCount_1, jgexText, jgexEditNone, "ค่าเช่ารหัส S", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns_1, m_ColCount_1, jgexText, jgexEditNone, "ภาษีมูลค่าเพิ่ม", 3, jgexAlignRight, , , bHaveVat)
   Call AddGridColumn(m_GXColumns_1, m_ColCount_1, jgexText, jgexEditNone, "ค่าปรับ", 3, jgexAlignRight, , , False)
   Call AddGridColumn(m_GXColumns_1, m_ColCount_1, jgexText, jgexEditNone, "รวม", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns_1, m_ColCount_1, jgexText, jgexEditNone, "ORDER_NO", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns_1, m_ColCount_1, jgexText, jgexEditNone, "HAVE_ADJ", 3, jgexAlignRight, , , False)
   
   Call AddGridColumn(m_GXColumns_2, m_ColCount_2, jgexText, jgexEditNone, "วันที่จัดทำ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns_2, m_ColCount_2, jgexText, jgexEditNone, "ค่าเช่าของเดือน/ปี", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns_2, m_ColCount_2, jgexText, jgexEditNone, "ประเภทเอกสาร", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns_2, m_ColCount_2, jgexText, jgexEditNone, "ผู้เช่า", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns_2, m_ColCount_2, jgexText, jgexEditNone, "อ้างอิงใบแจ้งหนี้เลขที่", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns_2, m_ColCount_2, jgexText, jgexEditNone, "ผลต่างรหัส W", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns_2, m_ColCount_2, jgexText, jgexEditNone, "ผลต่างรหัส V", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns_2, m_ColCount_2, jgexText, jgexEditNone, "ผลต่างรหัส C", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns_2, m_ColCount_2, jgexText, jgexEditNone, "ผลต่างรหัส O", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns_2, m_ColCount_2, jgexText, jgexEditNone, "ผลต่างรหัส S", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns_2, m_ColCount_2, jgexText, jgexEditNone, "ผลต่างภาษีมูลค่าเพิ่ม", 3, jgexAlignRight, , , bHaveVat)
   Call AddGridColumn(m_GXColumns_2, m_ColCount_2, jgexText, jgexEditNone, "ผลต่างค่าปรับ", 3, jgexAlignRight, , , False)
   Call AddGridColumn(m_GXColumns_2, m_ColCount_2, jgexText, jgexEditNone, "รวมผลต่าง", 3, jgexAlignRight)
   
   m_TotalWidth = 40
   Call CrateGrid(grdData_sendrentAdj, m_GXColumns_1, m_TotalWidth, 300)
   Call CrateGrid(grdData_process, m_GXColumns_2, 35, 300)
   
   grdData_sendrentAdj.Columns(1).Width = 270
   grdData_sendrentAdj.Columns(2).Width = 1850
   grdData_sendrentAdj.Columns(3).Width = 1680
   grdData_sendrentAdj.Columns(4).Width = 1700
   grdData_sendrentAdj.Columns(5).Width = 945
   grdData_sendrentAdj.Columns(6).Width = 3240
   grdData_sendrentAdj.Columns(7).Width = 1540
   grdData_sendrentAdj.Columns(8).Width = 1540
   grdData_sendrentAdj.Columns(9).Width = 1540
   grdData_sendrentAdj.Columns(10).Width = 1540
   grdData_sendrentAdj.Columns(11).Width = 1540
   grdData_sendrentAdj.Columns(12).Width = 1540
   grdData_sendrentAdj.Columns(13).Width = 1540
   grdData_sendrentAdj.Columns(14).Width = 1540
   grdData_sendrentAdj.Columns(15).Width = 1540
   
   grdData_process.Columns(1).Width = 1200
   grdData_process.Columns(2).Width = 1700
   grdData_process.Columns(3).Width = 1680
   grdData_process.Columns(4).Width = 4335
   grdData_process.Columns(5).Width = 1600
   grdData_process.Columns(6).Width = 1680
   grdData_process.Columns(7).Width = 1440
   grdData_process.Columns(8).Width = 1440
   grdData_process.Columns(9).Width = 1440
   grdData_process.Columns(10).Width = 1440
   grdData_process.Columns(11).Width = 1500
   grdData_process.Columns(12).Width = 1440
   grdData_process.Columns(13).Width = 1440

   
   Call mCArray_sendrentAdj.Init(COL_SENDRENT_ADJ.count)
   Call mCArray_process.Init(COL_PROCESS.count)
   
   Call mCGridEx_sendrentAdj.InitObject(grdData_sendrentAdj, mCArray_sendrentAdj, , False)
   Call mCGridEx_process.InitObject(grdData_process, mCArray_process, , False)

   grdData_sendrentAdj.AllowEdit = False
   grdData_process.AllowEdit = False
   
   mCGridEx_sendrentAdj.AutoSortColumn = False
   mCGridEx_sendrentAdj.NotColumnResize = True
   
   mCGridEx_process.AutoSortColumn = False
   mCGridEx_process.NotColumnResize = True
   
   Set grdFmtCons = grdData_sendrentAdj.FmtConditions
   With grdFmtCons
       With .Add(COL_SENDRENT_ADJ.ORDER_NO + 1, jgexEqual, SR_SUM_GROUP).FormatStyle
         .BackColor = &HC0E0FF
         .ForeColor = &HFF&
         .FontBold = True
         .TextAlignment = jgexAlignRight
      End With
   End With
   
   Set fmtCon = grdData_process.FmtConditions
   With fmtCon
       With .Add(COL_PROCESS.INV_DOC_NO + 1, jgexEqual, "รวม").FormatStyle
         .BackColor = &HC0FFFF
         .ForeColor = &HFF0000
         .FontBold = True
         .TextAlignment = jgexAlignRight
      End With
   End With
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub



'==================================== Event ====================================

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New ClsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Set mCGridEx_sendrentAdj = New CGridEX
   Set mCGridEx_process = New CGridEX
   Set mCArray_sendrentAdj = New CgrdArray
   Set mCArray_process = New CgrdArray
   
   Call InitForm_Style(Me, True, True)
   Call initGrid
   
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
      
   cboMonth.Clear
   Call LoadComboMonth(cboMonth)
   Call cboMonth.AddItem("", 0)
   
   Call GetData
   Call SetTab
   Call SetTabIndex
   Call SetButton(Ready)
   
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

Private Sub Form_Activate()
On Error GoTo ErrHandle

   Call Refresh_Tab_Control(Me)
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

Private Sub ChkAll_Click()
On Error GoTo ErrHandle
   Dim i As Long
   For i = 1 To mCArray_sendrentAdj.ItemCount
      mCArray_sendrentAdj.data(i, COL_SENDRENT_ADJ.CHK) = ChkAll.value
      Call mCGridEx_sendrentAdj.RefreshRowIndex(i)
   Next
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChkAll_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'=================================== Button ===================================
Private Sub cmdEdit_Click()
On Error GoTo ErrHandle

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

Private Sub grdData_sendrentAdj_Click()
On Error GoTo ErrHandle

   Dim iSelectedRow  As Integer
   iSelectedRow = grdData_sendrentAdj.Row
   
   If iMode <> Ready Then GoTo BEFORE_EXIT
   If mCArray_sendrentAdj(iSelectedRow, COL_SENDRENT_ADJ.ORDER_NO) = SR_SUM_GROUP Then GoTo BEFORE_EXIT
   If grdData_sendrentAdj.COL <> COL_SENDRENT_ADJ.CHK + 1 Then GoTo BEFORE_EXIT
   mCGridEx_sendrentAdj.RefreshRowIndex (grdData_sendrentAdj.Row)
   If CountChkbox = mCArray_sendrentAdj.ItemCount Then
      ChkAll.value = vbChecked
   Else
      ChkAll.value = vbUnchecked
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_sendrentAdj_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_sendrentAdj_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim iSelectedRow  As Integer
   iSelectedRow = grdData_sendrentAdj.Row
   
   If mCArray_sendrentAdj(iSelectedRow, COL_SENDRENT_ADJ.ORDER_NO) = SR_SUM_GROUP Then
      grdData_sendrentAdj.Row = LastRow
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

Private Function CountChkbox() As Long
On Error GoTo ErrHandle
   
   Dim i As Long
   Dim count As Long
   count = 0
   For i = 0 To mCArray_sendrentAdj.ItemCount
      If val(mCArray_sendrentAdj(i, COL_SENDRENT_ADJ.CHK)) <> 0 Then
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

Private Sub mskOrg_Change()
On Error GoTo ErrHandle

   mskOrg.tag = ""
   txtOrgName.Text = ""
   
   Call ClearGrid_SendrentAdj
   
   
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

Private Sub stbMainMenu_Click(Index As Integer)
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
   Call gErrhandler.LogError(MODULE_NAME, "stbMainMenu_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub




Private Sub SetButton(mode As Enum_ScrMode)
On Error GoTo ErrHandle
   
   If mode = Ready And mCArray_sendrentAdj.ItemCount <= 0 Then mode = Initial
   iMode = mode
   Call SetMode(Me, iMode)
   Select Case mode
      Case Initial
         
         cmdProcess.Visible = False
         ChkAll.Enabled = False
         grdData_sendrentAdj.Enabled = False
         grdData_process.Enabled = False
         Call EnabledControl(False)
      Case Add, edit
         cmdProcess.Visible = True
         cmdProcess.Enabled = False
         ChkAll.Enabled = True
         grdData_sendrentAdj.Enabled = True
         grdData_process.Enabled = True
         Call EnabledControl(True)
      Case Ready
         grdData_sendrentAdj.Enabled = True
         grdData_process.Enabled = False
         cmdProcess.Visible = True
         cmdProcess.Enabled = True
         ChkAll.Enabled = True
         Call EnabledControl(False)
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetButton")
   err.Raise gErrhandler.LastErrNo, "SetButton", gErrhandler.LastErrMsg
End Sub


Private Function AddVar(pSASD As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim sSendRentID As String
Dim count As Long
Dim sMonth As String
Dim sRentYearMonth As String
sMonth = ""
   If cboMonth.Text <> "" Then
      Call GetIndexOfCboMonth(cboMonth, sMonth)
      sMonth = Format$(val(sMonth), "00")
      If txtRentYear.Text = "" Then
            MsgBox GetMsg(Missing_Data, "ปี"), vbExclamation, MSG_TITLE_EXCLAMATION
            mLock.UnlockUI
            If txtRentYear.Visible And txtRentYear.Enabled Then
               txtRentYear.SetFocus
            End If
            GoTo BEFORE_EXIT
      End If
   End If
   
   If txtRentYear.Text <> "" And Len(txtRentYear.Text) <> 4 Then
         Call GetResMsg(0, GetMsg(Invalid_Data, "ปี"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If ChkSetFocus(txtRentYear) Then txtRentYear.SetFocus
         GoTo BEFORE_EXIT
   End If
   
   sRentYearMonth = Trim(txtRentYear.Text) & sMonth

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CENTER", gUser.ORG_CENTER) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_NAME", gUser.org_name) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENT_YEAR_MONTH", sRentYearMonth) Then GoTo BEFORE_EXIT

   If mskOrg.Text <> gConstOrgFormat Then
      If Not SASDAddVar(gSaSc, pSASD, "RENT_ORG_ID", mskOrg.tag) Then GoTo BEFORE_EXIT
   End If

   AddVar = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVar")
   err.Raise gErrhandler.LastErrNo, "AddVar", gErrhandler.LastErrMsg
End Function


Private Function A2_LstSendRentAdj() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim sData As String
   Dim sVat As String
   Dim sVatPercent As Integer
   Dim i As Long
   Dim pCode As String
   Dim cls As clsPipeData
   Dim pData() As String
   Dim dblTotalAmt As Double
   Dim bHaveVat As Boolean
   A2_LstSendRentAdj = False

   mCArray_sendrentAdj.Clear
   pSASD = gSaSc.SASDAlloc
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A2_LstSendRentAdj", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode, , , False) Then GoTo BEFORE_EXIT
   
   RowCount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))
   Set cls = New clsPipeData
   Call cls.Init(gSaSc, ColumnPipe, RowCount, COL_SENDRENT_ADJ.count, rcode)
   Call cls.SetValue(COL_SENDRENT_ADJ.SEND_RENT_ID, "SEND_RENT_ID")
   Call cls.SetValue(COL_SENDRENT_ADJ.SEND_DATE, "SEND_DATE")
   Call cls.SetValue(COL_SENDRENT_ADJ.RENT_ORG_ID, "RENT_ORG_ID")
   Call cls.SetValue(COL_SENDRENT_ADJ.RENT_ORG_NAME, "RENT_ORG_NAME")
   Call cls.SetValue(COL_SENDRENT_ADJ.ORG_TASK, "ORG_TASK")
   Call cls.SetValue(COL_SENDRENT_ADJ.RENT_MONTH_NAME, "RENT_MONTH_NAME")
   Call cls.SetValue(COL_SENDRENT_ADJ.BUDGET_YEAR, "BUDGET_YEAR")
   Call cls.SetValue(COL_SENDRENT_ADJ.renter_code, "RENTER_CODE")
   Call cls.SetValue(COL_SENDRENT_ADJ.RENTER_FULLNAME, "RENTER_FULLNAME")
   Call cls.SetValue(COL_SENDRENT_ADJ.RENT_W_AMT, "RENT_W_AMT")
   Call cls.SetValue(COL_SENDRENT_ADJ.RENT_M_AMT, "RENT_M_AMT")
   Call cls.SetValue(COL_SENDRENT_ADJ.RENT_V_AMT, "RENT_V_AMT")
   Call cls.SetValue(COL_SENDRENT_ADJ.RENT_C_AMT, "RENT_C_AMT")
   Call cls.SetValue(COL_SENDRENT_ADJ.RENT_O_AMT, "RENT_O_AMT")
   Call cls.SetValue(COL_SENDRENT_ADJ.RENT_S_AMT, "RENT_S_AMT")
   Call cls.SetValue(COL_SENDRENT_ADJ.RENT_VAT_AMT, "TOT_VAT_AMT")
   Call cls.SetValue(COL_SENDRENT_ADJ.FINE_AMT, "FINE_AMT")
   Call cls.SetValue(COL_SENDRENT_ADJ.VAT_PERCENT, "VAT_PERCENT")
   Call cls.SetValue(COL_SENDRENT_ADJ.TOT_RENT_AMT, "TOT_RENT_AMT")
   Call cls.SetValue(COL_SENDRENT_ADJ.CAL_INSTAL_RENT_ID, "CAL_INSTAL_RENT_ID")
   Call cls.SetValue(COL_SENDRENT_ADJ.ORDER_NO, "ORDER_NO")
   
   bHaveVat = False
   For i = 1 To RowCount
      ReDim pData(COL_SENDRENT_ADJ.count) As String

      pData(COL_SENDRENT_ADJ.SEND_RENT_ID) = cls.GetValue(COL_SENDRENT_ADJ.SEND_RENT_ID)
      pData(COL_SENDRENT_ADJ.SEND_DATE) = ThaiDate(cls.GetValue(COL_SENDRENT_ADJ.SEND_DATE))
      pData(COL_SENDRENT_ADJ.RENT_ORG_ID) = cls.GetValue(COL_SENDRENT_ADJ.RENT_ORG_ID)
      pData(COL_SENDRENT_ADJ.RENT_ORG_NAME) = cls.GetValue(COL_SENDRENT_ADJ.RENT_ORG_NAME)
      pData(COL_SENDRENT_ADJ.ORG_TASK) = cls.GetValue(COL_SENDRENT_ADJ.ORG_TASK)
      pData(COL_SENDRENT_ADJ.RENT_MONTH_NAME) = cls.GetValue(COL_SENDRENT_ADJ.RENT_MONTH_NAME)
      pData(COL_SENDRENT_ADJ.BUDGET_YEAR) = cls.GetValue(COL_SENDRENT_ADJ.BUDGET_YEAR)
      pData(COL_SENDRENT_ADJ.renter_code) = cls.GetValue(COL_SENDRENT_ADJ.renter_code)
      pData(COL_SENDRENT_ADJ.RENTER_FULLNAME) = cls.GetValue(COL_SENDRENT_ADJ.RENTER_FULLNAME)
      pData(COL_SENDRENT_ADJ.RENT_W_AMT) = Format_Money(cls.GetValue(COL_SENDRENT_ADJ.RENT_W_AMT))
      pData(COL_SENDRENT_ADJ.RENT_M_AMT) = Format_Money(cls.GetValue(COL_SENDRENT_ADJ.RENT_M_AMT))
      pData(COL_SENDRENT_ADJ.RENT_V_AMT) = Format_Money(cls.GetValue(COL_SENDRENT_ADJ.RENT_V_AMT))
      pData(COL_SENDRENT_ADJ.RENT_C_AMT) = Format_Money(cls.GetValue(COL_SENDRENT_ADJ.RENT_C_AMT))
      pData(COL_SENDRENT_ADJ.RENT_O_AMT) = Format_Money(cls.GetValue(COL_SENDRENT_ADJ.RENT_O_AMT))
      pData(COL_SENDRENT_ADJ.RENT_S_AMT) = Format_Money(cls.GetValue(COL_SENDRENT_ADJ.RENT_S_AMT))
      pData(COL_SENDRENT_ADJ.RENT_VAT_AMT) = Format_Money(cls.GetValue(COL_SENDRENT_ADJ.RENT_VAT_AMT))
      pData(COL_SENDRENT_ADJ.FINE_AMT) = Format_Money(cls.GetValue(COL_SENDRENT_ADJ.FINE_AMT))
      pData(COL_SENDRENT_ADJ.VAT_PERCENT) = cls.GetValue(COL_SENDRENT_ADJ.VAT_PERCENT)
      pData(COL_SENDRENT_ADJ.TOT_RENT_AMT) = Format_Money(cls.GetValue(COL_SENDRENT_ADJ.TOT_RENT_AMT))
      pData(COL_SENDRENT_ADJ.CAL_INSTAL_RENT_ID) = cls.GetValue(COL_SENDRENT_ADJ.CAL_INSTAL_RENT_ID)
      pData(COL_SENDRENT_ADJ.ORDER_NO) = cls.GetValue(COL_SENDRENT_ADJ.ORDER_NO)
      
      sVat = pData(COL_SENDRENT_ADJ.VAT_PERCENT)
      sVatPercent = val(sVat)
      If sVatPercent <> 0 Then
         bHaveVat = True
      End If
 
      mCArray_sendrentAdj.Add pData
   Next i
   
   Call initGrid(bHaveVat)
   
   A2_LstSendRentAdj = True
   
BEFORE_EXIT:
   mCGridEx_sendrentAdj.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_LstSendRentAdj")
   err.Raise gErrhandler.LastErrNo, "A2_LstSendRentAdj", gErrhandler.LastErrMsg
End Function

Private Sub GetData()
On Error GoTo ErrHandle
   
   If Not A2_LstSendRentAdj Then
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
   cboMonth.TabIndex = i
   i = i + 1
   txtRentYear.TabIndex = i
   i = i + 1
   cmdShowData.TabIndex = i
   i = i + 1
   grdData_sendrentAdj.TabIndex = i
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
   
   Call InitCboOffice
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabindex")
   err.Raise gErrhandler.LastErrNo, "SetTabindex", gErrhandler.LastErrMsg
End Sub


Private Function A2_ProcessDnCnCc(sendRentId As String, Optional bClearGrid As Boolean = False) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim i As Long
Dim RowCount As Long
Dim cls As clsPipeData
Dim cls2 As clsPipeData
Dim pData() As String
Dim sSendRentID As String
Dim sBudgetYear As String
Dim sRefInv As String
Dim sRefDcc As String

   pSASD = gSaSc.SASDAlloc
   
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SEND_RENT_ID", sendRentId) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "A2_ProcessDnCnCc", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Get(gSaSc, rcode, , , False) Then GoTo BEFORE_EXIT
   RowCount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))
   If bClearGrid Then mCArray_process.Clear
   Set cls = New clsPipeData
   Set cls2 = New clsPipeData
   If Not cls.Init(gSaSc, ColumnPipe, RowCount, COL_PROCESS.count, rcode) Then GoTo BEFORE_EXIT
   Call cls.SetValue(COL_PROCESS.BUDGET_YEAR, "BUDGET_YEAR")
   Call cls.SetValue(COL_PROCESS.CORRECT_C_AMT, "CORRECT_C_AMT")
   Call cls.SetValue(COL_PROCESS.CORRECT_FINE_AMT, "CORRECT_FINE_AMT")
   Call cls.SetValue(COL_PROCESS.CORRECT_O_AMT, "CORRECT_O_AMT")
   Call cls.SetValue(COL_PROCESS.CORRECT_S_AMT, "CORRECT_S_AMT")
   Call cls.SetValue(COL_PROCESS.CORRECT_TOT_AMT, "CORRECT_TOT_AMT")
   Call cls.SetValue(COL_PROCESS.CORRECT_V_AMT, "CORRECT_V_AMT")
   Call cls.SetValue(COL_PROCESS.CORRECT_VAT_AMT, "CORRECT_VAT_AMT")
   Call cls.SetValue(COL_PROCESS.CORRECT_W_AMT, "CORRECT_W_AMT")
   Call cls.SetValue(COL_PROCESS.DCC_DATE, "DCC_DATE")
   Call cls.SetValue(COL_PROCESS.DIF_C_AMT, "DIF_C_AMT")
   Call cls.SetValue(COL_PROCESS.DIF_FINE_AMT, "DIF_FINE_AMT")
   Call cls.SetValue(COL_PROCESS.DIF_O_AMT, "DIF_O_AMT")
   Call cls.SetValue(COL_PROCESS.DIF_S_AMT, "DIF_S_AMT")
   Call cls.SetValue(COL_PROCESS.DIF_TOT_AMT, "DIF_TOT_AMT")
   Call cls.SetValue(COL_PROCESS.DIF_V_AMT, "DIF_V_AMT")
   Call cls.SetValue(COL_PROCESS.DIF_VAT_AMT, "DIF_VAT_AMT")
   Call cls.SetValue(COL_PROCESS.DIF_W_AMT, "DIF_W_AMT")
   Call cls.SetValue(COL_PROCESS.INV_DOC_NO, "INV_DOC_NO")
   Call cls.SetValue(COL_PROCESS.INV_ID, "INV_ID")
   Call cls.SetValue(COL_PROCESS.ORG_TASK, "ORG_TASK")
   Call cls.SetValue(COL_PROCESS.REF_FLAG, "REF_FLAG")
   Call cls.SetValue(COL_PROCESS.RENT_ORG_ID, "RENT_ORG_ID")
   Call cls.SetValue(COL_PROCESS.renter_id, "RENTER_ID")
   Call cls.SetValue(COL_PROCESS.RENTER_NAME, "RENTER_NAME")
   Call cls.SetValue(COL_PROCESS.SEND_DATE, "SEND_DATE")
   Call cls.SetValue(COL_PROCESS.SEND_RENT_ID, "SEND_RENT_ID")
   Call cls.SetValue(COL_PROCESS.VAT_PERCENT, "VAT_PERCENT")
   
   Call cls.SetValue(COL_PROCESS.OLD_W_AMT, "OLD_W_AMT")
   Call cls.SetValue(COL_PROCESS.OLD_V_AMT, "OLD_V_AMT")
   Call cls.SetValue(COL_PROCESS.OLD_C_AMT, "OLD_C_AMT")
   Call cls.SetValue(COL_PROCESS.OLD_O_AMT, "OLD_O_AMT")
   Call cls.SetValue(COL_PROCESS.OLD_S_AMT, "OLD_S_AMT")
   Call cls.SetValue(COL_PROCESS.OLD_VAT_AMT, "OLD_VAT_AMT")
   
   Call cls.SetValue(COL_PROCESS.DCC_RENT_MONTH_NAME, "RENT_MONTH_NAME")
   Call cls.SetValue(COL_PROCESS.DCC_RENT_MONTH, "RENT_MONTH")
   Call cls.SetValue(COL_PROCESS.DCC_RENT_YEAR, "RENT_YEAR")
   Call cls.SetValue(COL_PROCESS.REF_INV_ID, "REF_INV_ID")
   Call cls.SetValue(COL_PROCESS.REF_DCC_ID, "REF_DCC_ID")
   
   For i = 0 To RowCount - 1
      ReDim pData(COL_PROCESS.count) As String
          
'      If i = 0 Then
         sSendRentID = cls.GetValue(COL_PROCESS.SEND_RENT_ID)
'         sBudgetYear = cls.GetValue(COL_PROCESS.BUDGET_YEAR)
'      End If
      sBudgetYear = cls.GetValue(COL_PROCESS.BUDGET_YEAR)
      pData(COL_PROCESS.BUDGET_YEAR) = sBudgetYear
      pData(COL_PROCESS.renter_id) = cls.GetValue(COL_PROCESS.renter_id)
      pData(COL_PROCESS.RENT_ORG_ID) = cls.GetValue(COL_PROCESS.RENT_ORG_ID)
      pData(COL_PROCESS.SEND_RENT_ID) = sSendRentID
      pData(COL_PROCESS.DCC_DATE) = ThaiDate(cls.GetValue(COL_PROCESS.DCC_DATE))
      pData(COL_PROCESS.SEND_DATE) = ThaiDate(cls.GetValue(COL_PROCESS.SEND_DATE))
      pData(COL_PROCESS.ORG_TASK) = cls.GetValue(COL_PROCESS.ORG_TASK)
      pData(COL_PROCESS.RENTER_NAME) = cls.GetValue(COL_PROCESS.RENTER_NAME)
      pData(COL_PROCESS.CORRECT_W_AMT) = Format_Money(cls.GetValue(COL_PROCESS.CORRECT_W_AMT))
      pData(COL_PROCESS.CORRECT_V_AMT) = Format_Money(cls.GetValue(COL_PROCESS.CORRECT_V_AMT))
      pData(COL_PROCESS.CORRECT_C_AMT) = Format_Money(cls.GetValue(COL_PROCESS.CORRECT_C_AMT))
      pData(COL_PROCESS.CORRECT_O_AMT) = Format_Money(cls.GetValue(COL_PROCESS.CORRECT_O_AMT))
      pData(COL_PROCESS.CORRECT_S_AMT) = Format_Money(cls.GetValue(COL_PROCESS.CORRECT_S_AMT))
      pData(COL_PROCESS.CORRECT_VAT_AMT) = Format_Money(cls.GetValue(COL_PROCESS.CORRECT_VAT_AMT))
      pData(COL_PROCESS.CORRECT_TOT_AMT) = Format_Money(cls.GetValue(COL_PROCESS.CORRECT_TOT_AMT))
      pData(COL_PROCESS.CORRECT_FINE_AMT) = Format_Money(cls.GetValue(COL_PROCESS.CORRECT_FINE_AMT))
      pData(COL_PROCESS.VAT_PERCENT) = cls.GetValue(COL_PROCESS.VAT_PERCENT)

      pData(COL_PROCESS.INV_ID) = cls.GetValue(COL_PROCESS.INV_ID)
      pData(COL_PROCESS.INV_DOC_NO) = cls.GetValue(COL_PROCESS.INV_DOC_NO)
      pData(COL_PROCESS.DIF_W_AMT) = Format_Money(cls.GetValue(COL_PROCESS.DIF_W_AMT))
      pData(COL_PROCESS.DIF_V_AMT) = Format_Money(cls.GetValue(COL_PROCESS.DIF_V_AMT))
      pData(COL_PROCESS.DIF_C_AMT) = Format_Money(cls.GetValue(COL_PROCESS.DIF_C_AMT))
      pData(COL_PROCESS.DIF_O_AMT) = Format_Money(cls.GetValue(COL_PROCESS.DIF_O_AMT))
      pData(COL_PROCESS.DIF_S_AMT) = Format_Money(cls.GetValue(COL_PROCESS.DIF_S_AMT))
      pData(COL_PROCESS.DIF_TOT_AMT) = Format_Money(cls.GetValue(COL_PROCESS.DIF_TOT_AMT))
      pData(COL_PROCESS.DIF_FINE_AMT) = Format_Money(cls.GetValue(COL_PROCESS.DIF_FINE_AMT))
      pData(COL_PROCESS.DCC_DOC_TYPE) = cls.GetValue(COL_PROCESS.DCC_DOC_TYPE)
      pData(COL_PROCESS.DIF_VAT_AMT) = Format_Money(cls.GetValue(COL_PROCESS.DIF_VAT_AMT))
      
      pData(COL_PROCESS.DCC_RENT_MONTH_NAME) = cls.GetValue(COL_PROCESS.DCC_RENT_MONTH_NAME)
      pData(COL_PROCESS.DCC_RENT_MONTH) = cls.GetValue(COL_PROCESS.DCC_RENT_MONTH)
      pData(COL_PROCESS.DCC_RENT_YEAR) = cls.GetValue(COL_PROCESS.DCC_RENT_YEAR)
      
      sRefInv = cls.GetValue(COL_PROCESS.REF_INV_ID)
      sRefDcc = cls.GetValue(COL_PROCESS.REF_DCC_ID)
      pData(COL_PROCESS.REF_INV_ID) = sRefInv
      pData(COL_PROCESS.REF_DCC_ID) = sRefDcc
      
      If StrToDbl(pData(COL_PROCESS.DIF_TOT_AMT)) > 0 Then
         pData(COL_PROCESS.DCC_DOC_TYPE) = "DN"
         pData(COL_PROCESS.DCC_DOC_TYPE_NAME) = "เพิ่มหนี้ค่าเช่า"
      ElseIf StrToDbl(pData(COL_PROCESS.DIF_TOT_AMT)) < 0 Then
         pData(COL_PROCESS.DCC_DOC_TYPE) = "CN"
         pData(COL_PROCESS.DCC_DOC_TYPE_NAME) = "ลดหนี้ค่าเช่า"
      Else
         pData(COL_PROCESS.DCC_DOC_TYPE) = "CC"
         pData(COL_PROCESS.DCC_DOC_TYPE_NAME) = "แก้ไขรหัสค่าเช่า"
      End If
      
      If sRefInv <> "" Or sRefDcc <> "" Then
            pData(COL_PROCESS.REF_FLAG) = "Y"
      Else
            pData(COL_PROCESS.REF_FLAG) = cls.GetValue(COL_PROCESS.REF_FLAG)
      End If
      pData(COL_PROCESS.OLD_W_AMT) = Format_Money(cls.GetValue(COL_PROCESS.OLD_W_AMT))
      pData(COL_PROCESS.OLD_V_AMT) = Format_Money(cls.GetValue(COL_PROCESS.OLD_V_AMT))
      pData(COL_PROCESS.OLD_C_AMT) = Format_Money(cls.GetValue(COL_PROCESS.OLD_C_AMT))
      pData(COL_PROCESS.OLD_O_AMT) = Format_Money(cls.GetValue(COL_PROCESS.OLD_O_AMT))
      pData(COL_PROCESS.OLD_S_AMT) = Format_Money(cls.GetValue(COL_PROCESS.OLD_S_AMT))
      pData(COL_PROCESS.OLD_VAT_AMT) = Format_Money(cls.GetValue(COL_PROCESS.OLD_VAT_AMT))
      
      mCArray_process.Add pData
   Next i
   
   Call CalculateTotInv(, sSendRentID)
   
   cboRecName.Text = gSaSc.SASDGetValue(rcode, "REC_NAME")
   txtRecPos.Text = gSaSc.SASDGetValue(rcode, "REC_POS")
   cboExaminerName.Text = gSaSc.SASDGetValue(rcode, "EXAMINER_NAME")
   txtExaminerPos.Text = gSaSc.SASDGetValue(rcode, "EXAMINER_POS")
   cboSignatoryName.Text = gSaSc.SASDGetValue(rcode, "SIGNATORY_NAME")
   txtSignatoryPos1.Text = gSaSc.SASDGetValue(rcode, "SIGNATORY_POS1")
   txtSignatoryPos2.Text = gSaSc.SASDGetValue(rcode, "SIGNATORY_POS2")
   txtSignatoryPos3.Text = gSaSc.SASDGetValue(rcode, "SIGNATORY_POS3")
   
   A2_ProcessDnCnCc = True
BEFORE_EXIT:
   mCGridEx_process.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_ProcessDnCnCc")
   err.Raise gErrhandler.LastErrNo, "A2_ProcessDnCnCc", gErrhandler.LastErrMsg
End Function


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

Private Sub ClearGrid_SendrentAdj()
   On Error GoTo ErrHandle

   If mCArray_sendrentAdj.ItemCount <= 0 Then GoTo BEFORE_EXIT

   mCArray_sendrentAdj.Clear
   mCGridEx_sendrentAdj.Rebind
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid_SendrentAdj")
   err.Raise gErrhandler.LastErrNo, "ClearGrid_SendrentAdj", gErrhandler.LastErrMsg
End Sub


Private Sub CalculateTotInv(Optional isGetData As Boolean = False, Optional sendRentId As String)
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
       If sendRentId = mCArray_process(i, COL_PROCESS.SEND_RENT_ID) Then
         totW = totW + val(Unformat_Money(mCArray_process(i, COL_PROCESS.DIF_W_AMT)))
         totC = totC + val(Unformat_Money(mCArray_process(i, COL_PROCESS.DIF_C_AMT)))
         totV = totV + val(Unformat_Money(mCArray_process(i, COL_PROCESS.DIF_V_AMT)))
         totO = totO + val(Unformat_Money(mCArray_process(i, COL_PROCESS.DIF_O_AMT)))
         totS = totS + val(Unformat_Money(mCArray_process(i, COL_PROCESS.DIF_S_AMT)))
         totVAT = totVAT + val(Unformat_Money(mCArray_process(i, COL_PROCESS.DIF_VAT_AMT)))
         totFine = totFine + val(Unformat_Money(mCArray_process(i, COL_PROCESS.DIF_FINE_AMT)))
         totalAmt = totalAmt + val(Unformat_Money(mCArray_process(i, COL_PROCESS.DIF_TOT_AMT)))
       End If
   Next i
   
   
    ReDim pData(COL_PROCESS.count) As String
     
      pData(COL_PROCESS.BUDGET_YEAR) = ""
      pData(COL_PROCESS.renter_id) = ""
      pData(COL_PROCESS.RENT_ORG_ID) = ""
      pData(COL_PROCESS.SEND_RENT_ID) = ""
      pData(COL_PROCESS.DCC_DATE) = ""
      pData(COL_PROCESS.SEND_DATE) = ""
      pData(COL_PROCESS.ORG_TASK) = ""
      pData(COL_PROCESS.RENTER_NAME) = ""
      pData(COL_PROCESS.CORRECT_W_AMT) = ""
      pData(COL_PROCESS.CORRECT_V_AMT) = ""
      pData(COL_PROCESS.CORRECT_C_AMT) = ""
      pData(COL_PROCESS.CORRECT_O_AMT) = ""
      pData(COL_PROCESS.CORRECT_S_AMT) = ""
      pData(COL_PROCESS.CORRECT_VAT_AMT) = ""
      pData(COL_PROCESS.CORRECT_TOT_AMT) = ""
      pData(COL_PROCESS.CORRECT_FINE_AMT) = ""
      pData(COL_PROCESS.VAT_PERCENT) = ""
      pData(COL_PROCESS.INV_ID) = ""
      pData(COL_PROCESS.INV_DOC_NO) = "รวม"
      pData(COL_PROCESS.DIF_W_AMT) = Format_Money(str(totW))
      pData(COL_PROCESS.DIF_V_AMT) = Format_Money(str(totV))
      pData(COL_PROCESS.DIF_C_AMT) = Format_Money(str(totC))
      pData(COL_PROCESS.DIF_O_AMT) = Format_Money(str(totO))
      pData(COL_PROCESS.DIF_S_AMT) = Format_Money(str(totS))
      pData(COL_PROCESS.DIF_TOT_AMT) = Format_Money(str(totalAmt))
      pData(COL_PROCESS.DIF_FINE_AMT) = Format_Money(str(totFine))
      pData(COL_PROCESS.DCC_DOC_TYPE) = ""
      pData(COL_PROCESS.DIF_VAT_AMT) = Format_Money(str(totVAT))
      pData(COL_PROCESS.DCC_DOC_TYPE_NAME) = ""
      pData(COL_PROCESS.REF_FLAG) = ""
      pData(COL_PROCESS.OLD_W_AMT) = ""
      pData(COL_PROCESS.OLD_V_AMT) = ""
      pData(COL_PROCESS.OLD_C_AMT) = ""
      pData(COL_PROCESS.OLD_O_AMT) = ""
      pData(COL_PROCESS.OLD_S_AMT) = ""
      pData(COL_PROCESS.OLD_VAT_AMT) = ""
      
      mCArray_process.Add pData
      mCGridEx_process.Rebind
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CalculateTotInv")
   err.Raise gErrhandler.LastErrNo, "CalculateTotInv", gErrhandler.LastErrMsg
End Sub

Private Sub txtRentYear_Change()
On Error GoTo ErrHandle

Call ClearGrid_SendrentAdj
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRentYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRentYear_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtRentYear)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRentYear_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
