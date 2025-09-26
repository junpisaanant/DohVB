VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSSA18 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7620
   ClientLeft      =   -525
   ClientTop       =   1305
   ClientWidth     =   11880
   LinkTopic       =   "Form3"
   LockControls    =   -1  'True
   ScaleHeight     =   7620
   ScaleWidth      =   11880
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   5700
      TabIndex        =   33
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdAssign 
      Caption         =   "กำหนดสภาพดี"
      Height          =   375
      Left            =   7440
      TabIndex        =   26
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10260
      TabIndex        =   6
      Top             =   7140
      Width           =   1335
   End
   Begin VB.CommandButton cmdAccept 
      Caption         =   "สรุป"
      Height          =   375
      Left            =   60
      TabIndex        =   1
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdExcept 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   1470
      TabIndex        =   2
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   8850
      TabIndex        =   5
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4275
      TabIndex        =   4
      Top             =   6720
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6675
      Left            =   0
      TabIndex        =   8
      Top             =   0
      Width           =   11655
      Begin VB.CommandButton cmdCalen 
         Height          =   300
         Index           =   1
         Left            =   11160
         Style           =   1  'Graphical
         TabIndex        =   30
         TabStop         =   0   'False
         Top             =   315
         Width           =   375
      End
      Begin VB.CommandButton cmdCalen 
         Height          =   300
         Index           =   0
         Left            =   9270
         Style           =   1  'Graphical
         TabIndex        =   27
         TabStop         =   0   'False
         Top             =   322
         Width           =   375
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Enabled         =   0   'False
         Height          =   345
         Left            =   60
         TabIndex        =   17
         Top             =   6240
         Width           =   11565
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   735
            TabIndex        =   18
            TabStop         =   0   'False
            Top             =   0
            Width           =   1995
            _extentx        =   3519
            _extenty        =   556
            backcolor       =   14737632
            borderwidth     =   0
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            locked          =   -1  'True
            maxvalue        =   0
            maxlength       =   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmEMSSA18.frx":0000
         End
         Begin EMS.SmartTextBox txtCreateDate 
            Height          =   315
            Left            =   3435
            TabIndex        =   19
            TabStop         =   0   'False
            Top             =   0
            Width           =   1995
            _extentx        =   3519
            _extenty        =   556
            backcolor       =   14737632
            borderwidth     =   0
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            locked          =   -1  'True
            maxvalue        =   0
            maxlength       =   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmEMSSA18.frx":002C
         End
         Begin EMS.SmartTextBox txtUpdateUser 
            Height          =   315
            Left            =   6315
            TabIndex        =   20
            TabStop         =   0   'False
            Top             =   0
            Width           =   1995
            _extentx        =   3519
            _extenty        =   556
            backcolor       =   14737632
            borderwidth     =   0
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            locked          =   -1  'True
            maxvalue        =   0
            maxlength       =   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmEMSSA18.frx":0058
         End
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9375
            TabIndex        =   21
            TabStop         =   0   'False
            Top             =   0
            Width           =   2025
            _extentx        =   3572
            _extenty        =   556
            backcolor       =   14737632
            borderwidth     =   0
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            locked          =   -1  'True
            maxvalue        =   0
            maxlength       =   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmEMSSA18.frx":0084
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   195
            Left            =   195
            TabIndex        =   25
            Top             =   45
            Width           =   435
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   195
            Left            =   2775
            TabIndex        =   24
            Top             =   45
            Width           =   645
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   195
            Left            =   8415
            TabIndex        =   23
            Top             =   45
            Width           =   885
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   195
            Left            =   5595
            TabIndex        =   22
            Top             =   45
            Width           =   675
         End
      End
      Begin VB.CommandButton cmdFindBudgetYear 
         Caption         =   "..."
         Height          =   300
         Left            =   2220
         TabIndex        =   10
         TabStop         =   0   'False
         Top             =   315
         Width           =   345
      End
      Begin EMS.SmartTextBox txtBudgetYear 
         Height          =   315
         Left            =   1440
         TabIndex        =   0
         Top             =   308
         Width           =   735
         _extentx        =   1296
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         maxvalue        =   0
         maxlength       =   4
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSSA18.frx":00B0
      End
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Left            =   2220
         TabIndex        =   12
         TabStop         =   0   'False
         Top             =   675
         Width           =   3915
         _extentx        =   6906
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         enabled         =   0   'False
         maxvalue        =   0
         maxlength       =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSSA18.frx":00DC
      End
      Begin EMS.SmartTextBox txtOrgCode 
         Height          =   315
         Left            =   1440
         TabIndex        =   14
         TabStop         =   0   'False
         Top             =   675
         Width           =   735
         _extentx        =   1296
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         enabled         =   0   'False
         maxvalue        =   0
         maxlength       =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSSA18.frx":0108
      End
      Begin EMS.SmartTextBox txtAuditDate 
         Height          =   315
         Left            =   5070
         TabIndex        =   15
         TabStop         =   0   'False
         Top             =   315
         Width           =   1065
         _extentx        =   1879
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         enabled         =   0   'False
         maxvalue        =   0
         maxlength       =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   "##/##/####"
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSSA18.frx":0134
      End
      Begin MSMask.MaskEdBox mskEndAuditDate 
         Height          =   300
         Left            =   10080
         TabIndex        =   29
         Top             =   322
         Width           =   990
         _ExtentX        =   1746
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskStartAuditDate 
         Height          =   300
         Left            =   8205
         TabIndex        =   32
         Top             =   315
         Width           =   990
         _ExtentX        =   1746
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtCommittee1Pos 
         Height          =   315
         Left            =   1680
         TabIndex        =   34
         Top             =   5790
         Width           =   2415
         _extentx        =   4260
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         maxvalue        =   0
         maxlength       =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSSA18.frx":0160
      End
      Begin EMS.SmartTextBox txtCommittee2Pos 
         Height          =   315
         Left            =   5280
         TabIndex        =   35
         Top             =   5790
         Width           =   2415
         _extentx        =   4260
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         maxvalue        =   0
         maxlength       =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSSA18.frx":018C
      End
      Begin EMS.SmartTextBox txtCommittee3Pos 
         Height          =   315
         Left            =   8940
         TabIndex        =   36
         Top             =   5790
         Width           =   2415
         _extentx        =   4260
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         maxvalue        =   0
         maxlength       =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSSA18.frx":01B8
      End
      Begin EMS.ComboSelect cboCommittee1 
         Height          =   315
         Left            =   1680
         TabIndex        =   43
         Top             =   5400
         Width           =   2445
         _extentx        =   4313
         _extenty        =   556
         font            =   "frmEMSSA18.frx":01E4
      End
      Begin EMS.ComboSelect cboCommittee2 
         Height          =   315
         Left            =   5280
         TabIndex        =   44
         Top             =   5400
         Width           =   2445
         _extentx        =   4313
         _extenty        =   556
         font            =   "frmEMSSA18.frx":0210
      End
      Begin EMS.ComboSelect cboCommittee3 
         Height          =   315
         Left            =   8940
         TabIndex        =   45
         Top             =   5400
         Width           =   2445
         _extentx        =   4313
         _extenty        =   556
         font            =   "frmEMSSA18.frx":023C
      End
      Begin GridEX20.GridEX grdData 
         Height          =   4215
         Left            =   120
         TabIndex        =   46
         Top             =   1080
         Width           =   11415
         _ExtentX        =   20135
         _ExtentY        =   7435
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
         IntProp7        =   0
         ColumnsCount    =   9
         Column(1)       =   "frmEMSSA18.frx":0268
         Column(2)       =   "frmEMSSA18.frx":03D0
         Column(3)       =   "frmEMSSA18.frx":0528
         Column(4)       =   "frmEMSSA18.frx":0654
         Column(5)       =   "frmEMSSA18.frx":07A8
         Column(6)       =   "frmEMSSA18.frx":0918
         Column(7)       =   "frmEMSSA18.frx":0A38
         Column(8)       =   "frmEMSSA18.frx":0B60
         Column(9)       =   "frmEMSSA18.frx":0C88
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmEMSSA18.frx":0DBC
         FormatStyle(2)  =   "frmEMSSA18.frx":0F18
         FormatStyle(3)  =   "frmEMSSA18.frx":0FC8
         FormatStyle(4)  =   "frmEMSSA18.frx":107C
         FormatStyle(5)  =   "frmEMSSA18.frx":1154
         FormatStyle(6)  =   "frmEMSSA18.frx":120C
         ImageCount      =   0
         PrinterProperties=   "frmEMSSA18.frx":12EC
      End
      Begin VB.Label lblCommittee3Pos 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ตำแหน่ง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   8265
         TabIndex        =   42
         Top             =   5820
         Width           =   600
      End
      Begin VB.Label lblCommittee2Pos 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ตำแหน่ง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   4620
         TabIndex        =   41
         Top             =   5820
         Width           =   600
      End
      Begin VB.Label lblCommittee1Pos 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ตำแหน่ง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   975
         TabIndex        =   40
         Top             =   5820
         Width           =   600
      End
      Begin VB.Label lblCommittee3Name 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "กรรมการ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   8205
         TabIndex        =   39
         Top             =   5460
         Width           =   660
      End
      Begin VB.Label lblCommittee2Name 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "กรรมการ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   4560
         TabIndex        =   38
         Top             =   5460
         Width           =   660
      End
      Begin VB.Label lblCommittee1Name 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ประธานกรรมการ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   360
         TabIndex        =   37
         Top             =   5460
         Width           =   1215
      End
      Begin VB.Label lblEndAuditDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   9780
         TabIndex        =   31
         Top             =   375
         Width           =   180
      End
      Begin VB.Label lblStartAuditDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เริ่มทำการตรวจสอบวันที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   6420
         TabIndex        =   28
         Top             =   375
         Width           =   1695
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เมื่อวันที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   4380
         TabIndex        =   16
         Top             =   345
         Width           =   585
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "รหัสหน่วยงาน"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   360
         TabIndex        =   11
         Top             =   705
         Width           =   975
      End
      Begin VB.Label lblBudgetYear 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ปีงบประมาณ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   465
         TabIndex        =   9
         Top             =   345
         Width           =   870
      End
   End
   Begin EMS.SmartTextBox SmartTextBox3 
      Height          =   315
      Left            =   2580
      TabIndex        =   13
      Top             =   5220
      Width           =   735
      _extentx        =   1296
      _extenty        =   556
      borderstyle     =   0
      bordercolor     =   0
      disableforecolor=   0
      inputstyle      =   1
      maxvalue        =   999999
      maxlength       =   0
      scrollbars      =   0
      tabonenter      =   0   'False
      text            =   ""
      id              =   ""
      fixlength       =   0
      textfont        =   "frmEMSSA18.frx":14C4
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10260
      TabIndex        =   7
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   2880
      TabIndex        =   3
      Top             =   6720
      Width           =   1335
   End
   Begin VB.Image ImgBorderRight 
      Height          =   8250
      Left            =   11940
      Top             =   360
      Width           =   75
   End
End
Attribute VB_Name = "frmEMSSA18"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private mcArray As CgrdArray
Private mCGridEx As CGridEX

Private Const MODULE_NAME As String = "frmEMSSA18"
Private Const TITLE_NAME As String = "ตรวจสอบวัสดุสำนักงานประจำปี"
Private Const SCREEN_ID As String = "EMSSA18"

Private Const CONST_START_AUDIT_DATE As Integer = 0
Private Const CONST_END_AUDIT_DATE As Integer = 1

Private mTmp As String

Private bUserEditGrid As Boolean
Private frmPrev As frmPreview

Public Event UnloadForm()

Private Enum GCOL
   C_ORDER = 0
   C_OFFICE_MAT_TYPE_NAME
   C_OFFICE_MAT_CODE
   C_OFFICE_MAT_NAME
   
   C_REMAIN_QTY
   C_PRICE
   C_TOT_PRICE
   
   C_UNIT_SHORT_NAME
   
   C_STATUS_A
   C_STATUS_B
   C_STATUS_C
   C_STATUS_D
   C_STATUS_E
   C_STATUS_F
   C_REMARK
   
   C_BAL_FORWARD
   C_REC_QTY
   C_PAY_QTY
   
   C_OFFICE_MAT_TYPE_CODE

   C_UNIT_CODE
   
   C_OFFICE_MAT_AUDIT_D_ID
   C_OFFICE_MAT_TYPE_ID
   C_OFFICE_MAT_ID
   C_UNIT_ID
   
   C_COUNT
End Enum

Private iMode As Enum_ScrMode

Private mMatAuditID As String
Private mBudgetYear As String

'------------------------------------ FUNCTION ------------------------------------

Private Sub InitGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEx = New CGridEX
Set mcArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 3, jgexAlignCenter) 'CONST_NO
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทพัสดุ", 6, jgexAlignLeft) 'CONST_PART_CODE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขพัสดุ", 6, jgexAlignLeft) 'CONST_QUANTITY
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อพัสดุ", 6, jgexAlignLeft) 'CONST_UNIT_SHORT_NAME

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "คงเหลือ", 4, jgexAlignRight) 'CONST_MAKE_CODE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาต่อหน่วย", 5, jgexAlignRight) 'CONST_PART_TYPE_CODE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคารวม", 5, jgexAlignRight) 'CONST_PRICE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยนับ", 5, jgexAlignCenter) 'CONST_PART_ID
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สภาพดี", 5, jgexAlignRight)  'CONST_MAKE_ID
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditTextBox, "สภาพชำรุด", 5, jgexAlignRight) 'CONST_MAKE_NAME
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditTextBox, "เสื่อมคุณภาพ", 5, jgexAlignRight) 'CONST_UNIT_ID
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditTextBox, "สูญไป", 5, jgexAlignRight) 'CONST_UNIT_CODE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditTextBox, "เก็บไว้นาน" & vbCrLf & "ไม่นำไปใช้งาน", 12, jgexAlignRight) 'CONST_PART_TYPE_ID
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditTextBox, "หมดความจำเป็น" & vbCrLf & "ต้องใช้ในราชการ", 12, jgexAlignRight) 'CONST_PART_TYPE_NAME

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditTextBox, "ความเห็นของ" & vbCrLf & "คณะกรรมการฯ", 12, jgexAlignLeft) 'CONST_PART_TYPE_NAME

   m_TotalWidth = 40

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mcArray.init(GCOL.C_COUNT)
   Call mCGridEx.InitObject(grdData, mcArray, , False)

   mCGridEx.AutoSortColumn = True
   mCGridEx.NotColumnResize = True
   
   mCGridEx.ColumnFormat(GCOL.C_REMAIN_QTY + 1) = cfNumber
   mCGridEx.ColumnFormat(GCOL.C_PRICE + 1) = cfNumberFloat
   mCGridEx.ColumnFormat(GCOL.C_TOT_PRICE + 1) = cfNumberFloat
   
   mCGridEx.ColumnFormat(GCOL.C_STATUS_A + 1) = cfNumber
   mCGridEx.ColumnFormat(GCOL.C_STATUS_B + 1) = cfNumber
   mCGridEx.ColumnFormat(GCOL.C_STATUS_C + 1) = cfNumber
   mCGridEx.ColumnFormat(GCOL.C_STATUS_D + 1) = cfNumber
   mCGridEx.ColumnFormat(GCOL.C_STATUS_E + 1) = cfNumber
   mCGridEx.ColumnFormat(GCOL.C_STATUS_F + 1) = cfNumber
   
   mCGridEx.ColumnFormat(GCOL.C_REMARK + 1) = cfNone
   mCGridEx.Grid.Columns(GCOL.C_REMARK + 1).MaxLength = 250
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GridInit")
   Err.Raise gErrhandler.LastErrNo, "GridInit", gErrhandler.LastErrMsg
End Sub

Private Sub InitCtrlProperty()
On Error GoTo ErrHandle
Dim i As Integer

   Call SetSmartTextBoxProperty(txtBudgetYear, i, , eNumberOnly, gMaxLengthBudgetYear, Align_Center)
   Call SetCtrlProperty(cmdFindBudgetYear, i)
   
   Call SetSmartTextBoxProperty(txtAuditDate, i, True, , , Align_Center)
   
   Call SetCtrlProperty(mskStartAuditDate, i)
   Call SetCtrlProperty(cmdCalen(CONST_START_AUDIT_DATE), i)
   
   Call SetCtrlProperty(mskEndAuditDate, i)
   Call SetCtrlProperty(cmdCalen(CONST_END_AUDIT_DATE), i)
   
   Call SetSmartTextBoxProperty(txtOrgCode, i, True)
   Call SetSmartTextBoxProperty(txtOrgName, i, True)
   
   Call SetCtrlProperty(grdData, i)
   
   Call SetCtrlProperty(cboCommittee1, i)
   Call SetSmartTextBoxProperty(txtCommittee1Pos, i, , , gMaxLengthName50)
   
   Call SetCtrlProperty(cboCommittee2, i)
   Call SetSmartTextBoxProperty(txtCommittee2Pos, i, , , gMaxLengthName50)
   
   Call SetCtrlProperty(cboCommittee3, i)
   Call SetSmartTextBoxProperty(txtCommittee3Pos, i, , , gMaxLengthName50)
   
   Call SetCtrlProperty(cmdAccept, i)
   Call SetCtrlProperty(cmdExcept, i)
   Call SetCtrlProperty(cmdEdit, i)
   Call SetCtrlProperty(cmdSearch, i)
   Call SetCtrlProperty(cmdPrint, i)
   Call SetCtrlProperty(cmdAssign, i)
   Call SetCtrlProperty(cmdSave, i)
   Call SetCtrlProperty(cmdCancel, i)
   Call SetCtrlProperty(cmdExit, i)
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitCtrlProperty")
   Err.Raise gErrhandler.LastErrNo, "InitCtrlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle

   If mcArray.ItemCount = 0 Then GoTo BEFORE_EXIT
   
   mcArray.Clear
   mCGridEx.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Sub ClearScreen(Optional ExceptBudgetYear As Boolean)
On Error GoTo ErrHandle

   If Not ExceptBudgetYear Then
      txtBudgetYear.Text = ""
   End If
   
   mMatAuditID = ""
   
   txtAuditDate.Text = ""
   
   mskStartAuditDate.Text = gConstMskDate
   mskEndAuditDate.Text = gConstMskDate
   
   ClearGrid
   
   cboCommittee1.Text = ""
   cboCommittee2.Text = ""
   cboCommittee3.Text = ""
   
   txtCommittee1Pos.Text = ""
   txtCommittee2Pos.Text = ""
   txtCommittee3Pos.Text = ""

   txtCreateUser.Text = ""
   txtCreateDate.Text = ""
   
   txtUpdateUser.Text = ""
   txtUpdateDate.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearScreen")
   Err.Raise gErrhandler.LastErrNo, "ClearScreen", gErrhandler.LastErrMsg
End Sub

Private Sub SetMode_EX(ScrMode As Enum_ScrMode)
On Error GoTo ErrHandle

   Select Case ScrMode
      Case Initial
         cmdEdit.Visible = False: cmdEdit.Enabled = False
         cmdSearch.Visible = True: cmdSearch.Enabled = cBoolTag(cmdSearch.tag)
         cmdPrint.Visible = False: cmdPrint.Enabled = False
         
         cmdSave.Visible = False: cmdSave.Enabled = False
         cmdCancel.Visible = False: cmdCancel.Enabled = False
         cmdExit.Visible = True: cmdExit.Enabled = True
         
      Case Ready
         If Not mMatAuditID = "" Then
            cmdEdit.Visible = True: cmdEdit.Enabled = cBoolTag(cmdEdit.tag)
            cmdSearch.Visible = True: cmdSearch.Enabled = cBoolTag(cmdSearch.tag)
            cmdPrint.Visible = True: cmdPrint.Enabled = cBoolTag(cmdPrint.tag)
         Else
            cmdEdit.Visible = False: cmdEdit.Enabled = False
            cmdSearch.Visible = False: cmdSearch.Enabled = False
            cmdPrint.Visible = False: cmdPrint.Enabled = False
         End If
         
         cmdSave.Visible = False: cmdSave.Enabled = False
         cmdCancel.Visible = False: cmdCancel.Enabled = False
         cmdExit.Visible = True: cmdExit.Enabled = True
         
      Case Accept
      
         cmdEdit.Visible = False: cmdEdit.Enabled = False
         cmdSearch.Visible = False: cmdSearch.Enabled = False
         cmdPrint.Visible = False: cmdPrint.Enabled = False
         
         cmdSave.Visible = True: cmdSave.Enabled = True
         cmdCancel.Visible = True: cmdCancel.Enabled = True
         cmdExit.Visible = False: cmdExit.Enabled = False
      
      Case Edit
      
         cmdEdit.Visible = True: cmdEdit.Enabled = False
         cmdSearch.Visible = False: cmdSearch.Enabled = False
         cmdPrint.Visible = False: cmdPrint.Enabled = False
         
         cmdSave.Visible = True: cmdSave.Enabled = True
         cmdCancel.Visible = True: cmdCancel.Enabled = True
         cmdExit.Visible = False: cmdExit.Enabled = False

   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetMode_EX")
   Err.Raise gErrhandler.LastErrNo, "SetMode_EX", gErrhandler.LastErrMsg
End Sub

Private Sub SetLocalMode(ScrMode As Enum_ScrMode)
On Error GoTo ErrHandle

   Select Case ScrMode
      Case Initial
         txtBudgetYear.Enabled = True
         cmdFindBudgetYear.Enabled = cBoolTag(cmdSearch.tag)
         
         mskStartAuditDate.Enabled = False
         cmdCalen(0).Enabled = False
         
         mskEndAuditDate.Enabled = False
         cmdCalen(1).Enabled = False
      
         grdData.Enabled = False
         grdData.AllowEdit = False
         
         cboCommittee1.Enabled = False
         txtCommittee1Pos.Enabled = False
         
         cboCommittee2.Enabled = False
         txtCommittee2Pos.Enabled = False
         
         cboCommittee3.Enabled = False
         txtCommittee3Pos.Enabled = False
      
         cmdAssign.Visible = False: cmdAssign.Enabled = False
      
         cmdAccept.Visible = False: cmdAccept.Enabled = False
         cmdExcept.Visible = False: cmdExcept.Enabled = False
         cmdAssign.Visible = False: cmdAssign.Enabled = False
         
         mLock.UnlockUI
         If txtBudgetYear.Visible And txtBudgetYear.Enabled Then
            txtBudgetYear.SetFocus
         End If

      Case Ready
         txtBudgetYear.Enabled = True
         cmdFindBudgetYear.Enabled = cBoolTag(cmdSearch.tag)

         mskStartAuditDate.Enabled = False
         cmdCalen(0).Enabled = False

         mskEndAuditDate.Enabled = False
         cmdCalen(1).Enabled = False
         
         grdData.Enabled = True
         grdData.AllowEdit = False
         
         cboCommittee1.Enabled = False
         txtCommittee1Pos.Enabled = False
         
         cboCommittee2.Enabled = False
         txtCommittee2Pos.Enabled = False
         
         cboCommittee3.Enabled = False
         txtCommittee3Pos.Enabled = False
         
         If Not mMatAuditID = "" Then
            cmdAccept.Visible = False: cmdAccept.Enabled = False
            cmdExcept.Visible = True: cmdExcept.Enabled = cBoolTag(cmdExcept.tag)
         Else
            cmdEdit.Visible = False: cmdEdit.Enabled = False
            cmdPrint.Visible = False: cmdPrint.Enabled = False
         
            cmdAccept.Visible = True: cmdAccept.Enabled = cBoolTag(cmdAccept.tag)
            cmdExcept.Visible = False: cmdExcept.Enabled = False
         End If
         
         cmdAssign.Visible = False: cmdAssign.Enabled = False
         
         mLock.UnlockUI
         If txtBudgetYear.Visible And txtBudgetYear.Enabled Then
            txtBudgetYear.SetFocus
         End If
      
      Case Add
         txtBudgetYear.Enabled = True
         cmdFindBudgetYear.Enabled = cBoolTag(cmdSearch.tag)
         
         mskStartAuditDate.Enabled = True
         cmdCalen(0).Enabled = True

         mskEndAuditDate.Enabled = True
         cmdCalen(1).Enabled = True
         
         grdData.Enabled = True
         grdData.AllowEdit = False
         
         cboCommittee1.Enabled = True
         txtCommittee1Pos.Enabled = True
         
         cboCommittee2.Enabled = True
         txtCommittee2Pos.Enabled = True
         
         cboCommittee3.Enabled = True
         txtCommittee3Pos.Enabled = True
         
         cmdAccept.Visible = True: cmdAccept.Enabled = cBoolTag(cmdAccept.tag)
         cmdExcept.Visible = False: cmdExcept.Enabled = False
         cmdAssign.Visible = False: cmdAssign.Enabled = False
         
      Case Edit
         txtBudgetYear.Enabled = False
         cmdFindBudgetYear.Enabled = False

         mskStartAuditDate.Enabled = True
         cmdCalen(0).Enabled = True

         mskEndAuditDate.Enabled = True
         cmdCalen(1).Enabled = True
         
         grdData.Enabled = True
         grdData.AllowEdit = True
         Call setGridForEdit

         cboCommittee1.Enabled = True
         txtCommittee1Pos.Enabled = True
         
         cboCommittee2.Enabled = True
         txtCommittee2Pos.Enabled = True
         
         cboCommittee3.Enabled = True
         txtCommittee3Pos.Enabled = True
       
         cmdAccept.Visible = False: cmdAccept.Enabled = False
         cmdExcept.Visible = True: cmdExcept.Enabled = False
         cmdAssign.Visible = True: cmdAssign.Enabled = cBoolTag(cmdAssign.tag)

      Case Accept
         txtBudgetYear.Enabled = False
         cmdFindBudgetYear.Enabled = False
         
         mskStartAuditDate.Enabled = True
         cmdCalen(0).Enabled = True

         mskEndAuditDate.Enabled = True
         cmdCalen(1).Enabled = True
         
         grdData.Enabled = True
         grdData.AllowEdit = False
         
         cboCommittee1.Enabled = True
         txtCommittee1Pos.Enabled = True
         
         cboCommittee2.Enabled = True
         txtCommittee2Pos.Enabled = True
         
         cboCommittee3.Enabled = True
         txtCommittee3Pos.Enabled = True
      
'         cmdSave.Visible = True: cmdSave.Enabled = True
'         cmdCancel.Visible = True: cmdCancel.Enabled = True
'         cmdExit.Visible = False: cmdExit.Enabled = False
'         cmdSearch.Visible = False: cmdSearch.Enabled = False
         
         cmdAccept.Visible = True: cmdAccept.Enabled = False
         cmdExcept.Visible = False: cmdExcept.Enabled = False
         cmdAssign.Visible = False: cmdAssign.Enabled = False
         
         mLock.UnlockUI
         cmdSave.SetFocus
         
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Sub DoSearchJob()
On Error GoTo ErrHandle
Dim frm As frmEMSSA49
Set frm = New frmEMSSA49

   Load frm
   frm.Show vbModal
   
   If frm.P_SELECTED Then
      mMatAuditID = frm.P_OFFICE_MAT_AUDIT_ID
      mBudgetYear = frm.P_BUDGET_YEAR
      
      txtBudgetYear.Text = mBudgetYear
   
   Else
      GoTo BEFORE_EXIT
   
   End If
   
   If Not GetData Then GoTo BEFORE_EXIT
   
   iMode = Ready
   Call SetMode_EX(iMode)
   Call SetLocalMode(iMode)
   
BEFORE_EXIT:
   Unload frm
   Set frm = Nothing
   Exit Sub
ErrHandle:
   Unload frm
   Set frm = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "DoSearchJob")
   Err.Raise gErrhandler.LastErrNo, "DoSearchJob", gErrhandler.LastErrMsg
End Sub

'------------------------------- TRANSACTION FUNCTION EVENT -------------------------------

Private Function InsertData() As Boolean
On Error GoTo ErrHandle
Dim lngSin As Long
Dim lngSout As Long
Dim sServiceName As String

InsertData = False

   sServiceName = "E10_InsYearAudit"

   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_YEAR", Trim$(txtBudgetYear.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "AUDIT_START_DATE", DateDMY2YMD(mskStartAuditDate.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "AUDIT_END_DATE", DateDMY2YMD(mskEndAuditDate.Text)) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "COMMITTEE1_NAME", cboCommittee1.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "COMMITTEE1_POS", Trim$(txtCommittee1Pos.Text)) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "COMMITTEE2_NAME", cboCommittee2.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "COMMITTEE2_POS", Trim$(txtCommittee2Pos.Text)) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, lngSin, "COMMITTEE3_NAME", cboCommittee3.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "COMMITTEE3_POS", Trim$(txtCommittee3Pos.Text)) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Add_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   
   mMatAuditID = SASDGetValue(gSaSc, lngSout, "OFFICE_MAT_AUDIT_ID")

InsertData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "InsertData")
   Err.Raise gErrhandler.LastErrNo, "InsertData", gErrhandler.LastErrMsg
End Function

Private Function UpdateData() As Boolean
On Error GoTo ErrHandle
Dim lngSin As Long
Dim lngSout As Long
Dim sServiceName As String

Dim RecCount As String
Dim i As Integer
 
 UpdateData = False
 
   sServiceName = "E10_UpdYearAudit"
   RecCount = mcArray.ItemCount

   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_YEAR", Trim$(txtBudgetYear.Text)) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "OFFICE_MAT_AUDIT_ID", mMatAuditID) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, lngSin, "AUDIT_START_DATE", DateDMY2YMD(mskStartAuditDate.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "AUDIT_END_DATE", DateDMY2YMD(mskEndAuditDate.Text)) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "COMMITTEE1_NAME", cboCommittee1.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "COMMITTEE1_POS", Trim$(txtCommittee1Pos.Text)) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "COMMITTEE2_NAME", cboCommittee2.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "COMMITTEE2_POS", Trim$(txtCommittee2Pos.Text)) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, lngSin, "COMMITTEE3_NAME", cboCommittee3.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "COMMITTEE3_POS", Trim$(txtCommittee3Pos.Text)) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, lngSin, "REC_COUNT", RecCount) Then GoTo BEFORE_EXIT
   
   For i = 1 To mcArray.ItemCount
      If Not SASDAddVar_Array(gSaSc, lngSin, "OFFICE_MAT_AUDIT_D_ID", mcArray(i, GCOL.C_OFFICE_MAT_AUDIT_D_ID), i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, lngSin, "STATUS_A", UnFormat_Number(mcArray(i, GCOL.C_STATUS_A), 0), i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, lngSin, "STATUS_B", UnFormat_Number(mcArray(i, GCOL.C_STATUS_B), 0), i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, lngSin, "STATUS_C", UnFormat_Number(mcArray(i, GCOL.C_STATUS_C), 0), i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, lngSin, "STATUS_D", UnFormat_Number(mcArray(i, GCOL.C_STATUS_D), 0), i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, lngSin, "STATUS_E", UnFormat_Number(mcArray(i, GCOL.C_STATUS_E), 0), i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, lngSin, "STATUS_F", UnFormat_Number(mcArray(i, GCOL.C_STATUS_F), 0), i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, lngSin, "REMARK", mcArray(i, GCOL.C_REMARK), i - 1) Then GoTo BEFORE_EXIT
   Next i
   
   If Not CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Add_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSaSc, lngSout) Then GoTo BEFORE_EXIT

UpdateData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateData")
   Err.Raise gErrhandler.LastErrNo, "UpdateData", gErrhandler.LastErrMsg
End Function

Private Function DeleteData() As Boolean
On Error GoTo ErrHandle
Dim lngSin As Long
Dim lngSout As Long
Dim sServiceName As String

DeleteData = False

   sServiceName = "E10_DelYearAudit"

   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, lngSin, "OFFICE_MAT_AUDIT_ID", mMatAuditID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Add_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Delete(gSaSc, lngSout) Then GoTo BEFORE_EXIT

DeleteData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   Err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function

Private Function GetData() As Boolean
On Error GoTo ErrHandle
Dim lngSout As Long
Dim lngSin As Long
Dim lngSRetCode As Long
Dim lngRetCode As String
Dim pMsgDetail As String
Dim sServiceName As String

Dim sTmpDate As String

Dim RowCount As Long
Dim i As Long
Dim pData() As String
Dim cls As clsPipeData

GetData = False

   mcArray.Clear

   sServiceName = "E10_GetYearAudit"

   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_YEAR", Trim$(txtBudgetYear.Text)) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
'----------------------------------------- DATA NOT FOUND -----------------------------------------

   lngRetCode = SASDGetValue(gSaSc, lngSout, "RET_CODE")
   If lngRetCode = RET_DATA_NOT_FOUND Then
      pMsgDetail = lblBudgetYear.Caption & " " & txtBudgetYear.Text & _
                   vbNewLine & vbNewLine & _
                   "กรุณาจัดทำการสรุปวัสดุประจำงวดก่อน หรือ เปลี่ยน " & lblBudgetYear.Caption & _
                   " หรือ เปลี่ยนปีงบประมาณของการตรวจสอบวัสดุสำนักงานประจำปี"
   Else
      pMsgDetail = ""
   End If
   
   If Not SASDShow_Return_Get(gSaSc, lngSout, lngSRetCode, , , pMsgDetail) Then
   
      iMode = Ready
      Call SetMode_EX(iMode)
      Call SetLocalMode(iMode)
      
      GoTo BEFORE_EXIT
   End If
   
'----------------------------------------- -------------- -----------------------------------------

   RowCount = val(SASDGetValue(gSaSc, lngSout, ROW_COUNT))
   
   mMatAuditID = SASDGetValue(gSaSc, lngSout, "OFFICE_MAT_AUDIT_ID")
   txtOrgCode.Text = SASDGetValue(gSaSc, lngSout, "ORG_CODE") & "-" & SASDGetValue(gSaSc, lngSout, "ORG_SUBCODE")
   txtOrgName.Text = SASDGetValue(gSaSc, lngSout, "ORG_NAME")
   txtBudgetYear.Text = SASDGetValue(gSaSc, lngSout, "BUDGET_YEAR")
   sTmpDate = ThaiDate(SASDGetValue(gSaSc, lngSout, "AUDIT_START_DATE"))
   mskStartAuditDate.Text = IIf(sTmpDate = "", gConstMskDate, sTmpDate)
   sTmpDate = ThaiDate(SASDGetValue(gSaSc, lngSout, "AUDIT_END_DATE"))
   mskEndAuditDate.Text = IIf(sTmpDate = "", gConstMskDate, sTmpDate)
    
   cboCommittee1.Text = SASDGetValue(gSaSc, lngSout, "COMMITTEE1_NAME")
   txtCommittee1Pos.Text = SASDGetValue(gSaSc, lngSout, "COMMITTEE1_POS")
   cboCommittee2.Text = SASDGetValue(gSaSc, lngSout, "COMMITTEE2_NAME")
   txtCommittee2Pos.Text = SASDGetValue(gSaSc, lngSout, "COMMITTEE2_POS")
   cboCommittee3.Text = SASDGetValue(gSaSc, lngSout, "COMMITTEE3_NAME")
   txtCommittee3Pos.Text = SASDGetValue(gSaSc, lngSout, "COMMITTEE3_POS")
   
   txtAuditDate.Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "CREATE_DATETIME"), True)
   
   txtCreateUser.Text = SASDGetValue(gSaSc, lngSout, "CREATE_USER")
   txtCreateDate.Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "CREATE_DATETIME"))
   txtUpdateUser.Text = SASDGetValue(gSaSc, lngSout, "UPDATE_USER")
   txtUpdateDate.Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "UPDATE_DATETIME"))

   ReDim pData(GCOL.C_COUNT) As String
   Set cls = New clsPipeData
   
   If RowCount > 0 Then
   
      With cls
      
         Call .init(gSaSc, ColumnPipe, RowCount, GCOL.C_COUNT, lngSout)
         
         Call .SetValue(GCOL.C_OFFICE_MAT_TYPE_CODE, "OFFICE_MAT_TYPE_CODE")
         Call .SetValue(GCOL.C_OFFICE_MAT_TYPE_NAME, "OFFICE_MAT_TYPE_NAME")
         Call .SetValue(GCOL.C_OFFICE_MAT_CODE, "OFFICE_MAT_CODE")
         Call .SetValue(GCOL.C_OFFICE_MAT_NAME, "OFFICE_MAT_NAME")
         Call .SetValue(GCOL.C_UNIT_CODE, "UNIT_CODE")
         Call .SetValue(GCOL.C_UNIT_SHORT_NAME, "UNIT_SHORT_NAME")
         Call .SetValue(GCOL.C_BAL_FORWARD, "BAL_FORWARD")
         Call .SetValue(GCOL.C_REC_QTY, "REC_QTY")
         Call .SetValue(GCOL.C_PAY_QTY, "PAY_QTY")
         Call .SetValue(GCOL.C_REMAIN_QTY, "REMAIN_QTY")
         Call .SetValue(GCOL.C_PRICE, "PRICE")
         Call .SetValue(GCOL.C_TOT_PRICE, "TOT_PRICE")
         Call .SetValue(GCOL.C_STATUS_A, "STATUS_A")
         Call .SetValue(GCOL.C_STATUS_B, "STATUS_B")
         Call .SetValue(GCOL.C_STATUS_C, "STATUS_C")
         Call .SetValue(GCOL.C_STATUS_D, "STATUS_D")
         Call .SetValue(GCOL.C_STATUS_E, "STATUS_E")
         Call .SetValue(GCOL.C_STATUS_F, "STATUS_F")
         Call .SetValue(GCOL.C_REMARK, "REMARK")
         Call .SetValue(GCOL.C_OFFICE_MAT_AUDIT_D_ID, "OFFICE_MAT_AUDIT_D_ID")
         Call .SetValue(GCOL.C_OFFICE_MAT_TYPE_ID, "OFFICE_MAT_TYPE_ID")
         Call .SetValue(GCOL.C_OFFICE_MAT_ID, "OFFICE_MAT_ID")
         Call .SetValue(GCOL.C_UNIT_ID, "UNIT_ID")
   
         For i = 0 To RowCount - 1
            
            pData(GCOL.C_ORDER) = i + 1
            pData(GCOL.C_OFFICE_MAT_TYPE_CODE) = .GetValue(GCOL.C_OFFICE_MAT_TYPE_CODE)
            pData(GCOL.C_OFFICE_MAT_TYPE_NAME) = .GetValue(GCOL.C_OFFICE_MAT_TYPE_NAME)
            pData(GCOL.C_OFFICE_MAT_CODE) = .GetValue(GCOL.C_OFFICE_MAT_CODE)
            pData(GCOL.C_OFFICE_MAT_NAME) = .GetValue(GCOL.C_OFFICE_MAT_NAME)
            pData(GCOL.C_UNIT_CODE) = .GetValue(GCOL.C_UNIT_CODE)
            pData(GCOL.C_UNIT_SHORT_NAME) = .GetValue(GCOL.C_UNIT_SHORT_NAME)
            pData(GCOL.C_BAL_FORWARD) = .GetValue(GCOL.C_BAL_FORWARD)
            pData(GCOL.C_REC_QTY) = .GetValue(GCOL.C_REC_QTY)
            pData(GCOL.C_PAY_QTY) = .GetValue(GCOL.C_PAY_QTY)
            pData(GCOL.C_REMAIN_QTY) = .GetValue(GCOL.C_REMAIN_QTY)
            pData(GCOL.C_PRICE) = .GetValue(GCOL.C_PRICE)
            pData(GCOL.C_TOT_PRICE) = .GetValue(GCOL.C_TOT_PRICE)
            pData(GCOL.C_STATUS_A) = .GetValue(GCOL.C_STATUS_A)
            pData(GCOL.C_STATUS_B) = .GetValue(GCOL.C_STATUS_B)
            pData(GCOL.C_STATUS_C) = .GetValue(GCOL.C_STATUS_C)
            pData(GCOL.C_STATUS_D) = .GetValue(GCOL.C_STATUS_D)
            pData(GCOL.C_STATUS_E) = .GetValue(GCOL.C_STATUS_E)
            pData(GCOL.C_STATUS_F) = .GetValue(GCOL.C_STATUS_F)
            pData(GCOL.C_REMARK) = .GetValue(GCOL.C_REMARK)
            pData(GCOL.C_OFFICE_MAT_AUDIT_D_ID) = .GetValue(GCOL.C_OFFICE_MAT_AUDIT_D_ID)
            pData(GCOL.C_OFFICE_MAT_TYPE_ID) = .GetValue(GCOL.C_OFFICE_MAT_TYPE_ID)
            pData(GCOL.C_OFFICE_MAT_ID) = .GetValue(GCOL.C_OFFICE_MAT_ID)
            pData(GCOL.C_UNIT_ID) = .GetValue(GCOL.C_UNIT_ID)
   
            mcArray.Add pData
         Next i
         
      End With
      
   End If
   
   mCGridEx.Rebind
   
   Set cls = Nothing

GetData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function

Private Function OfficeMatYearAudit() As Boolean
On Error GoTo ErrHandle
Dim lngSin As Long
Dim lngSout As Long
Dim sServiceName As String

Dim RowCount As Long
Dim i As Long
Dim pData() As String
Dim cls As clsPipeData

OfficeMatYearAudit = False

   sServiceName = "E10_OfficeMatYearAudit"

   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_YEAR", Trim$(txtBudgetYear.Text)) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT

   RowCount = val(SASDGetValue(gSaSc, lngSout, ROW_COUNT))
   
   ReDim pData(GCOL.C_COUNT) As String
   Set cls = New clsPipeData
   
   If RowCount > 0 Then
   
      With cls
      
         Call .init(gSaSc, ColumnPipe, RowCount, GCOL.C_COUNT, lngSout)
         
         Call .SetValue(GCOL.C_OFFICE_MAT_TYPE_CODE, "OFFICE_MAT_TYPE_CODE")
         Call .SetValue(GCOL.C_OFFICE_MAT_TYPE_NAME, "OFFICE_MAT_TYPE_NAME")
         Call .SetValue(GCOL.C_OFFICE_MAT_CODE, "OFFICE_MAT_CODE")
         Call .SetValue(GCOL.C_OFFICE_MAT_NAME, "OFFICE_MAT_NAME")
         Call .SetValue(GCOL.C_UNIT_CODE, "UNIT_CODE")
         Call .SetValue(GCOL.C_UNIT_SHORT_NAME, "UNIT_SHORT_NAME")
         Call .SetValue(GCOL.C_BAL_FORWARD, "BAL_FORWARD")
         Call .SetValue(GCOL.C_REC_QTY, "REC_QTY")
         Call .SetValue(GCOL.C_PAY_QTY, "PAY_QTY")
         Call .SetValue(GCOL.C_REMAIN_QTY, "REMAIN_QTY")
         Call .SetValue(GCOL.C_PRICE, "PRICE")
         Call .SetValue(GCOL.C_TOT_PRICE, "TOT_PRICE")
         Call .SetValue(GCOL.C_STATUS_A, "STATUS_A")
         Call .SetValue(GCOL.C_STATUS_B, "STATUS_B")
         Call .SetValue(GCOL.C_STATUS_C, "STATUS_C")
         Call .SetValue(GCOL.C_STATUS_D, "STATUS_D")
         Call .SetValue(GCOL.C_STATUS_E, "STATUS_E")
         Call .SetValue(GCOL.C_STATUS_F, "STATUS_F")
         Call .SetValue(GCOL.C_REMARK, "REMARK")
         Call .SetValue(GCOL.C_OFFICE_MAT_AUDIT_D_ID, "OFFICE_MAT_AUDIT_D_ID")
         Call .SetValue(GCOL.C_OFFICE_MAT_TYPE_ID, "OFFICE_MAT_TYPE_ID")
         Call .SetValue(GCOL.C_OFFICE_MAT_ID, "OFFICE_MAT_ID")
         Call .SetValue(GCOL.C_UNIT_ID, "UNIT_ID")
   
         For i = 0 To RowCount - 1
         
            pData(GCOL.C_ORDER) = i + 1
   
            pData(GCOL.C_OFFICE_MAT_TYPE_CODE) = .GetValue(GCOL.C_OFFICE_MAT_TYPE_CODE)
            pData(GCOL.C_OFFICE_MAT_TYPE_NAME) = .GetValue(GCOL.C_OFFICE_MAT_TYPE_NAME)
            pData(GCOL.C_OFFICE_MAT_CODE) = .GetValue(GCOL.C_OFFICE_MAT_CODE)
            pData(GCOL.C_OFFICE_MAT_NAME) = .GetValue(GCOL.C_OFFICE_MAT_NAME)
            pData(GCOL.C_UNIT_CODE) = .GetValue(GCOL.C_UNIT_CODE)
            pData(GCOL.C_UNIT_SHORT_NAME) = .GetValue(GCOL.C_UNIT_SHORT_NAME)
            pData(GCOL.C_BAL_FORWARD) = .GetValue(GCOL.C_BAL_FORWARD)
            pData(GCOL.C_REC_QTY) = .GetValue(GCOL.C_REC_QTY)
            pData(GCOL.C_PAY_QTY) = .GetValue(GCOL.C_PAY_QTY)
            pData(GCOL.C_REMAIN_QTY) = .GetValue(GCOL.C_REMAIN_QTY)
            pData(GCOL.C_PRICE) = .GetValue(GCOL.C_PRICE)
            pData(GCOL.C_TOT_PRICE) = .GetValue(GCOL.C_TOT_PRICE)
            pData(GCOL.C_STATUS_A) = .GetValue(GCOL.C_STATUS_A)
            pData(GCOL.C_STATUS_B) = .GetValue(GCOL.C_STATUS_B)
            pData(GCOL.C_STATUS_C) = .GetValue(GCOL.C_STATUS_C)
            pData(GCOL.C_STATUS_D) = .GetValue(GCOL.C_STATUS_D)
            pData(GCOL.C_STATUS_E) = .GetValue(GCOL.C_STATUS_E)
            pData(GCOL.C_STATUS_F) = .GetValue(GCOL.C_STATUS_F)
            pData(GCOL.C_REMARK) = .GetValue(GCOL.C_REMARK)
            pData(GCOL.C_OFFICE_MAT_AUDIT_D_ID) = .GetValue(GCOL.C_OFFICE_MAT_AUDIT_D_ID)
            pData(GCOL.C_OFFICE_MAT_TYPE_ID) = .GetValue(GCOL.C_OFFICE_MAT_TYPE_ID)
            pData(GCOL.C_OFFICE_MAT_ID) = .GetValue(GCOL.C_OFFICE_MAT_ID)
            pData(GCOL.C_UNIT_ID) = .GetValue(GCOL.C_UNIT_ID)
   
            mcArray.Add pData
         Next i
         
      End With
      
   End If

   mCGridEx.Rebind
   
   Set cls = Nothing

OfficeMatYearAudit = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "OfficeMatYearAudit")
   Err.Raise gErrhandler.LastErrNo, "OfficeMatYearAudit", gErrhandler.LastErrMsg
End Function

Private Function ValidateData(Optional ValidateType As enum_ValidateType = VALIDATE_GET) As Boolean
On Error GoTo ErrHandle
Dim WhichErr As Enum_ErrorType

ValidateData = False

   If Trim$(txtBudgetYear.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblBudgetYear.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtBudgetYear.Visible = True And txtBudgetYear.Enabled = True Then
         txtBudgetYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   ElseIf Not AccValidate_Lengh(txtBudgetYear.Text, lblBudgetYear.Caption, 4, 4, True) Then
      mLock.UnlockUI
      If txtBudgetYear.Visible And txtBudgetYear.Enabled Then
         txtBudgetYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_BudgetYear(txtBudgetYear.Text, , True) Then
      mLock.UnlockUI
      If txtBudgetYear.Visible And txtBudgetYear.Enabled Then
         txtBudgetYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   Select Case ValidateType
      Case VALIDATE_CONFIRM, VALIDATE_UPDATE
         Dim cls As clsValidateCboOfficer
         
         If Not AccValidate_Date_FromTo(mskStartAuditDate.Text, mskEndAuditDate.Text, _
                                  lblStartAuditDate.Caption, lblEndAuditDate.Caption, _
                                  False, False, True, WhichErr) Then
            Select Case WhichErr
               Case ERR_TYPE_FROM
                  mLock.UnlockUI
                  If mskStartAuditDate.Visible And mskStartAuditDate.Enabled Then
                     mskStartAuditDate.SetFocus
                  End If
                  GoTo BEFORE_EXIT
               Case ERR_TYPE_TO
                  mLock.UnlockUI
                  If mskEndAuditDate.Visible And mskEndAuditDate.Enabled Then
                     mskEndAuditDate.SetFocus
                  End If
                  GoTo BEFORE_EXIT
            End Select
         End If
         
         If GetLenght(cboCommittee1.Text) > 0 And GetLenght(txtCommittee1Pos.Text) > 0 Then
            If GetLenght(cboCommittee1.Text) = 0 Then
               MsgBox GetMsg(Missing_Data, "ชื่อ" & lblCommittee1Name.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
               Me.Enabled = True
               If cboCommittee1.Visible And cboCommittee1.Enabled Then
                  cboCommittee1.SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
            
            If GetLenght(txtCommittee1Pos.Text) = 0 Then
               MsgBox GetMsg(Missing_Data, "ตำแหน่ง" & lblCommittee1Pos.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
               Me.Enabled = True
               If txtCommittee1Pos.Visible And txtCommittee1Pos.Enabled Then
                  txtCommittee1Pos.SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
         End If
         
         If GetLenght(cboCommittee2.Text) > 0 And GetLenght(txtCommittee2Pos.Text) > 0 Then
            If GetLenght(cboCommittee1.Text) = 0 Then
               MsgBox GetMsg(Missing_Data, "ชื่อ" & lblCommittee2Name.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
               Me.Enabled = True
               If cboCommittee2.Visible And cboCommittee2.Enabled Then
                  cboCommittee2.SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
            
            If GetLenght(txtCommittee2Pos.Text) = 0 Then
               MsgBox GetMsg(Missing_Data, "ตำแหน่ง" & lblCommittee2Pos.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
               Me.Enabled = True
               If txtCommittee2Pos.Visible And txtCommittee2Pos.Enabled Then
                  txtCommittee2Pos.SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
         End If
         
         If GetLenght(cboCommittee3.Text) > 0 And GetLenght(txtCommittee3Pos.Text) > 0 Then
            If GetLenght(cboCommittee1.Text) = 0 Then
               MsgBox GetMsg(Missing_Data, "ชื่อ" & lblCommittee3Name.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
               Me.Enabled = True
               If cboCommittee3.Visible And cboCommittee3.Enabled Then
                  cboCommittee3.SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
            
            If GetLenght(txtCommittee3Pos.Text) = 0 Then
               MsgBox GetMsg(Missing_Data, "ตำแหน่ง" & lblCommittee3Pos.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
               Me.Enabled = True
               If txtCommittee3Pos.Visible And txtCommittee3Pos.Enabled Then
                  txtCommittee3Pos.SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
         End If

         Set cls = New clsValidateCboOfficer
         
         Call cls.AddCombo(cboCommittee1)
         Call cls.AddCombo(cboCommittee2)
         Call cls.AddCombo(cboCommittee3)
         
         If Not cls.Validate Then
            GoTo BEFORE_EXIT
         End If

   End Select

ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

'------------------------------- GRID EVENT ------------------------------------

Private Sub grdData_AfterColEdit(ByVal ColIndex As Integer)
On Error GoTo ErrHandle
   
   mCGridEx.RefreshRowIndex (grdData.row)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_AfterColEdit")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_Change()
On Error GoTo ErrHandle
   
   Dim COL As Integer
   'If Not bUserEditGrid Then GoTo BEFORE_EXIT
   
   COL = grdData.COL - 1
   If COL <> C_STATUS_B And COL <> C_STATUS_C And COL <> C_STATUS_D And COL <> C_STATUS_E And COL <> C_STATUS_F Then
      GoTo BEFORE_EXIT
   End If
   
   If Not IsNumeric(grdData.value(grdData.COL)) And Not grdData.value(grdData.COL) = "" Then
      grdData.value(grdData.COL) = mcArray(grdData.row, grdData.COL - 1)
      GoTo BEFORE_EXIT
   End If
   
   mcArray(grdData.row, grdData.COL - 1) = grdData.value(grdData.COL)
   Call CalculateStatusA(grdData.row)
   
   If CDbl(mcArray.data(grdData.row, C_STATUS_A)) < 0 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "สภาพดี", " เนื่องจากมีค่าติดลบ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      grdData.value(grdData.COL) = SmartIIf(Len(mTmp) = 0, "0", mTmp)
      GoTo BEFORE_EXIT
   End If
   
   bUserEditGrid = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle

   bUserEditGrid = True

   If Not grdData.COL = C_REMARK + 1 Then
      If Not ((KeyAscii >= vbKey0 And KeyAscii <= vbKey9) Or KeyAscii = vbKeyBack) Then
         KeyAscii = 0
         GoTo BEFORE_EXIT
      End If
   Else
      
   End If
   
   mTmp = mcArray(grdData.row, grdData.COL - 1)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub setGridForEdit()
On Error GoTo ErrHandle

   mCGridEx.Prompt_Clear
   
   Call mCGridEx.Prompt_Add(GCOL.C_STATUS_B + 1)
   Call mCGridEx.Prompt_Add(GCOL.C_STATUS_C + 1)
   Call mCGridEx.Prompt_Add(GCOL.C_STATUS_D + 1)
   Call mCGridEx.Prompt_Add(GCOL.C_STATUS_E + 1)
   Call mCGridEx.Prompt_Add(GCOL.C_STATUS_F + 1)
   Call mCGridEx.Prompt_Add(GCOL.C_REMARK + 1)
   
   mCGridEx.Rebind
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "setGridForEdit")
   Err.Raise gErrhandler.LastErrNo, "setGridForEdit", gErrhandler.LastErrMsg
End Sub

Private Sub setStatusA()
On Error GoTo ErrHandle
   Dim i As Long
   
   For i = 1 To mcArray.ItemCount
      mcArray.data(i, GCOL.C_STATUS_A) = mcArray.data(i, GCOL.C_REMAIN_QTY)
      mcArray.data(i, GCOL.C_STATUS_B) = "0"
      mcArray.data(i, GCOL.C_STATUS_C) = "0"
      mcArray.data(i, GCOL.C_STATUS_D) = "0"
      mcArray.data(i, GCOL.C_STATUS_E) = "0"
      mcArray.data(i, GCOL.C_STATUS_F) = "0"
   Next i
   mCGridEx.Rebind
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "setStatusA")
   Err.Raise gErrhandler.LastErrNo, "setStatusA", gErrhandler.LastErrMsg
End Sub

Private Sub CalculateStatusA(Optional ByVal pRow As Integer = 0)
On Error GoTo ErrHandle
   
   Dim i As Integer
   
   If pRow = 0 Then
      For i = 1 To mcArray.ItemCount
         If mcArray(i, C_STATUS_B) = "" Then mcArray(i, C_STATUS_B) = "0"
         If mcArray(i, C_STATUS_C) = "" Then mcArray(i, C_STATUS_C) = "0"
         If mcArray(i, C_STATUS_D) = "" Then mcArray(i, C_STATUS_D) = "0"
         If mcArray(i, C_STATUS_E) = "" Then mcArray(i, C_STATUS_E) = "0"
         If mcArray(i, C_STATUS_F) = "" Then mcArray(i, C_STATUS_F) = "0"
         mcArray(i, C_STATUS_A) = Format_Number(CDbl(mcArray(i, C_REMAIN_QTY)) - (CDbl(mcArray(i, C_STATUS_B)) + CDbl(mcArray(i, C_STATUS_C)) + CDbl(mcArray(i, C_STATUS_D)) + CDbl(mcArray(i, C_STATUS_E)) + CDbl(mcArray(i, C_STATUS_F))), 0, False)
      Next i
   ElseIf pRow > 0 Then
      If mcArray(pRow, C_STATUS_B) = "" Then mcArray(pRow, C_STATUS_B) = "0"
      If mcArray(pRow, C_STATUS_C) = "" Then mcArray(pRow, C_STATUS_C) = "0"
      If mcArray(pRow, C_STATUS_D) = "" Then mcArray(pRow, C_STATUS_D) = "0"
      If mcArray(pRow, C_STATUS_E) = "" Then mcArray(pRow, C_STATUS_E) = "0"
      If mcArray(pRow, C_STATUS_F) = "" Then mcArray(pRow, C_STATUS_F) = "0"
      mcArray(pRow, C_STATUS_A) = Format_Number(CDbl(mcArray(pRow, C_REMAIN_QTY)) - (CDbl(mcArray(pRow, C_STATUS_B)) + CDbl(mcArray(pRow, C_STATUS_C)) + CDbl(mcArray(pRow, C_STATUS_D)) + CDbl(mcArray(pRow, C_STATUS_E)) + CDbl(mcArray(pRow, C_STATUS_F))), 0, False)
      grdData.value(C_STATUS_A + 1) = mcArray(pRow, C_STATUS_A)
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CalculateStatusA")
   Err.Raise gErrhandler.LastErrNo, "CalculateStatusA", gErrhandler.LastErrMsg
End Sub

'------------------------------- TRANSACTION BUTTON EVENT -------------------------------

Private Sub cmdAccept_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not OfficeMatYearAudit Then GoTo BEFORE_EXIT

   iMode = Accept
   Call SetMode_EX(iMode)
   Call SetLocalMode(iMode)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAccept_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAssign_Click()
On Error GoTo ErrHandle

   If MsgBox(GetMsg(Confirmation, "กำหนดสภาพดี"), vbQuestion + vbYesNo, MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   Call setStatusA

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAssign_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExcept_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If MsgBox("ต้องการยกเลิกการตรวจสอบวัสดุสำนักงานประจำปี หรือไม่", _
            vbYesNo + vbQuestion + vbDefaultButton2, _
            MSG_TITLE_QUESTION) = vbNo Then
      mLock.UnlockUI
      txtBudgetYear.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not DeleteData Then GoTo BEFORE_EXIT
   
   Call ClearScreen(False)
   
   iMode = Initial
   Call SetMode_EX(iMode)
   Call SetLocalMode(iMode)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdExcept_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set frmPrev = New frmPreview
   
   Dim mVSP As SVSP
   Dim mReport As clsRptEMSRA09
   Set mReport = New clsRptEMSRA09

   Load frmPrev
   Set mVSP = frmPrev.mSVSP
   Set mReport.SetVsp = mVSP

   mReport.P_ORG_ID = gUser.Org_ID
   mReport.P_BUDGET_YEAR = txtBudgetYear.Text
   mReport.P_REPORT_ORG_ID = gUser.Org_ID

   If mReport.ShowData Then
      Call Openform_Child(frmPrev, frmMain.hwnd, True)
   End If

   Set mVSP = Nothing
   Set mReport = Nothing

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrint_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle

   If iMode = Edit Then
      iMode = Ready
      Call InitGrid
      If Not GetData Then GoTo BEFORE_EXIT
   Else
      iMode = Initial
      Call InitGrid
      Call ClearScreen
   End If

   Call SetMode_EX(iMode)
   Call SetLocalMode(iMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdFindBudgetYear_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   DoSearchJob

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFindBudgetYear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   mCGridEx.Prompt_Add (GCOL.C_STATUS_B + 1)
   mCGridEx.Prompt_Add (GCOL.C_STATUS_C + 1)
   mCGridEx.Prompt_Add (GCOL.C_STATUS_D + 1)
   mCGridEx.Prompt_Add (GCOL.C_STATUS_E + 1)
   mCGridEx.Prompt_Add (GCOL.C_STATUS_F + 1)
   mCGridEx.Prompt_Add (GCOL.C_REMARK + 1)
   
   Call CalculateStatusA
   
   mCGridEx.Rebind

   iMode = Edit
   Call SetMode_EX(iMode)
   Call SetLocalMode(iMode)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_Click")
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

   If iMode = Accept Then
      If Not ValidateData(VALIDATE_CONFIRM) Then GoTo BEFORE_EXIT
      If Not InsertData Then GoTo BEFORE_EXIT
   ElseIf iMode = Edit Then
      If Not ValidateData(VALIDATE_UPDATE) Then GoTo BEFORE_EXIT
      If Not UpdateData Then GoTo BEFORE_EXIT
   End If
   
   Set mcArray = New CgrdArray
   Set mCGridEx = New CGridEX
   Call InitGrid
   
   If Not GetData Then GoTo BEFORE_EXIT
   
   iMode = Ready
   Call SetMode_EX(iMode)
   Call SetLocalMode(iMode)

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

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   DoSearchJob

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

'------------------------------- BUTTON EVENT -------------------------------

Private Sub cmdCalen_Click(index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Select Case index
      Case CONST_START_AUDIT_DATE
         Call ClickCalendar(mskStartAuditDate)
         mLock.UnlockUI
         If mskStartAuditDate.Visible And mskStartAuditDate.Enabled Then
            mskStartAuditDate.SetFocus
         End If
         
      Case CONST_END_AUDIT_DATE
         Call ClickCalendar(mskEndAuditDate)
         mLock.UnlockUI
         If mskEndAuditDate.Visible And mskEndAuditDate.Enabled Then
            mskEndAuditDate.SetFocus
         End If
   End Select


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

'------------------------------- FORM EVENT -------------------------------

Private Sub Form_Activate()
On Error GoTo ErrHandle

   frmMain.cStatusBar1.FormNo = SCREEN_ID
   frmMain.lblScreenName.Caption = TITLE_NAME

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
   mLock.init Me
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Me.tag = SCREEN_ID
    
   cmdAccept.tag = "ACCEPT"
   cmdExcept.tag = "EXCEPT"
   cmdEdit.tag = "EDIT"
   cmdSearch.tag = "SEARCH"
   cmdPrint.tag = "PRINT"
   cmdAssign.tag = "ASSIGN"
   
   cmdExit.Top = cmdCancel.Top
   
   Call InitForm_Style(Me, True, True, True)
   Call InitGrid
   Call InitCtrlProperty
   
   Call ClearScreen
   
   txtOrgCode.Text = Format_OrgAddress(gUser.ORG_FULLCODE)
   txtOrgName.Text = gUser.Org_Name
   
   cboCommittee1.Clone = gCboOfficer
   cboCommittee1.LockLevel = cbsOffice
   
   cboCommittee2.Clone = gCboOfficer
   cboCommittee2.LockLevel = cbsOffice
   
   cboCommittee3.Clone = gCboOfficer
   cboCommittee3.LockLevel = cbsOffice
   
   iMode = Initial
   Call SetMode_EX(iMode)
   Call SetLocalMode(iMode)
   
   SendKeys "{TAB}"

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

   Set mcArray = Nothing
   Set mCGridEx = Nothing
   Set frmPrev = Nothing
   
   Set mLock = Nothing
   Set frmEMSSA18 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

   DoExit

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub DoExit()
On Error GoTo ErrHandle

   RaiseEvent UnloadForm
   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub mskStartAuditDate_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskStartAuditDate)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskStartAuditDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskEndAuditDate_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskEndAuditDate)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskEndAuditDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtBudgetYear_Change()
On Error GoTo ErrHandle

   Call ClearScreen(True)
   
   iMode = Initial
   Call SetMode_EX(iMode)
   Call SetLocalMode(iMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBudgetYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtBudgetYear_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   If iMode = Add And iMode = Edit Then GoTo BEFORE_EXIT
   If Not CheckKeyPress_Permission(cmdSearch.tag, KeyAscii) Then GoTo BEFORE_EXIT

   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not GetData Then GoTo BEFORE_EXIT
   
   iMode = Ready
   Call SetMode_EX(iMode)
   Call SetLocalMode(iMode)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtBudgetYear_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboCommittee1_Click()
   txtCommittee1Pos.Text = cboCommittee1.Text2
End Sub

Private Sub cboCommittee1_Change()
   txtCommittee1Pos.Text = cboCommittee1.Text2
End Sub

Private Sub cboCommittee2_Click()
   txtCommittee2Pos.Text = cboCommittee2.Text2
End Sub

Private Sub cboCommittee2_Change()
   txtCommittee2Pos.Text = cboCommittee2.Text2
End Sub

Private Sub cboCommittee3_Click()
   txtCommittee3Pos.Text = cboCommittee3.Text2
End Sub

Private Sub cboCommittee3_Change()
   txtCommittee3Pos.Text = cboCommittee3.Text2
End Sub
