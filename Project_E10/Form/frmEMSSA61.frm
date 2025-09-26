VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSSA61 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7125
   ClientLeft      =   165
   ClientTop       =   2700
   ClientWidth     =   11880
   LinkTopic       =   "Form3"
   LockControls    =   -1  'True
   ScaleHeight     =   7125
   ScaleWidth      =   11880
   ShowInTaskbar   =   0   'False
   Begin EMS.uEMSPrintSearch ctlPrintSearch 
      Height          =   495
      Left            =   60
      TabIndex        =   32
      Top             =   6510
      Width           =   7995
      _ExtentX        =   14102
      _ExtentY        =   873
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10350
      TabIndex        =   6
      Top             =   6540
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6465
      Left            =   60
      TabIndex        =   8
      Top             =   0
      Width           =   11655
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   2235
         Left            =   90
         TabIndex        =   9
         Top             =   150
         Width           =   11490
         Begin VB.CommandButton cmdOfficeMat 
            Caption         =   "..."
            Height          =   315
            Left            =   3600
            TabIndex        =   33
            TabStop         =   0   'False
            Top             =   1080
            Width           =   375
         End
         Begin VB.ComboBox cboType 
            Height          =   315
            Left            =   7080
            Style           =   2  'Dropdown List
            TabIndex        =   31
            Top             =   1800
            Width           =   2055
         End
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   1
            Left            =   5280
            Style           =   1  'Graphical
            TabIndex        =   29
            TabStop         =   0   'False
            Top             =   1800
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   0
            Left            =   3240
            Style           =   1  'Graphical
            TabIndex        =   26
            TabStop         =   0   'False
            Top             =   1800
            Width           =   375
         End
         Begin VB.CommandButton cmdMatType 
            Caption         =   "..."
            Height          =   300
            Index           =   1
            Left            =   6870
            Style           =   1  'Graphical
            TabIndex        =   24
            TabStop         =   0   'False
            Top             =   727
            Width           =   330
         End
         Begin VB.CommandButton cmdMatType 
            Caption         =   "..."
            Height          =   300
            Index           =   0
            Left            =   2820
            Style           =   1  'Graphical
            TabIndex        =   20
            TabStop         =   0   'False
            Top             =   727
            Width           =   330
         End
         Begin EMS.SmartTextBox txtMatTypeCode 
            Height          =   315
            Index           =   0
            Left            =   2040
            TabIndex        =   19
            Top             =   720
            Width           =   720
            _ExtentX        =   1270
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
         Begin VB.CommandButton cmdOrgID 
            Caption         =   "..."
            Height          =   300
            Index           =   1
            Left            =   6870
            Style           =   1  'Graphical
            TabIndex        =   14
            TabStop         =   0   'False
            Top             =   360
            Width           =   330
         End
         Begin VB.CommandButton cmdOrgID 
            Caption         =   "..."
            Height          =   300
            Index           =   0
            Left            =   2820
            Style           =   1  'Graphical
            TabIndex        =   1
            TabStop         =   0   'False
            Top             =   360
            Width           =   330
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   375
            Left            =   10020
            TabIndex        =   3
            Top             =   360
            Width           =   1335
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   375
            Left            =   10020
            TabIndex        =   4
            Top             =   780
            Width           =   1335
         End
         Begin VB.PictureBox Picture1 
            Height          =   0
            Left            =   0
            ScaleHeight     =   0
            ScaleWidth      =   0
            TabIndex        =   11
            TabStop         =   0   'False
            Top             =   0
            Width           =   0
         End
         Begin VB.PictureBox Picture2 
            Height          =   0
            Left            =   0
            ScaleHeight     =   0
            ScaleWidth      =   0
            TabIndex        =   10
            TabStop         =   0   'False
            Top             =   0
            Width           =   0
         End
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Index           =   0
            Left            =   3210
            TabIndex        =   7
            TabStop         =   0   'False
            Top             =   360
            Width           =   2445
            _ExtentX        =   4313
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
            Left            =   2040
            TabIndex        =   2
            Top             =   1800
            Width           =   1125
            _ExtentX        =   1984
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskOrgCode 
            Height          =   300
            Index           =   0
            Left            =   2040
            TabIndex        =   0
            Top             =   360
            Width           =   720
            _ExtentX        =   1270
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskOrgCode 
            Height          =   300
            Index           =   1
            Left            =   6090
            TabIndex        =   15
            Top             =   360
            Width           =   720
            _ExtentX        =   1270
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Index           =   1
            Left            =   7260
            TabIndex        =   16
            TabStop         =   0   'False
            Top             =   360
            Width           =   2475
            _ExtentX        =   4366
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
         Begin EMS.SmartTextBox txtMatTypeName 
            Height          =   315
            Index           =   0
            Left            =   3210
            TabIndex        =   21
            TabStop         =   0   'False
            Top             =   720
            Width           =   2445
            _ExtentX        =   4313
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
         Begin EMS.SmartTextBox txtMatTypeCode 
            Height          =   315
            Index           =   1
            Left            =   6090
            TabIndex        =   23
            Top             =   720
            Width           =   720
            _ExtentX        =   1270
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
         Begin EMS.SmartTextBox txtMatTypeName 
            Height          =   315
            Index           =   1
            Left            =   7260
            TabIndex        =   25
            TabStop         =   0   'False
            Top             =   720
            Width           =   2475
            _ExtentX        =   4366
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
            Index           =   1
            Left            =   4080
            TabIndex        =   28
            Top             =   1800
            Width           =   1125
            _ExtentX        =   1984
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtOfficeMatCode 
            Height          =   315
            Left            =   2040
            TabIndex        =   34
            Top             =   1080
            Width           =   1500
            _ExtentX        =   2646
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            Id              =   ""
            ForeColor       =   -2147483630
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
         Begin EMS.SmartTextBox txtOfficeMatName 
            Height          =   315
            Left            =   4035
            TabIndex        =   35
            TabStop         =   0   'False
            Top             =   1080
            Width           =   5695
            _ExtentX        =   10054
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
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
         Begin EMS.SmartTextBox txtMatName 
            Height          =   315
            Left            =   2040
            TabIndex        =   37
            Top             =   1440
            Width           =   3615
            _ExtentX        =   6376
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
         Begin VB.Label lblMatName 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ชื่อวัสดุสำนักงาน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   810
            TabIndex        =   38
            Top             =   1500
            Width           =   1140
         End
         Begin VB.Label lblOfficeMat 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเลขวัสดุสำนักงาน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   360
            TabIndex        =   36
            Top             =   1110
            Width           =   1590
         End
         Begin VB.Label lblType 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ประเภทการเบิก"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5865
            TabIndex        =   30
            Top             =   1860
            Width           =   1110
         End
         Begin VB.Label lblDateTo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3795
            TabIndex        =   27
            Top             =   1860
            Width           =   180
         End
         Begin VB.Label lblTypeTo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5805
            TabIndex        =   22
            Top             =   780
            Width           =   180
         End
         Begin VB.Label lblTypeFr 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ประเภทวัสดุสำนักงาน จาก"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   120
            TabIndex        =   18
            Top             =   780
            Width           =   1815
         End
         Begin VB.Label lblOrgTo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5805
            TabIndex        =   17
            Top             =   420
            Width           =   180
         End
         Begin VB.Label lblDateFr 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ พ.1-28"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1110
            TabIndex        =   13
            Top             =   1860
            Width           =   825
         End
         Begin VB.Label lblOrgFr 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ศูนย์เครื่องจักรกล จาก"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   360
            TabIndex        =   12
            Top             =   413
            Width           =   1575
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   3915
         Left            =   90
         TabIndex        =   5
         Top             =   2430
         Width           =   11490
         _ExtentX        =   20267
         _ExtentY        =   6906
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         TabKeyBehavior  =   1
         HeaderStyle     =   2
         MethodHoldFields=   -1  'True
         AllowColumnDrag =   0   'False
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
         FormatStyle(1)  =   "frmEMSSA61.frx":0000
         FormatStyle(2)  =   "frmEMSSA61.frx":015C
         FormatStyle(3)  =   "frmEMSSA61.frx":020C
         FormatStyle(4)  =   "frmEMSSA61.frx":02C0
         FormatStyle(5)  =   "frmEMSSA61.frx":0398
         FormatStyle(6)  =   "frmEMSSA61.frx":0450
         FormatStyle(7)  =   "frmEMSSA61.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmEMSSA61.frx":0550
      End
   End
   Begin VB.Image ImgBorderRight 
      Height          =   8250
      Left            =   11940
      Top             =   360
      Width           =   75
   End
End
Attribute VB_Name = "frmEMSSA61"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME = "frmEMSSA61"
Private Const TITLE_NAME = "สืบค้นสรุปการจัดซื้อวัสดุสำนักงาน"
Private Const SCREEN_ID = "EMSSA61"

Private mLock As clsLockUI
Private mCGridEx As CGridEX
Private mcArray As CgrdArray
Private mClsOM As clsOfficeMat

Public Event UnloadForm()

Private iMode As Enum_ScrMode

Private Enum GCOL
   C_ORDER = 0
   C_ORG_NAME
   C_OFFICE_MAT_TYPE_NAME
   C_OFFICE_MAT_CODE
   C_OFFICE_MAT_NAME
   C_QUANTITY
   C_UNIT_SHORT_NAME
   C_UNIT_PRICE

   C_ORG_ID
   C_ORG_CODE
   C_ORG_SUBCODE
   C_OFFICE_MAT_TYPE_ID
   C_OFFICE_MAT_TYPE_CODE
   C_OFFICE_MAT_ID
   C_UNIT_ID
   C_UNIT_CODE

   C_COUNT
End Enum

Private Sub InitGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

   Set mcArray = New CgrdArray
   Set mCGridEx = New CGridEX

   Call Grid_Init_Default(grdData, False, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เครื่องจักรกล", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทวัสดุสำนักงาน", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขวัสดุสำนักงาน", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อวัสดุสำนักงาน", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวน", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยนับ", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคา", 3, jgexAlignRight)

   m_TotalWidth = 21

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mcArray.init(GCOL.C_COUNT)
   Call mCGridEx.InitObject(grdData, mcArray, , False)

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub InitCtrlProperty()
On Error GoTo ErrHandle
Dim i As Integer

   i = 0
   Call SetCtrlProperty(mskOrgCode(0), i)
   Call SetCtrlProperty(cmdOrgID(0), i)
   Call SetSmartTextBoxProperty(txtOrgName(0), i, True)
   
   Call SetCtrlProperty(mskOrgCode(1), i)
   Call SetCtrlProperty(cmdOrgID(1), i)
   Call SetSmartTextBoxProperty(txtOrgName(1), i, True)
   
   Call SetSmartTextBoxProperty(txtMatTypeCode(0), i, , , gMaxLengthEQTypeCode, Align_Center)
   Call SetCtrlProperty(cmdMatType(0), i)
   Call SetSmartTextBoxProperty(txtMatTypeName(0), i, True)
   
   Call SetSmartTextBoxProperty(txtMatTypeCode(1), i, , , gMaxLengthEQTypeCode, Align_Center)
   Call SetCtrlProperty(cmdMatType(1), i)
   Call SetSmartTextBoxProperty(txtMatTypeName(1), i, True)
   
   Call SetSmartTextBoxProperty(txtOfficeMatCode, i, , , gMaxLengthDocNo)
   Call SetCtrlProperty(cmdOfficeMat, i)
   Call SetSmartTextBoxProperty(txtMatName, i, , , gMaxLengthName)
   
   Call SetCtrlProperty(mskDate(0), i)
   Call SetCtrlProperty(cmdDate(0), i)
   
   Call SetCtrlProperty(mskDate(1), i)
   Call SetCtrlProperty(cmdDate(1), i)
   
   Call SetCtrlProperty(cboType, i)
   
   Call SetCtrlProperty(cmdSearch, i)
   Call SetCtrlProperty(cmdClear, i)
   
   Call SetCtrlProperty(grdData, i)
   Call SetCtrlProperty(ctlPrintSearch, i)
   
   Call SetCtrlProperty(cmdExit, i)
   
   cboType.Clear
   cboType.AddItem "ทั้งหมด"
   cboType.AddItem "ซื้อมาจ่ายไป"
   cboType.AddItem "เข้าคลังพัสดุ"
   cboType.listindex = 0
   
   ctlPrintSearch.SCREEN_NO = SCREEN_ID
  
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitCtrlProperty")
   Err.Raise gErrhandler.LastErrNo, "InitCtrlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub SetLocalMode(ScrMode As Enum_ScrMode)
On Error GoTo ErrHandle

   Select Case ScrMode
      Case Initial
         grdData.Enabled = False
         ctlPrintSearch.Enabled = False
      Case Ready
         grdData.Enabled = True
         ctlPrintSearch.Enabled = True
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim lngSin As Long
Dim lngSout As Long
Dim sServiceName As String

Dim RowCount As Long
Dim i As Long
Dim pData() As String
Dim cls As clsPipeData

Dim sReqType As String

LoadData = False

   sServiceName = "E10_SrhSumPurchase"
   
   sReqType = GetCondition(cboType.listindex, 1, 2, "R", "S")
   
   mcArray.Clear
   mCGridEx.Rebind
   
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "ORG_CODE_FR", Unformat_Org(mskOrgCode(0).Text)) Then GoTo BEFORE_EXIT
   
   If Not mskOrgCode(1).Text = gConstOrgAddressFormat Then
      If Not SASDAddVar(gSaSc, lngSin, "ORG_CODE_TO", Unformat_Org(mskOrgCode(1).Text)) Then GoTo BEFORE_EXIT
   End If
   
   If Not Trim$(txtMatTypeCode(0).Text) = "" Then
      If Not SASDAddVar(gSaSc, lngSin, "OFFICE_MAT_TYPE_CODE_FR", txtMatTypeCode(0).Text) Then GoTo BEFORE_EXIT
   End If
   
   If Not Trim$(txtMatTypeCode(1).Text) = "" Then
      If Not SASDAddVar(gSaSc, lngSin, "OFFICE_MAT_TYPE_CODE_TO", txtMatTypeCode(1).Text) Then GoTo BEFORE_EXIT
   End If
   
   If Not Trim$(txtOfficeMatCode.id) = "" Then
      If Not SASDAddVar(gSaSc, lngSin, "OFFICE_MAT_ID", txtOfficeMatCode.id) Then GoTo BEFORE_EXIT
   Else
      If Not Trim$(txtOfficeMatCode.Text) = "" Then
         If Not SASDAddVar(gSaSc, lngSin, "OFFICE_MAT_CODE", txtOfficeMatCode.Text) Then GoTo BEFORE_EXIT
      End If
   End If
   
   If Not Trim$(txtMatName.Text) = "" Then
      If Not SASDAddVar(gSaSc, lngSin, "OFFICE_MAT_NAME", txtMatName.Text) Then GoTo BEFORE_EXIT
   End If
      
   If Not mskDate(0).Text = gConstMskDate Then
      If Not SASDAddVar(gSaSc, lngSin, "F128_DATE_FR", DateDMY2YMD(mskDate(0).Text)) Then GoTo BEFORE_EXIT
   End If
   
   If Not mskDate(1).Text = gConstMskDate Then
      If Not SASDAddVar(gSaSc, lngSin, "F128_DATE_TO", DateDMY2YMD(mskDate(1).Text)) Then GoTo BEFORE_EXIT
   End If
   
   If Not sReqType = "" And Not sReqType = "A" Then
      If Not SASDAddVar(gSaSc, lngSin, "REQ_TYPE", sReqType) Then GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   
   RowCount = val(SASDGetValue(gSaSc, lngSout, ROW_COUNT))
   ReDim pData(GCOL.C_COUNT) As String
   Set cls = New clsPipeData
   
   With cls
      
      Call .init(gSaSc, ColumnPipe, RowCount, GCOL.C_COUNT, lngSout)
   
      Call .SetValue(GCOL.C_ORG_NAME, "ORG_NAME")
      Call .SetValue(GCOL.C_OFFICE_MAT_TYPE_NAME, "OFFICE_MAT_TYPE_NAME")
      Call .SetValue(GCOL.C_OFFICE_MAT_CODE, "OFFICE_MAT_CODE")
      Call .SetValue(GCOL.C_OFFICE_MAT_NAME, "OFFICE_MAT_NAME")
      Call .SetValue(GCOL.C_QUANTITY, "QUANTITY")
      Call .SetValue(GCOL.C_UNIT_SHORT_NAME, "UNIT_SHORT_NAME")
      Call .SetValue(GCOL.C_UNIT_PRICE, "UNIT_PRICE")
      
      Call .SetValue(GCOL.C_ORG_ID, "ORG_ID")
      Call .SetValue(GCOL.C_ORG_CODE, "ORG_CODE")
      Call .SetValue(GCOL.C_ORG_SUBCODE, "ORG_SUBCODE")
      Call .SetValue(GCOL.C_OFFICE_MAT_TYPE_ID, "OFFICE_MAT_TYPE_ID")
      Call .SetValue(GCOL.C_OFFICE_MAT_TYPE_CODE, "OFFICE_MAT_TYPE_CODE")
      Call .SetValue(GCOL.C_OFFICE_MAT_ID, "OFFICE_MAT_ID")
      Call .SetValue(GCOL.C_UNIT_ID, "UNIT_ID")
      Call .SetValue(GCOL.C_UNIT_CODE, "UNIT_CODE")

      For i = 0 To RowCount - 1
         pData(GCOL.C_ORDER) = i + 1
         pData(GCOL.C_ORG_NAME) = .GetValue(GCOL.C_ORG_NAME)
         pData(GCOL.C_OFFICE_MAT_TYPE_NAME) = .GetValue(GCOL.C_OFFICE_MAT_TYPE_NAME)
         pData(GCOL.C_OFFICE_MAT_CODE) = .GetValue(GCOL.C_OFFICE_MAT_CODE)
         pData(GCOL.C_OFFICE_MAT_NAME) = .GetValue(GCOL.C_OFFICE_MAT_NAME)
         pData(GCOL.C_QUANTITY) = Format_Number(.GetValue(GCOL.C_QUANTITY), 0)
         pData(GCOL.C_UNIT_SHORT_NAME) = .GetValue(GCOL.C_UNIT_SHORT_NAME)
         pData(GCOL.C_UNIT_PRICE) = Format_Number(.GetValue(GCOL.C_UNIT_PRICE))
         
         pData(GCOL.C_ORG_ID) = .GetValue(GCOL.C_ORG_ID)
         pData(GCOL.C_ORG_CODE) = .GetValue(GCOL.C_ORG_CODE)
         pData(GCOL.C_ORG_SUBCODE) = .GetValue(GCOL.C_ORG_SUBCODE)
         pData(GCOL.C_OFFICE_MAT_TYPE_ID) = .GetValue(GCOL.C_OFFICE_MAT_TYPE_ID)
         pData(GCOL.C_OFFICE_MAT_TYPE_CODE) = .GetValue(GCOL.C_OFFICE_MAT_TYPE_CODE)
         pData(GCOL.C_OFFICE_MAT_ID) = .GetValue(GCOL.C_OFFICE_MAT_ID)
         pData(GCOL.C_UNIT_ID) = .GetValue(GCOL.C_UNIT_ID)
         pData(GCOL.C_UNIT_CODE) = .GetValue(GCOL.C_UNIT_CODE)
         
         mcArray.Add pData
      
      Next i
   
   End With
   
   mCGridEx.Rebind
   
   Set cls = Nothing
   
LoadData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
Dim WhichErr As Enum_ErrorType
ValidateData = False

   If Not AccValidate_Org_FromTo_Ex(mskOrgCode(0), txtOrgName(0), _
                                    mskOrgCode(1), txtOrgName(1), _
                                    "ศูนย์เครื่องจักรกล (จาก)", "ศูนย์เครื่องจักรกล (ถึง)", _
                                    True, False, WhichErr) Then
      Select Case WhichErr
         Case ERR_TYPE_FROM
            mLock.UnlockUI
            If mskOrgCode(0).Visible And mskOrgCode(0).Enabled Then
               mskOrgCode(0).SetFocus
            End If
            GoTo BEFORE_EXIT
         Case ERR_TYPE_TO
            mLock.UnlockUI
            If mskOrgCode(1).Visible And mskOrgCode(1).Enabled Then
               mskOrgCode(1).SetFocus
            End If
            GoTo BEFORE_EXIT
      End Select
   End If
   
   If Not txtMatTypeCode(0).Text = "" Then
      If Not AccValidate_Lengh(Trim$(txtMatTypeCode(0).Text), lblTypeFr.Caption, 2, 2, False, True) Then
         mLock.UnlockUI
         If txtMatTypeCode(0).Visible And txtMatTypeCode(0).Enabled Then
            txtMatTypeCode(0).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      If Not GetOfficeMatType(txtMatTypeCode(0), txtMatTypeName(0)) Then
         mLock.UnlockUI
         If txtMatTypeCode(0).Visible And txtMatTypeCode(0).Enabled Then
            txtMatTypeCode(0).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If txtMatTypeCode(1).Text = "" And txtMatTypeCode(0).Text <> "" Then
      txtMatTypeCode(1).Text = txtMatTypeCode(0).Text
   End If

   If Not txtMatTypeCode(1).Text = "" Then
      If txtMatTypeCode(0).Text = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblTypeFr.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtMatTypeCode(0).Visible And txtMatTypeCode(0).Enabled Then
            txtMatTypeCode(0).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      If Not AccValidate_Lengh(Trim$(txtMatTypeCode(1).Text), lblTypeTo.Caption, 2, 2, False, True) Then
         mLock.UnlockUI
         If txtMatTypeCode(1).Visible And txtMatTypeCode(1).Enabled Then
            txtMatTypeCode(1).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      If Not GetOfficeMatType(txtMatTypeCode(1), txtMatTypeName(1)) Then
         mLock.UnlockUI
         If txtMatTypeCode(1).Visible And txtMatTypeCode(1).Enabled Then
            txtMatTypeCode(1).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not AccValidate_Date(mskDate(0).Text, "วันที่ พ.1-28 (จาก)", False, True, True) Then
      mLock.UnlockUI
      If mskDate(0).Visible And mskDate(0).Enabled Then
         mskDate(0).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date_FromTo_Ex(mskDate(0), mskDate(1), _
                                     "วันที่ พ.1-28 (จาก)", "วันที่ พ.1-28 (ถึง)", _
                                     False, False, False, WhichErr) Then
      Select Case WhichErr
         Case ERR_TYPE_FROM
            mLock.UnlockUI
            If mskDate(0).Visible And mskDate(0).Enabled Then
               mskDate(0).SetFocus
            End If
            GoTo BEFORE_EXIT
         Case ERR_TYPE_TO
            mLock.UnlockUI
            If mskDate(1).Visible And mskDate(1).Enabled Then
               mskDate(1).SetFocus
            End If
            GoTo BEFORE_EXIT
      End Select
   End If

ValidateData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub ClearScreen()
On Error GoTo ErrHandle

   mskOrgCode(0).Text = Format_OrgAddress(gUser.ORG_FULLCODE)
   mskOrgCode(1).Text = gConstOrgAddressFormat
   
   txtOrgName(0).Text = gUser.Org_Name
   txtOrgName(1).Text = ""
   
   txtMatTypeCode(0).Text = ""
   txtMatTypeCode(1).Text = ""
   
   txtMatTypeName(0).Text = ""
   txtMatTypeName(1).Text = ""
   
   txtOfficeMatCode.Text = ""
   txtOfficeMatCode.id = ""
   txtOfficeMatName.Text = ""
   txtMatName.Text = ""
   
   mskDate(0).Text = gConstMskDate
   mskDate(1).Text = gConstMskDate
   
   cboType.listindex = 0
   
   Call ctlPrintSearch.ClearField
   
   iMode = Initial
   Call SetLocalMode(iMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearScreen")
   Err.Raise gErrhandler.LastErrNo, "ClearScreen", gErrhandler.LastErrMsg
End Sub

Private Sub ClearResult()
On Error GoTo ErrHandle

   If mcArray.ItemCount > 0 Then
      mcArray.Clear
      mCGridEx.Rebind
   End If
   
   Call ctlPrintSearch.ClearField
   
   iMode = Initial
   Call SetLocalMode(iMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearResult")
   Err.Raise gErrhandler.LastErrNo, "ClearResult", gErrhandler.LastErrMsg
End Sub

'------------------------------ BUTTON ------------------------------

Private Sub cmdDate_Click(index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClickCalendar(mskDate(index))
   If mskDate(index).Visible And mskDate(index).Enabled Then
      mskDate(index).SetFocus
   End If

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

Private Sub cmdMatType_Click(index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not OnClickMatType(txtMatTypeCode(index), txtMatTypeName(index)) Then GoTo BEFORE_EXIT

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdMatType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOfficeMat_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not OnCmdOfficeMatClick(txtOfficeMatCode, txtOfficeMatName, FLAG_Y, mClsOM) Then
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOfficeMat_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrgID_Click(index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not OnCmdOrgClick(mskOrgCode(index), txtOrgName(index)) Then GoTo BEFORE_EXIT

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrgID_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClear_Click()
On Error GoTo ErrHandle

   ClearScreen

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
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
   
   iMode = Initial
   Call SetLocalMode(iMode)
   
   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not LoadData Then GoTo BEFORE_EXIT

   iMode = Ready
   Call SetLocalMode(iMode)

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

Private Sub ctlPrintSearch_BeforePrint()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Dim pCondition As String
Dim separateChar As String

   pCondition = ""
   separateChar = ""
   
   If Not mskOrgCode(0).Text = gConstOrgAddressFormat Then
      pCondition = pCondition & separateChar & lblOrgFr.Caption & " " & mskOrgCode(0).Text & " : " & txtOrgName(0).Text
      If Not mskOrgCode(1).Text = gConstOrgAddressFormat Then
         pCondition = pCondition & separateChar & " " & lblOrgTo.Caption & " " & mskOrgCode(1).Text & " : " & txtOrgName(1).Text
      End If
      separateChar = ", "
   End If
   
   If Not Trim$(txtMatTypeCode(0).Text) = "" Then
      pCondition = pCondition & separateChar & lblTypeFr.Caption & " " & txtMatTypeCode(0).Text & " : " & txtMatTypeName(0).Text
      If Not Trim$(txtMatTypeCode(1).Text) = "" Then
         separateChar = " "
         pCondition = pCondition & separateChar & lblTypeTo.Caption & " " & txtMatTypeCode(1).Text & " : " & txtMatTypeName(1).Text
      End If
      separateChar = ", "
   End If
   
   If Not Trim$(txtOfficeMatCode.Text) = "" Then
      pCondition = pCondition & separateChar & lblOfficeMat.Caption & " : " & txtOfficeMatCode.Text
      separateChar = ", "
   End If
   
   If Not Trim$(txtMatName.Text) = "" Then
      pCondition = pCondition & separateChar & lblMatName.Caption & " : " & txtMatName.Text
      separateChar = ", "
   End If
   
   If Not mskDate(0).Text = gConstMskDate Then
      pCondition = pCondition & separateChar & lblDateFr.Caption & " : " & mskDate(0).Text
      If Not mskDate(1).Text = "" Then
         separateChar = " "
         pCondition = pCondition & separateChar & lblDateTo.Caption & " : " & mskDate(1).Text
      End If
      separateChar = ", "
   End If
   
   If Not cboType.listindex = 0 Then
      pCondition = pCondition & separateChar & lblType.Caption & " : " & cboType.Text
   End If
   
   ctlPrintSearch.ReportCondition = pCondition
   ctlPrintSearch.ConditionNotBold = True
   
   ctlPrintSearch.UseDefault = False
   ctlPrintSearch.AdjustFormat = "||0.90||0.90|||"
   ctlPrintSearch.FontSize = 10
   ctlPrintSearch.MarginLeft = 700
   ctlPrintSearch.MarginRight = 700
   ctlPrintSearch.GridData = grdData
   ctlPrintSearch.DGrd = mCGridEx
   ctlPrintSearch.GridArr = mcArray
   ctlPrintSearch.ReportName = TITLE_NAME
   ctlPrintSearch.SCREEN_NO = SCREEN_ID
   ctlPrintSearch.PrintColumn = GCOL.C_COUNT
   Call ctlPrintSearch.ReadyPrint

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "ctlPrintSearch_BeforePrint")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'-------------------------- CONTROL EVENT --------------------------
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

'-------------------------- FORM_EVENT --------------------------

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
   
   Call InitForm_Style(Me, True, True)
   Call InitGrid
   Call InitCtrlProperty
   Set mClsOM = New clsOfficeMat
   
   mskOrgCode(0).Text = Format_OrgAddress(gUser.ORG_FULLCODE)
   txtOrgName(0).Text = gUser.Org_Name
   
   If Not gUser.Org_Center = "Y" Then
'      mskOrgCode(1).Text = Format_OrgAddress(gUser.ORG_FULLCODE)
'      txtOrgName(1).Text = gUser.Org_Name
      
'      mskOrgCode(0).Enabled = False
'      mskOrgCode(1).Enabled = False
'
'      cmdOrgID(0).Enabled = False
'      cmdOrgID(1).Enabled = False
   End If
   
   iMode = Initial
   Call SetLocalMode(iMode)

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
   Set mClsOM = Nothing

   Set mLock = Nothing
   Set frmEMSSA61 = Nothing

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

'------------ MSK ORG ZONE ------------

Private Sub mskOrgCode_Change(index As Integer)
On Error GoTo ErrHandle

   mskOrgCode(index).tag = ""
   txtOrgName(index).Text = ""
   ClearResult

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_GotFocus(index As Integer)
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskOrgCode(index))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_KeyPress(index As Integer, KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim sCOrg As clsOrg
Set sCOrg = New clsOrg

   If Not KeyAscii = 13 Then GoTo BEFORE_EXIT

   If Not GetOrg_Acc(sCOrg, mskOrgCode(index)) Then
      mLock.UnlockUI
      If mskOrgCode(index).Visible And mskOrgCode(index).Enabled Then
         mskOrgCode(index).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   txtOrgName(index).Text = sCOrg.Org_Name
   
Set sCOrg = Nothing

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

Private Sub txtMatName_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearResult
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtMatName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'------------- MAT TYPE ZONE -----------

Private Sub txtMatTypeCode_Change(index As Integer)
On Error GoTo ErrHandle

   ClearResult
   txtMatTypeName(index).Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMatTypeCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMatTypeCode_KeyPress(index As Integer, KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not KeyAscii = 13 Then GoTo BEFORE_EXIT

   If Trim(txtMatTypeCode(index).Text) = "" Then
      If index = 0 Then
         Call GetResMsg(0, GetMsg(Missing_Data, "ประเภทวัสดุสำนักงาน (จาก)"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      Else
         Call GetResMsg(0, GetMsg(Missing_Data, "ประเภทวัสดุสำนักงาน (ถึง)"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      End If
      GoTo FOCUS_MAT_TYPE
   End If

   If Not AccValidate_Lengh(txtMatTypeCode(index).Text, "รหัสประเภทวัสดุสำนักงาน" & IIf(index = 0, " (จาก)", " (ถึง)"), 2, 2, False, False) Then
      GoTo FOCUS_MAT_TYPE
   End If

   If Not GetOfficeMatType(txtMatTypeCode(index), txtMatTypeName(index)) Then
      GoTo FOCUS_MAT_TYPE
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
FOCUS_MAT_TYPE:
   mLock.UnlockUI
   If txtMatTypeCode(index).Visible And txtMatTypeCode(index).Enabled Then
      txtMatTypeCode(index).SetFocus
   End If
   GoTo BEFORE_EXIT
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtMatTypeCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboType_Change()
On Error GoTo ErrHandle

   ClearResult

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboType_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboType_Click()
On Error GoTo ErrHandle

   ClearResult

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtOfficeMatCode_Change()
On Error GoTo ErrHandle

   txtOfficeMatName.Text = ""
   txtOfficeMatCode.id = ""
   
   Call ClearResult
   
   Set mClsOM = New clsOfficeMat
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtOfficeMatCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtOfficeMatCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtOfficeMatCode.Text, lblOfficeMat.Caption, 1, 20, True, False) Then
      mLock.UnlockUI
      If txtOfficeMatCode.Enabled And txtOfficeMatCode.Visible Then
         txtOfficeMatCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not GetOfficeMat(txtOfficeMatCode, txtOfficeMatName, mClsOM) Then
      mLock.UnlockUI
      If txtOfficeMatCode.Enabled And txtOfficeMatCode.Visible Then
         txtOfficeMatCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtOfficeMatCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
