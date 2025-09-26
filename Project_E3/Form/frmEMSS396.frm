VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS396 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   6945
   ClientLeft      =   735
   ClientTop       =   2415
   ClientWidth     =   11655
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   6945
   ScaleWidth      =   11655
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10230
      TabIndex        =   10
      Top             =   6420
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการสืบค้น"
      Height          =   1515
      Left            =   30
      TabIndex        =   11
      Top             =   0
      Width           =   11535
      Begin VB.Frame fraCondition 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "Frame2"
         Height          =   1275
         Left            =   60
         TabIndex        =   12
         Top             =   180
         Width           =   9855
         Begin VB.CommandButton cmdOrg 
            Caption         =   "..."
            Height          =   300
            Index           =   0
            Left            =   3015
            TabIndex        =   16
            TabStop         =   0   'False
            Top             =   480
            Width           =   360
         End
         Begin VB.CommandButton cmdOrg 
            Caption         =   "..."
            Height          =   300
            Index           =   1
            Left            =   6840
            TabIndex        =   15
            TabStop         =   0   'False
            Top             =   480
            Width           =   360
         End
         Begin VB.ComboBox cboStatus 
            Height          =   315
            ItemData        =   "frmEMSS396.frx":0000
            Left            =   5970
            List            =   "frmEMSS396.frx":000D
            Style           =   2  'Dropdown List
            TabIndex        =   2
            Top             =   120
            Width           =   3435
         End
         Begin VB.CommandButton cmdEq_Type 
            Caption         =   "..."
            Height          =   300
            Index           =   1
            Left            =   6840
            TabIndex        =   14
            TabStop         =   0   'False
            Top             =   840
            Width           =   360
         End
         Begin VB.CommandButton cmdEq_Type 
            Caption         =   "..."
            Height          =   300
            Index           =   0
            Left            =   3015
            TabIndex        =   13
            TabStop         =   0   'False
            Top             =   840
            Width           =   360
         End
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Index           =   1
            Left            =   7230
            TabIndex        =   17
            TabStop         =   0   'False
            Top             =   480
            Width           =   2475
            _ExtentX        =   4366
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
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Index           =   0
            Left            =   3405
            TabIndex        =   18
            TabStop         =   0   'False
            Top             =   480
            Width           =   2385
            _ExtentX        =   4207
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
         Begin EMS.SmartTextBox txtEq_TypeCode 
            Height          =   315
            Index           =   1
            Left            =   6180
            TabIndex        =   6
            Top             =   840
            Width           =   645
            _ExtentX        =   1138
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   0
            MaxLength       =   2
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
         Begin EMS.SmartTextBox txtEq_TypeName 
            Height          =   315
            Index           =   1
            Left            =   7230
            TabIndex        =   19
            TabStop         =   0   'False
            Top             =   840
            Width           =   2475
            _ExtentX        =   4366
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
         Begin EMS.SmartTextBox txtEq_TypeCode 
            Height          =   315
            Index           =   0
            Left            =   2310
            TabIndex        =   5
            Top             =   840
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   0
            MaxLength       =   2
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
         Begin EMS.SmartTextBox txtEq_TypeName 
            Height          =   315
            Index           =   0
            Left            =   3405
            TabIndex        =   20
            TabStop         =   0   'False
            Top             =   840
            Width           =   2385
            _ExtentX        =   4207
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
         Begin EMS.SmartTextBox txtBudgetYear 
            Height          =   315
            Left            =   2310
            TabIndex        =   1
            Top             =   120
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   0
            MaxLength       =   4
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
         Begin MSMask.MaskEdBox mskOrgCode 
            Height          =   315
            Index           =   0
            Left            =   2310
            TabIndex        =   3
            Top             =   480
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskOrgCode 
            Height          =   315
            Index           =   1
            Left            =   6180
            TabIndex        =   4
            Top             =   480
            Width           =   645
            _ExtentX        =   1138
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin VB.Label lblOrg 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ศูนย์เครื่องจักรกลผู้ทำแผน จาก"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   0
            Left            =   60
            TabIndex        =   26
            Top             =   510
            Width           =   2205
         End
         Begin VB.Label lblOrg 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   255
            Index           =   1
            Left            =   5850
            TabIndex        =   25
            Top             =   510
            Width           =   255
         End
         Begin VB.Label lblEqType 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   255
            Index           =   1
            Left            =   5850
            TabIndex        =   24
            Top             =   870
            Width           =   255
         End
         Begin VB.Label lblEqType 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสประเภทเครื่องจักรกล จาก"
            ForeColor       =   &H00000000&
            Height          =   255
            Index           =   0
            Left            =   -45
            TabIndex        =   23
            Top             =   870
            Width           =   2310
         End
         Begin VB.Label lblBudgetYear 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ประจำปีงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   930
            TabIndex        =   22
            Top             =   120
            Width           =   1335
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "สถานะอนุมัติ"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   2790
            TabIndex        =   21
            Top             =   180
            Width           =   3075
         End
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   9990
         TabIndex        =   7
         Top             =   300
         Width           =   1215
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   9990
         TabIndex        =   8
         Top             =   660
         Width           =   1215
      End
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4785
      Left            =   120
      TabIndex        =   0
      Top             =   1560
      Width           =   11415
      _ExtentX        =   20135
      _ExtentY        =   8440
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      MethodHoldFields=   -1  'True
      AllowColumnDrag =   0   'False
      ForeColorInfoText=   255
      BackColorInfoText=   15649962
      GroupByBoxInfoText=   "ลากหัวคอลัมน์มาวางที่นี่ เพื่อจัดแสดงข้อมูลเป็นกลุ่ม"
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      BackColorGBBox  =   15649962
      RowHeaders      =   -1  'True
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   11
      Column(1)       =   "frmEMSS396.frx":0049
      Column(2)       =   "frmEMSS396.frx":0179
      Column(3)       =   "frmEMSS396.frx":02A9
      Column(4)       =   "frmEMSS396.frx":03E5
      Column(5)       =   "frmEMSS396.frx":0509
      Column(6)       =   "frmEMSS396.frx":0639
      Column(7)       =   "frmEMSS396.frx":078D
      Column(8)       =   "frmEMSS396.frx":08C5
      Column(9)       =   "frmEMSS396.frx":09D9
      Column(10)      =   "frmEMSS396.frx":0AED
      Column(11)      =   "frmEMSS396.frx":0C1D
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS396.frx":0D2D
      FormatStyle(2)  =   "frmEMSS396.frx":0E0D
      FormatStyle(3)  =   "frmEMSS396.frx":0F69
      FormatStyle(4)  =   "frmEMSS396.frx":1019
      FormatStyle(5)  =   "frmEMSS396.frx":10CD
      FormatStyle(6)  =   "frmEMSS396.frx":11A5
      ImageCount      =   0
      PrinterProperties=   "frmEMSS396.frx":125D
   End
   Begin EMS.uEMSPrintSearch ctlPrintToFile 
      Height          =   495
      Left            =   90
      TabIndex        =   9
      Top             =   6390
      Width           =   8205
      _ExtentX        =   14473
      _ExtentY        =   873
   End
End
Attribute VB_Name = "frmEMSS396"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME = "frmEMSS396"
Private Const FORM_TITLE = "การสืบค้นแผนซ่อมปรับปรุงสภาพที่ได้รับการอนุมัติ"
Private mScreenNo As String
Dim mRowCount As Long
Private mLock As clsLockUI
Private Const C_COLUMN = 20
Private Const C_ORG_CODE_SCODE = 0
Private Const C_ORG_NAME = 1
Private Const C_OWNER_ORG_CODE = 2
Private Const C_OWNER_ORG_NAME = 3
Private Const C_DOH_NO = 4
Private Const C_EQ_MAKE_MODEL = 5
Private Const C_EFFORT = 6
Private Const C_EST_REPAIR_EXPENSE = 7
Private Const C_EST_PART_EXPENSE = 8
Private Const C_STATUS = 9
Private Const C_ORG_CODE_REPAIR = 10
Private Const C_APPROVE_DATE = 11
Private Const C_BUD_GET_APP = 12
Private Const C_FINANCE = 13
Private Const C_FLAG_YEARLY = 14
Private Const C_EQ_TYPE_NAME = 15
Private Const C_EQ_CAP_NAME = 16
Private Const C_START_YEAR = 17
Private Const C_METER = 18
Private Const C_EXCEED = 19
Private mAGrd As CGrdArray
Private mGrdEx As CGridEX
Private mSum As Long
Private Sub cboStatus_Click()
On Error GoTo ErrHandle

Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboStatus_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClear_Click()
On Error GoTo ErrHandle

   If cboStatus.ListCount > 0 Then
      cboStatus.listindex = 0
   End If
   txtOrgName(0).Text = ""
   txtOrgName(1).Text = ""
   txtEq_TypeCode(0).Text = ""
   txtEq_TypeCode(1).Text = ""
   txtBudgetYear.Text = ""
   mskOrgCode(0).Text = gConstOrgFormat
   mskOrgCode(1).Text = gConstOrgFormat
    
   mAGrd.Clear
   mGrdEx.Rebind

   ctlPrintToFile.ClearField

   mLock.UnlockUI
   If txtBudgetYear.Enabled Then txtBudgetYear.SetFocus

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrg_Click(index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim Frm As frmEMSS815
   Set Frm = New frmEMSS815

   Frm.gAMPHUR_LEVEL = "N" 'ไม่แสดงหมวด
   Frm.gSCREEN_ID = "frmEMSS815"
   Frm.gTITLE_NAME = "ค้นหาหน่วยงาน"
   Frm.gService_Type = gUser.Org_Level
   Frm.show vbModal
   If Not Frm.SelectCancel Then
      mskOrgCode(index).tag = Frm.gOrg_ID
      mskOrgCode(index).Text = Frm.gOrg_Code & "-" & Frm.gORG_SUBCODE
      txtOrgName(index).Text = Frm.gOrg_Name
   End If
   Unload Frm

   Me.Enabled = True
   If mskOrgCode(index).Enabled Then
      mskOrgCode(index).SetFocus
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

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not ValidateData Then
      GoTo BEFORE_EXIT
   End If

   If mskOrgCode(0).Text <> gConstOrgAddressFormat And Len(txtOrgName(0).Text) = 0 Then
      If Not GetOrg(0) Then
         Me.Enabled = True
         If mskOrgCode(0).Enabled Then
            mskOrgCode(0).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If

   If mskOrgCode(1).Text <> gConstOrgAddressFormat And Len(txtOrgName(1).Text) = 0 Then
      If Not GetOrg(1) Then
         Me.Enabled = True
         If mskOrgCode(1).Enabled Then
            mskOrgCode(1).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If

   If Len(txtEq_TypeCode(0).Text) > 0 And Len(txtEq_TypeName(0).Text) = 0 Then
      If Not GetEquipType(0) Then
         Me.Enabled = True
         If txtEq_TypeName(0).Enabled Then
            txtEq_TypeName(0).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If

   If Len(txtEq_TypeCode(1).Text) > 0 And Len(txtEq_TypeName(1).Text) = 0 Then
      If Not GetEquipType(1) Then
         Me.Enabled = True
         If txtEq_TypeName(1).Enabled Then
            txtEq_TypeName(0).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not E5_SrhPlanRepairApp Then
      GoTo BEFORE_EXIT
   End If
   
   ctlPrintToFile.Enabled = True
   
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

Private Sub SETUI()
On Error GoTo ErrHandle
   
   cboStatus.Clear
   Call cboStatus.AddItem("ทั้งหมด")
   Call cboStatus.AddItem("รออนุมัติ")
   Call cboStatus.AddItem("อนุมัติให้ซ่อมเอง")
   Call cboStatus.AddItem("อนุมัติให้หน่วยงานอื่นซ่อม")
   Call cboStatus.AddItem("ไม่อนุมัติซ่อม")
   If cboStatus.ListCount > 0 Then
      cboStatus.listindex = 0
   End If
   ctlPrintToFile.ClearField

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetUI")
   err.Raise gErrhandler.LastErrNo, "SetUI", gErrhandler.LastErrMsg
End Sub

Private Sub InitGridDetail()
On Error GoTo ErrHandle

Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Call Grid_Init_Default(grdData, False, True, True)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เครื่องจักรกล", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อศูนย์เครื่องจักรกล", 3, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เครื่องจักรกลต้นสังกัด", 3, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อศูนย์เครื่องจักรกล" & vbCrLf & "ต้นสังกัด", 3, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 3, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยี่ห้อ/รุ่น", 4, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เวลาทำ" & vbCrLf & "การซ่อม", 2, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประมาณค่าจ้าง", 3, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประมาณค่า" & vbCrLf & "อะไหล่", 3, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ" & vbCrLf & "อนุมัติ", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยงานที่ให้ซ่อม", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, " วันที่อนุมัติ ", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "งบประมาณที่อนุมัติ", 3, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วงเงินที่อนุมัติ", 3, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประจำปี/" & vbCrLf & "ระหว่างปี", 2, jgexAlignCenter)
m_TotalWidth = 15

Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)

Set mAGrd = New CGrdArray
Set mGrdEx = New CGridEX
Call mAGrd.init(C_COLUMN)
Call mGrdEx.InitObject(grdData, mAGrd, , False)
mGrdEx.AutoSortColumn = False
mGrdEx.NotColumnResize = True

'   Dim jsCol As JSColumn
'   Call mAGrd.init(C_COLUMN)
'   Call mGrdEx.InitObject(grdData, mAGrd, , False)
'
'   Set jsCol = grdData.Columns(C_EFFORT + 1)
'   jsCol.TextAlignment = jgexAlignRight
'
'   Set jsCol = grdData.Columns(C_EST_REPAIR_EXPENSE + 1)
'   jsCol.TextAlignment = jgexAlignRight
'
'   Set jsCol = grdData.Columns(C_EST_PART_EXPENSE + 1)
'   jsCol.TextAlignment = jgexAlignRight
'
'   Set jsCol = grdData.Columns(C_STATUS + 1)
'   jsCol.TextAlignment = jgexAlignCenter
'
'   Set jsCol = grdData.Columns(C_FLAG_YEARLY + 1)
'   jsCol.TextAlignment = jgexAlignCenter
'
'   Set jsCol = grdData.Columns(C_OWNER_ORG_CODE + 1)
'   jsCol.TextAlignment = jgexAlignCenter
'
'   Set jsCol = grdData.Columns(C_APPROVE_DATE + 1)
'   jsCol.TextAlignment = jgexAlignCenter
'
'   mAGrd.Clear
'   mGrdEx.Rebind
'   mGrdEx.Prompt_Clear
'
'   mGrdEx.ColumnFormat(C_EFFORT + 1) = cfNumber
'   mGrdEx.ColumnFormat(C_EST_REPAIR_EXPENSE + 1) = cfNumberFloat
'   mGrdEx.ColumnFormat(C_EST_PART_EXPENSE + 1) = cfNumberFloat
'   mGrdEx.ColumnFormat(C_APPROVE_DATE + 1) = cfDate
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGridDetail")
   err.Raise gErrhandler.LastErrNo, "InitGridDetail", gErrhandler.LastErrMsg
End Sub

Private Sub cmdEQ_Type_Click(index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim Frm As frmEMSS814

   Set Frm = New frmEMSS814
   Frm.gCase = gConstCaseTYPE_MACHINE
   Frm.gSCREEN_ID = "EMSS814"
   Frm.gTITLE_NAME = "ค้นหารหัสประเภทเครื่องจักรกล"
   Load Frm
   If Frm.gLoadForm Then
      Frm.show vbModal
      If Frm.gConfirm Then
         txtEq_TypeCode(index).Text = Frm.gEQ_TYPE_CODE
         txtEq_TypeName(index).Text = Frm.gEQ_TYPE_NAME
      End If
   End If
   Unload Frm
   
   Me.Enabled = True
   If txtEq_TypeCode(index).Enabled Then
      txtEq_TypeCode(index).SetFocus
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEQ_Type_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ctlPrinttoFile_BeforePrint()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim pCondition As String
   Dim separateChar As String
   separateChar = ""
   If Len(Trim$(txtBudgetYear.Text)) > 0 Then
      pCondition = pCondition & separateChar & lblBudgetYear.Caption & " " & txtBudgetYear.Text
      separateChar = ","
   End If
   If Len(Trim$(txtOrgName(0).Text)) > 0 Then
      pCondition = pCondition & separateChar & lblOrg(0).Caption & ":" & mskOrgCode(0).Text & " " & txtOrgName(0).Text
      separateChar = ","
   End If
   If Len(Trim$(txtOrgName(1).Text)) > 0 Then
      pCondition = pCondition & lblOrg(1).Caption & " " & mskOrgCode(1).Text & " " & txtOrgName(1).Text
      separateChar = ","
   End If
   If Len(Trim$(txtEq_TypeCode(0).Text)) > 0 Then
      pCondition = pCondition & separateChar & lblEqType(0).Caption & ":" & txtEq_TypeCode(0).Text & " " & txtEq_TypeName(0).Text
      separateChar = ","
   End If
   
   If Len(Trim$(txtEq_TypeCode(1).Text)) > 0 Then
      pCondition = pCondition & " " & separateChar & lblEqType(1).Caption & " " & txtEq_TypeCode(1).Text & " " & txtEq_TypeName(1).Text
   End If
   
   ctlPrintToFile.ReportCondition = pCondition
   
   ctlPrintToFile.UseDefault = False
   ctlPrintToFile.fontSize = 11 '8
   ctlPrintToFile.MarginLeft = 700
   ctlPrintToFile.MarginRight = 700
   ctlPrintToFile.GridData = grdData
   ctlPrintToFile.DGrd = mGrdEx
   ctlPrintToFile.GridArr = mAGrd
   ctlPrintToFile.ReportName = FORM_TITLE
   ctlPrintToFile.SCREEN_NO = mScreenNo
   ctlPrintToFile.PrintColumn = 15
   ctlPrintToFile.HeaderFormat = "^6|^14|^7|^14|^10|^14|^7|^8|^9|^7|^6|^9|^9|^9|^7;"
   Call ctlPrintToFile.ReadyPrint
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "ctlPrinttoFile_BeforePrint")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub Form_Activate()
On Error GoTo ErrHandle

   frmMain.cStatusBar1.FormNo = SCREENNO(MODULE_NAME)
   frmMain.lblScreenName.Caption = FORM_TITLE
'   txtBudgetYear.SetFocus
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
   Set mAGrd = New CGrdArray
   Set mGrdEx = New CGridEX
   Call mLock.init(Me)

   mScreenNo = SCREENNO(MODULE_NAME) & "-" & gCurrBudgetEquipType
   ctlPrintToFile.SCREEN_NO = mScreenNo
   Call InitForm_Style(Me, True, True, True)
   Call SETUI
   Call InitGridDetail
   
   ctlPrintToFile.Enabled = False
   
   txtBudgetYear.Text = gUser.Default_Budget_Year
   mskOrgCode(0).Text = Format_Org(gUser.ORG_FULLCODE)
   txtOrgName(0).Text = gUser.ORG_NAME
   mskOrgCode(0).tag = gUser.ORG_ID

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mLock = Nothing
   Set mAGrd = Nothing
   Set mGrdEx = Nothing

   Set frmEMSS396 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function E5_SrhPlanRepairApp() As Boolean
On Error GoTo ErrHandle

   Dim i As Long
   Dim j As Long
   Dim lngRecordCount As Long
   Dim lngRow As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim strServiceOption As String
   Dim lngRetCode As Long
   Dim Es1 As Double
   Dim Es2 As Double
   Dim strRetMsg As String
   Dim pData() As String
   Dim aStart() As Long
   Dim aString() As String
   Dim aEof() As Boolean
   Dim strLike As String

   Dim strDate0 As String
   Dim strDate1 As String
   Dim strOrgCode0 As String
   Dim strOrgCode1 As String
   Dim strTypeCode0 As String
   Dim strTypeCode1 As String
   Dim lngSumRec As Long

   E5_SrhPlanRepairApp = False

   strServiceName = "E5_SrhPlanRepairApp"

   mAGrd.Clear
   mGrdEx.Rebind
   lngSin = gSASc.SASDAlloc

   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "PLAN_OWNER_ORG", "1") Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_YEAR", txtBudgetYear.Text) Then
      GoTo BEFORE_EXIT
   End If
   If cboStatus.listindex > 0 Then
      If Not SASDAddVar(gSASc, lngSin, "STATUS", IIf(cboStatus.listindex = 1, "A", IIf(cboStatus.listindex = 2, "A", "D"))) Then
         GoTo BEFORE_EXIT
      End If
   End If
   If cboStatus.listindex = 2 Then
      If Not SASDAddVar(gSASc, lngSin, "FLAG_ONWER_REPAIR", "Y") Then
         GoTo BEFORE_EXIT
      End If
   ElseIf cboStatus.listindex = 3 Then
      If Not SASDAddVar(gSASc, lngSin, "FLAG_ONWER_REPAIR", "N") Then
         GoTo BEFORE_EXIT
      End If
   End If
   strOrgCode1 = Format_OrgAddress(mskOrgCode(1).Text, False)
   If mskOrgCode(0).Text <> gConstOrgAddressFormat Then
      strOrgCode0 = Format_OrgAddress(mskOrgCode(0).Text, False)
      If mskOrgCode(1).Text = gConstOrgAddressFormat Then
         strOrgCode1 = strOrgCode0
      End If
   Else
      strOrgCode0 = ""
      strOrgCode1 = ""
   End If
   If Len(Trim$(strOrgCode0)) > 0 Then
      If Not SASDAddVar(gSASc, lngSin, "ORG_CODE_SCODE_FROM", strOrgCode0) Then
         GoTo BEFORE_EXIT
      End If
   End If
   If Len(Trim$(strOrgCode1)) > 0 Then
      If Not SASDAddVar(gSASc, lngSin, "ORG_CODE_SCODE_TO", strOrgCode1) Then
         GoTo BEFORE_EXIT
      End If
   End If
   strTypeCode0 = Trim$(txtEq_TypeCode(0).Text)
   strTypeCode1 = Trim$(txtEq_TypeCode(1).Text)
   If Len(strTypeCode0) > 0 And Len(strTypeCode1) = 0 Then
      strTypeCode1 = strTypeCode0
   End If
   If Len(Trim$(strTypeCode0)) > 0 Then
      If Not SASDAddVar(gSASc, lngSin, "EQ_TYPE_CODE_FROM", strTypeCode0) Then
         GoTo BEFORE_EXIT
      End If
   End If
   If Len(Trim$(strTypeCode1)) > 0 Then
      If Not SASDAddVar(gSASc, lngSin, "EQ_TYPE_CODE_TO", strTypeCode1) Then
         GoTo BEFORE_EXIT
      End If
   End If
   If Not SASDAddVar(gSASc, lngSin, "FLAG_ORDER", "2") Then 'order by org
      GoTo BEFORE_EXIT
   End If
      
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_List(gSASc, lngSout, lngRetCode, strRetMsg, True) Then
      GoTo BEFORE_EXIT
   End If
   
   If lngRetCode > 0 Then GoTo BEFORE_EXIT

   mSum = 0
   lngRecordCount = val(gSASc.SASDGetValue(lngSout, "ROW_COUNT"))
   ReDim pData(C_COLUMN - 1) As String
   ReDim aStart(C_COLUMN - 1) As Long
   ReDim aString(C_COLUMN - 1) As String
   ReDim aEof(C_COLUMN - 1) As Boolean

   For i = 0 To C_COLUMN - 1
      aStart(i) = 1
   Next i
   aString(C_ORG_CODE_SCODE) = SASDGetValue(gSASc, lngSout, "ORG_CODE_SCODE")
   aString(C_ORG_NAME) = SASDGetValue(gSASc, lngSout, "ORG_NAME")
   aString(C_OWNER_ORG_CODE) = SASDGetValue(gSASc, lngSout, "OWNER_ORG_CODE")
   aString(C_OWNER_ORG_NAME) = SASDGetValue(gSASc, lngSout, "OWNER_ORG_NAME")
   aString(C_DOH_NO) = SASDGetValue(gSASc, lngSout, "DOH_NO")
   aString(C_EQ_MAKE_MODEL) = SASDGetValue(gSASc, lngSout, "EQ_MAKE_MODEL")
   aString(C_EFFORT) = SASDGetValue(gSASc, lngSout, "EFFORT")
   aString(C_EST_REPAIR_EXPENSE) = SASDGetValue(gSASc, lngSout, "EST_REPAIR_EXPENSE")
   aString(C_EST_PART_EXPENSE) = SASDGetValue(gSASc, lngSout, "EST_PART_EXPENSE")
   aString(C_STATUS) = SASDGetValue(gSASc, lngSout, "STATUS")
   aString(C_FLAG_YEARLY) = SASDGetValue(gSASc, lngSout, "FLAG_YEARLY")
   aString(C_ORG_CODE_REPAIR) = SASDGetValue(gSASc, lngSout, "ORG_CODE_REPAIR")
   aString(C_APPROVE_DATE) = SASDGetValue(gSASc, lngSout, "APPROVE_DATE")
   aString(C_EQ_TYPE_NAME) = SASDGetValue(gSASc, lngSout, "EQ_TYPE_NAME")
   aString(C_EQ_CAP_NAME) = SASDGetValue(gSASc, lngSout, "EQ_CAP_NAME")
   aString(C_START_YEAR) = SASDGetValue(gSASc, lngSout, "START_YEAR")
   aString(C_METER) = SASDGetValue(gSASc, lngSout, "METER")
   aString(C_EXCEED) = SASDGetValue(gSASc, lngSout, "EXCEED")
   aString(C_FINANCE) = SASDGetValue(gSASc, lngSout, "FINANCIAL_AMOUNT")
   
   For i = 0 To lngRecordCount - 1
      pData(C_ORG_CODE_SCODE) = GetParam(aString(C_ORG_CODE_SCODE), aStart(C_ORG_CODE_SCODE), aEof(C_ORG_CODE_SCODE))
      pData(C_ORG_CODE_SCODE) = Left$(pData(C_ORG_CODE_SCODE), 3) & "-" & Right$(pData(C_ORG_CODE_SCODE), 2)
      
      pData(C_ORG_CODE_REPAIR) = GetParam(aString(C_ORG_CODE_REPAIR), aStart(C_ORG_CODE_REPAIR), aEof(C_ORG_CODE_REPAIR))
      pData(C_ORG_CODE_REPAIR) = Left$(pData(C_ORG_CODE_REPAIR), 3) & "-" & Right$(pData(C_ORG_CODE_REPAIR), 2)
      
      pData(C_ORG_NAME) = GetParam(aString(C_ORG_NAME), aStart(C_ORG_NAME), aEof(C_ORG_NAME))
      pData(C_DOH_NO) = Format_Machine(GetParam(aString(C_DOH_NO), aStart(C_DOH_NO), aEof(C_DOH_NO)), True)
      pData(C_EQ_MAKE_MODEL) = GetParam(aString(C_EQ_MAKE_MODEL), aStart(C_EQ_MAKE_MODEL), aEof(C_EQ_MAKE_MODEL))
      pData(C_EFFORT) = GetParam(aString(C_EFFORT), aStart(C_EFFORT), aEof(C_EFFORT))
      pData(C_EFFORT) = Format_Number(pData(C_EFFORT), 0, True)
      pData(C_EST_REPAIR_EXPENSE) = GetParam(aString(C_EST_REPAIR_EXPENSE), aStart(C_EST_REPAIR_EXPENSE), aEof(C_EST_REPAIR_EXPENSE))
      Es1 = val(pData(C_EST_REPAIR_EXPENSE))
      pData(C_EST_REPAIR_EXPENSE) = Format_Number(pData(C_EST_REPAIR_EXPENSE), 2, True)
      pData(C_EST_PART_EXPENSE) = GetParam(aString(C_EST_PART_EXPENSE), aStart(C_EST_PART_EXPENSE), aEof(C_EST_PART_EXPENSE))
      Es2 = val(pData(C_EST_PART_EXPENSE))
      pData(C_EST_PART_EXPENSE) = Format_Number(pData(C_EST_PART_EXPENSE), 2, True)
      
      pData(C_STATUS) = ShowStatus(GetParam(aString(C_STATUS), aStart(C_STATUS), aEof(C_STATUS)))
      
      pData(C_BUD_GET_APP) = Format_Number("" & (Es1 + Es2), 2, True)
      
      pData(C_FINANCE) = GetParam(aString(C_FINANCE), aStart(C_FINANCE), aEof(C_FINANCE))
      pData(C_FINANCE) = Format_Number(pData(C_FINANCE), 2, True)
      
      pData(C_OWNER_ORG_CODE) = GetParam(aString(C_OWNER_ORG_CODE), aStart(C_OWNER_ORG_CODE), aEof(C_OWNER_ORG_CODE))
      pData(C_OWNER_ORG_CODE) = Left$(pData(C_OWNER_ORG_CODE), 3) & "-" & Right$(pData(C_OWNER_ORG_CODE), 2)
      
      pData(C_OWNER_ORG_NAME) = GetParam(aString(C_OWNER_ORG_NAME), aStart(C_OWNER_ORG_NAME), aEof(C_OWNER_ORG_NAME))
      
      pData(C_FLAG_YEARLY) = IIf(GetParam(aString(C_FLAG_YEARLY), aStart(C_FLAG_YEARLY), aEof(C_FLAG_YEARLY)) = "Y", "ประจำปี", "ระหว่างปี")
      pData(C_APPROVE_DATE) = GetParam(aString(C_APPROVE_DATE), aStart(C_APPROVE_DATE), aEof(C_APPROVE_DATE))
      pData(C_APPROVE_DATE) = ThaiDate(pData(C_APPROVE_DATE), True)
      pData(C_EQ_TYPE_NAME) = GetParam(aString(C_EQ_TYPE_NAME), aStart(C_EQ_TYPE_NAME), aEof(C_EQ_TYPE_NAME))
      pData(C_EQ_CAP_NAME) = GetParam(aString(C_EQ_CAP_NAME), aStart(C_EQ_CAP_NAME), aEof(C_EQ_CAP_NAME))
      pData(C_START_YEAR) = GetParam(aString(C_START_YEAR), aStart(C_START_YEAR), aEof(C_START_YEAR))
      pData(C_METER) = GetParam(aString(C_METER), aStart(C_METER), aEof(C_METER))
      pData(C_METER) = Format_Number(pData(C_METER), 0, True)
      pData(C_EXCEED) = GetParam(aString(C_EXCEED), aStart(C_EXCEED), aEof(C_EXCEED))
      If Not mAGrd.Add(pData) Then
         GoTo BEFORE_EXIT
      End If
   Next i

   mGrdEx.Rebind

   E5_SrhPlanRepairApp = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "E5_SrhPlanRepairApp")
   err.Raise gErrhandler.LastErrNo, "E5_SrhPlanRepairApp", gErrhandler.LastErrMsg
End Function
Private Function ShowStatus(pStatus As String) As String
   Select Case pStatus
      Case "W"
         ShowStatus = "รออนุมัติ"
      Case "A"
         ShowStatus = "อนุมัติ"
      Case "D"
         ShowStatus = "ไม่อนุมัติ"
      Case "X"
         ShowStatus = "ยกเลิกอนุมัติ"
   End Select
End Function
Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
Dim IsFromSetFocus As Boolean
   ValidateData = False

   If Not Validate_Year(txtBudgetYear, True) Then
      mLock.UnlockUI
      If txtBudgetYear.Enabled Then txtBudgetYear.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not Global_Validate_OrgCode_FromTo(mskOrgCode(0), mskOrgCode(1), txtOrgName(0), txtOrgName(1), False, IsFromSetFocus) Then
      mLock.UnlockUI
      If IsFromSetFocus Then
         If mskOrgCode(0).Enabled Then mskOrgCode(0).SetFocus
      Else
         If mskOrgCode(1).Enabled Then mskOrgCode(1).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not Global_Validate_EQ_Type_Code_FromTo(txtEq_TypeCode(0), txtEq_TypeCode(1), txtEq_TypeName(0), txtEq_TypeName(1), False, IsFromSetFocus) Then
      mLock.UnlockUI
      If IsFromSetFocus Then
         If txtEq_TypeCode(0).Enabled Then txtEq_TypeCode(0).SetFocus
      Else
         If txtEq_TypeCode(1).Enabled Then txtEq_TypeCode(1).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Sub mskOrgCode_Change(index As Integer)
On Error GoTo ErrHandle

   txtOrgName(index).Text = ""
   mskOrgCode(index).tag = ""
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

   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If

   If Not ValidateOrgCode(index) Then
      GoTo BEFORE_EXIT
   End If
   If Not GetOrg(index) Then
      Me.Enabled = True
      If mskOrgCode(index).Enabled Then
         mskOrgCode(index).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   Me.Enabled = True
   If mskOrgCode(index).Enabled Then
      Call SetHighLightMaskEdBox(mskOrgCode(index))
   End If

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

Private Function GetOrg(index As Integer) As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim sData As String
   Dim strData As String
   Dim mServiceName As String
   Dim strOrgCode As String
   Dim strOrgSubCode As String
   Dim strTemp As String

   GetOrg = False

   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   strTemp = ReplaceMask(mskOrgCode(index).Text)
   strOrgCode = Left$(strTemp, 3)
   If Len(strTemp) = 5 Then
      strOrgSubCode = Right$(strTemp, 2)
   Else
      strOrgSubCode = "00"
      mskOrgCode(index).Text = strOrgCode & "-" & strOrgSubCode
   End If

   If Not SASDAddVar(gSASc, pSASD, "ORG_CODE", strOrgCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_SUBCODE", strOrgSubCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_INT_TYPE", "I") Then GoTo BEFORE_EXIT

   mServiceName = "E1_GetOrg"
   If Not CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Get(gSASc, rcode, , , , "หน่วยงาน") Then
      GoTo BEFORE_EXIT
   End If

   strData = SASDGetValue(gSASc, rcode, "ORG_NAME")
   mskOrgCode(index).tag = SASDGetValue(gSASc, rcode, "ORG_ID")
   txtOrgName(index).Text = strData

   GetOrg = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetOrg")
   err.Raise gErrhandler.LastErrNo, "GetOrg", gErrhandler.LastErrMsg
End Function

Private Function GetEquipType(index As Integer) As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim lngCode As Long
   Dim strMsg As String
   Dim strServiceName As String

   GetEquipType = False

   strServiceName = "E1_GetEquipType"

   lngSin = gSASc.SASDAlloc
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, lngSin, "EQ_TYPE_CODE", Trim$(txtEq_TypeCode(index).Text)) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   Call SASDGet_Return(gSASc, lngSout, lngCode, strMsg)

   If Not SASDShow_Return_Get(gSASc, lngSout, , , True) Then
      GoTo BEFORE_EXIT
   End If

   txtEq_TypeName(index).Text = SASDGetValue(gSASc, lngSout, "EQ_TYPE_NAME")

   GetEquipType = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetEquipType")
   err.Raise gErrhandler.LastErrNo, "GetEquipType", gErrhandler.LastErrMsg
End Function

Private Function ValidateOrgCode(index As Integer) As Boolean
On Error GoTo ErrHandle

   Dim strOrg As String
   Dim strCaption As String

   ValidateOrgCode = False

   If index = 0 Then
      strCaption = "จากหน่วยงาน"
   Else
      strCaption = "ถึงหน่วยงาน"
   End If

   If index <> 0 And mskOrgCode(index).Text = gConstOrgAddressFormat Then
      ValidateOrgCode = True
      GoTo BEFORE_EXIT
   End If

   If mskOrgCode(index).Text <> gConstOrgAddressFormat Then
      strOrg = ReplaceMask(mskOrgCode(index).Text)
      If Len(strOrg) <> 3 And Len(strOrg) <> 5 Then
         MsgBox GetMsg(Invalid_Data, strCaption), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If mskOrgCode(index).Enabled Then
            mskOrgCode(index).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If

   ValidateOrgCode = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateOrgCode")
   err.Raise gErrhandler.LastErrNo, "ValidateOrgCode", gErrhandler.LastErrMsg
End Function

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

Private Sub txtBudgetYear_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtBudgetYear)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBudgetYear_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle

If mAGrd.ItemCount > 0 Then
   mAGrd.Clear
   mGrdEx.Rebind
End If

ctlPrintToFile.Enabled = False
ctlPrintToFile.ClearField

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Sub txtEQ_TypeCode_Change(index As Integer)
On Error GoTo ErrHandle

   txtEq_TypeName(index).Text = ""
   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEQ_TypeCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEQ_TypeCode_GotFocus(index As Integer)
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtEq_TypeCode(index))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEQ_TypeCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEQ_TypeCode_KeyPress(index As Integer, KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If

   If Len(Trim$(txtEq_TypeCode(index).Text)) = 0 Then
      GoTo BEFORE_EXIT
   End If

   If Not Global_Validate_EQ_TypeCode(txtEq_TypeCode(index), txtEq_TypeName(index), "รหัสประเภทเครื่องจักรกล", True) Then
      Me.Enabled = True
      If txtEq_TypeCode(index).Enabled Then
         txtEq_TypeCode(index).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   If Not GetEquipType(index) Then
      GoTo BEFORE_EXIT
      Me.Enabled = True
      If txtEq_TypeCode(index).Enabled Then
         txtEq_TypeCode(index).SetFocus
      End If
   End If

   Me.Enabled = True
   If txtEq_TypeCode(index).Enabled Then
      Call SetHighLightTextBox(txtEq_TypeCode(index))
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEQ_TypeCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

