VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmEMSS144 
   BackColor       =   &H80000014&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   8400
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   15240
   LinkTopic       =   "Form1"
   ScaleHeight     =   8400
   ScaleWidth      =   15240
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame fraToFile 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00FF0000&
      Height          =   525
      Left            =   5625
      TabIndex        =   29
      Top             =   6570
      Width           =   3825
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลง File :"
         Height          =   285
         Left            =   90
         TabIndex        =   32
         Top             =   150
         Width           =   1095
      End
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Height          =   375
         Left            =   3390
         TabIndex        =   31
         Top             =   120
         Width           =   375
      End
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1110
         TabIndex        =   30
         Top             =   150
         Width           =   2265
         _ExtentX        =   3995
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   14737632
         DisableForeColor=   16777215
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
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   3360
      TabIndex        =   10
      Top             =   6675
      Width           =   1065
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2250
      TabIndex        =   9
      Top             =   6675
      Width           =   1065
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1110
      TabIndex        =   8
      Top             =   6675
      Width           =   1065
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   7
      Top             =   6675
      Width           =   1065
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   4470
      TabIndex        =   11
      Top             =   6675
      Width           =   1065
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6585
      Left            =   0
      TabIndex        =   14
      Top             =   0
      Width           =   11715
      Begin VB.Frame Frame1 
         BackColor       =   &H00FFFFFF&
         Caption         =   "รายชื่อคณะกรรมการตรวจสอบพัสดุคงคลัง ประจำปี"
         Height          =   5190
         Left            =   150
         TabIndex        =   26
         Top             =   780
         Width           =   11415
         Begin VB.CheckBox chkStatus 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ใช้งาน"
            Height          =   255
            Left            =   2280
            TabIndex        =   37
            Top             =   2445
            Width           =   795
         End
         Begin VB.ComboBox cboComm3_Name 
            BackColor       =   &H00FFFFFF&
            Height          =   315
            Left            =   2280
            TabIndex        =   5
            Text            =   "cboComm3_Name"
            Top             =   1290
            Width           =   2850
         End
         Begin VB.ComboBox cboComm2_Name 
            BackColor       =   &H00FFFFFF&
            Height          =   315
            Left            =   2280
            TabIndex        =   3
            Text            =   "cboComm2_Name"
            Top             =   870
            Width           =   2850
         End
         Begin VB.ComboBox cboComm1_Name 
            BackColor       =   &H00FFFFFF&
            Height          =   315
            Left            =   2280
            TabIndex        =   1
            Text            =   "cboComm1_Name"
            Top             =   450
            Width           =   2850
         End
         Begin EMS.SmartTextBox txtComm1_Pos 
            Height          =   315
            Left            =   6420
            TabIndex        =   2
            TabStop         =   0   'False
            Top             =   480
            Width           =   2550
            _ExtentX        =   4498
            _ExtentY        =   556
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
         Begin EMS.SmartTextBox txtComm2_Pos 
            Height          =   315
            Left            =   6420
            TabIndex        =   4
            TabStop         =   0   'False
            Top             =   900
            Width           =   2550
            _ExtentX        =   4498
            _ExtentY        =   556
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
         Begin EMS.SmartTextBox txtComm3_Pos 
            Height          =   315
            Left            =   6420
            TabIndex        =   6
            TabStop         =   0   'False
            Top             =   1320
            Width           =   2550
            _ExtentX        =   4498
            _ExtentY        =   556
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
         Begin EMS.SmartTextBox txtRemark 
            Height          =   315
            Left            =   2280
            TabIndex        =   38
            Top             =   2070
            Width           =   6705
            _ExtentX        =   11827
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxLength       =   250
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
         Begin VB.Label lblStatus 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "สถานะ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1740
            TabIndex        =   40
            Top             =   2445
            Width           =   465
         End
         Begin VB.Label lblRemark 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "หมายเหตุ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1530
            TabIndex        =   39
            Top             =   2085
            Width           =   675
         End
         Begin VB.Label lblComm3 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "กรรมการ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1530
            TabIndex        =   36
            Top             =   1335
            Width           =   660
         End
         Begin VB.Label lblComm3_Pos 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5745
            TabIndex        =   35
            Top             =   1335
            Width           =   600
         End
         Begin VB.Label lblComm2_Pos 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5760
            TabIndex        =   34
            Top             =   915
            Width           =   600
         End
         Begin VB.Label lblComm2 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "กรรมการ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1545
            TabIndex        =   33
            Top             =   915
            Width           =   660
         End
         Begin VB.Label lblComm1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ประธานกรรมการ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   990
            TabIndex        =   28
            Top             =   495
            Width           =   1215
         End
         Begin VB.Label lblComm1_Pos 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5760
            TabIndex        =   27
            Top             =   495
            Width           =   600
         End
      End
      Begin EMS.SmartTextBox txtYear 
         Height          =   315
         Left            =   5640
         TabIndex        =   0
         Top             =   360
         Width           =   765
         _ExtentX        =   1349
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
         MaxLength       =   4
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
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   435
         Left            =   60
         TabIndex        =   16
         Top             =   6030
         Width           =   11535
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   600
            TabIndex        =   17
            TabStop         =   0   'False
            Top             =   135
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            BackColor       =   14737632
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
            MaxValue        =   0
            MaxLength       =   32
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
         Begin EMS.SmartTextBox txtCreateDate 
            Height          =   315
            Left            =   3300
            TabIndex        =   18
            TabStop         =   0   'False
            Top             =   135
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   556
            Alignment       =   2
            BackColor       =   14737632
            BorderWidth     =   0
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
         Begin EMS.SmartTextBox txtUpdateUser 
            Height          =   315
            Left            =   6240
            TabIndex        =   19
            TabStop         =   0   'False
            Top             =   135
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            BackColor       =   14737632
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
            MaxValue        =   0
            MaxLength       =   32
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
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9300
            TabIndex        =   20
            TabStop         =   0   'False
            Top             =   135
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   556
            Alignment       =   2
            BackColor       =   14737632
            BorderWidth     =   0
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
         Begin VB.Label Label2 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   255
            Left            =   60
            TabIndex        =   24
            Top             =   180
            Width           =   555
         End
         Begin VB.Label Label4 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2640
            TabIndex        =   23
            Top             =   180
            Width           =   855
         End
         Begin VB.Label Label5 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8340
            TabIndex        =   22
            Top             =   180
            Width           =   915
         End
         Begin VB.Label Label6 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   255
            Left            =   5520
            TabIndex        =   21
            Top             =   180
            Width           =   735
         End
      End
      Begin VB.Label lblYear 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ปีงบประมาณ"
         ForeColor       =   &H000000FF&
         Height          =   195
         Left            =   4740
         TabIndex        =   25
         Top             =   360
         Width           =   870
      End
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9525
      TabIndex        =   12
      Top             =   6675
      Visible         =   0   'False
      Width           =   1065
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10650
      TabIndex        =   13
      Top             =   6675
      Visible         =   0   'False
      Width           =   1065
   End
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   0
      Top             =   7230
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      Filter          =   "*.txt"
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10650
      TabIndex        =   15
      Top             =   6675
      Width           =   1065
   End
End
Attribute VB_Name = "frmEMSS144"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmEMSS144"
Private Const SCREEN_ID = "EMSS144"
Private Const TITLE_NAME = "ข้อมูลคณะกรรมการตรวจสอบพัสดุคงคลังประจำปี"
Private Const FilterPic = "CSV (*.csv)|*.csv|Text (*.txt)|*.txt"

Private mLock As clsLockUI
Private mCArray As CgrdArray
Private mCArray_Committee As CgrdArray
Private mCGridEx As CGridEX
Private iMode As Enum_ScrMode
Private CurrentRow As Long
Private CommitteeID As String
Private mOldBudgetYear As String
Private mClsReport As clsReport
Private mErrCode As Long

Private Const CONST_COL_COUNT = 16
Private Const CONST_COL_COUNT_COMMITTEE = 30

Private Enum COL
   Card_ID = 0
   FullName
   Officer_Type
   Position_Name
   Status
   Org_ID
   T_Name
   First_Name
   Last_Name
   Position_Code
   Remark
   Create_User
   Create_Date
   Update_User
   Update_Date
   Officer_ID
End Enum

Private Enum FIELD
   Audit_Comm_ID = 0
   Org_ID
   Year_Budget
   Comm1_ID
   Title_Name_1
   First_Name_1
   Last_Name_1
   Full_Name_1
   Pos_Code_1
   Pos_Name_1
   Comm2_ID
   TITLE_NAME_2
   First_Name_2
   Last_Name_2
   Full_Name_2
   Pos_Code_2
   Pos_Name_2
   Comm3_ID
   Title_Name_3
   First_Name_3
   Last_Name_3
   Full_Name_3
   Pos_Code_3
   Pos_Name_3
   Remark
   Status
   Create_User
   Create_Date
   Update_User
   Update_Date
End Enum

'==================================== SUB PROGRAM ==============================

Private Sub ClearFieldNonHeader()
On Error GoTo ErrHandle
   Dim obj As control
   For Each obj In Me
       If (TypeOf obj Is SmartTextBox) And obj.Name <> txtYear.Name Then
           obj.Text = ""
       End If
       
      If TypeOf obj Is ComboBox Then
         obj.listindex = -1
         obj.Text = ""
      End If
      
      If TypeOf obj Is CheckBox Then
         obj.value = False
      End If
   Next obj
   CommitteeID = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearFieldNonHeader")
   Err.Raise gErrhandler.LastErrNo, "ClearFieldNonHeader", gErrhandler.LastErrMsg
End Sub
Private Sub ClearField()
On Error GoTo ErrHandle
   Call ClearFieldNonHeader
   txtYear.Text = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub SetControl(pFlag As Boolean)
On Error GoTo ErrHandle

   Dim obj As control

   
   cboComm1_Name.enabled = pFlag
   cboComm2_Name.enabled = pFlag
   cboComm3_Name.enabled = pFlag
'   txtComm1_Pos.Locked = Not pFlag
'   txtComm2_Pos.Locked = Not pFlag
'   txtComm3_Pos.Locked = Not pFlag
'   txtComm1_Pos.enabled = pFlag
'   txtComm2_Pos.enabled = pFlag
'   txtComm3_Pos.enabled = pFlag
   chkStatus.enabled = pFlag
   txtRemark.Locked = Not pFlag

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetControl")
   Err.Raise gErrhandler.LastErrNo, "SetButton", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
   ValidateData = False
'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@
'@@@@@  Check Null  @@@@@  Check Null  @@@@@  Check Null  @@@@@  Check Null  @@@@@  Check Null  @
'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@
   
   If Trim$(txtYear.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblyear.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If GetListIndexByText(cboComm1_Name) = -1 Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblComm1.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      cboComm1_Name.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If GetListIndexByText(cboComm2_Name) = -1 Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblComm2.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      cboComm2_Name.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If GetListIndexByText(cboComm3_Name) = -1 Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblComm3.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      cboComm3_Name.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If cboComm1_Name.Text = cboComm2_Name.Text Then
      Call GetResMsg(0, GetMsg(Duplicate_Data, lblComm2.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      cboComm2_Name.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   
   If cboComm3_Name.Text = cboComm2_Name.Text Then
      Call GetResMsg(0, GetMsg(Duplicate_Data, lblComm3.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      cboComm3_Name.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   
   If cboComm1_Name.Text = cboComm3_Name.Text Then
      Call GetResMsg(0, GetMsg(Duplicate_Data, lblComm3.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      cboComm3_Name.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   
   ValidateData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub SelectFile()
On Error GoTo ErrHandle

   Dim PathName As String

   cmdDialog.filename = ""
   cmdDialog.DialogTitle = "ระบุชื่อ File"
   cmdDialog.InitDir = gAppPathReport
   cmdDialog.DefaultExt = "csv"
   cmdDialog.Flags = cdlOFNOverwritePrompt
   cmdDialog.Filter = FilterPic
   cmdDialog.FilterIndex = 1
   cmdDialog.ShowSave
   PathName = cmdDialog.filename

   If PathName = "" Then
      txtToFile.Text = ""
      chkToFile.value = Unchecked
      cmdToFile.enabled = False
      GoTo BEFORE_EXIT
   Else
      txtToFile.Text = PathName
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectFile")
   Err.Raise gErrhandler.LastErrNo, "SelectFile", gErrhandler.LastErrMsg
End Sub

Private Function LoadDataCombo() As Boolean
On Error GoTo ErrHandle
   
   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim sData As String
   Dim pData(CONST_COL_COUNT) As String
   Dim i As Long
   
   Dim Org_ID As String
   
   'ข้อมูลสำหรับเก็บลง pipe
   Dim out_OFFICER_ID As String
   Dim out_CARD_ID As String
   Dim out_Org_ID As String
   Dim out_TitleName As String
   Dim out_FirstName As String
   Dim out_LastName As String
   Dim out_OfficerType As String
   Dim out_PositionCode As String
   Dim out_PositionName As String
   Dim out_Remark As String
   Dim out_Status As String
   Dim out_CreateUser As String
   Dim out_CreateDate As String
   Dim out_UpdateUser As String
   Dim out_UpdateDate As String
   
   'ตัวเลขบอกลำดับข้อมูลบน pipe
   Dim lng_OFFICER_ID As Long
   Dim lng_CARD_ID As Long
   Dim lng_Org_ID As Long
   Dim lng_TitleName As Long
   Dim lng_FirstName As Long
   Dim lng_LastName As Long
   Dim lng_OfficerType As Long
   Dim lng_PositionCode As Long
   Dim lng_PositionName As Long
   Dim lng_Remark As Long
   Dim lng_Status As Long
   Dim lng_CreateUser As Long
   Dim lng_CreateDate As Long
   Dim lng_UpdateUser As Long
   Dim lng_UpdateDate As Long
   Dim blnEOF As Boolean

   LoadDataCombo = False

   Call mCArray.init(CONST_COL_COUNT)
   mCArray.Clear
   
   cboComm1_Name.Clear
   cboComm2_Name.Clear
   cboComm3_Name.Clear

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
   
   Org_ID = gUser.Org_ID
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", Org_ID) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, "E1_LstOfficer", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   out_OFFICER_ID = SASDGetValue(gSaSc, rcode, "OFFICER_ID")
   out_CARD_ID = SASDGetValue(gSaSc, rcode, "CARD_ID")
   out_Org_ID = SASDGetValue(gSaSc, rcode, "ORG_ID")
   out_TitleName = SASDGetValue(gSaSc, rcode, "TITLE_NAME")
   out_FirstName = SASDGetValue(gSaSc, rcode, "FIRST_NAME")
   out_LastName = SASDGetValue(gSaSc, rcode, "LAST_NAME")
   out_OfficerType = SASDGetValue(gSaSc, rcode, "OFFICER_TYPE")
   out_PositionCode = SASDGetValue(gSaSc, rcode, "POS_CODE")
   out_PositionName = SASDGetValue(gSaSc, rcode, "POS_NAME")
   out_Remark = SASDGetValue(gSaSc, rcode, "REMARK")
   out_Status = SASDGetValue(gSaSc, rcode, "STATUS")
   out_CreateUser = SASDGetValue(gSaSc, rcode, "CREATE_USER")
   out_CreateDate = SASDGetValue(gSaSc, rcode, "CREATE_DATETIME")
   out_UpdateUser = SASDGetValue(gSaSc, rcode, "UPDATE_USER")
   out_UpdateDate = SASDGetValue(gSaSc, rcode, "UPDATE_DATETIME")
   Rowcount = val(SASDGetValue(gSaSc, rcode, ROW_COUNT))
   
   lng_OFFICER_ID = 1
   lng_CARD_ID = 1
   lng_Org_ID = 1
   lng_TitleName = 1
   lng_FirstName = 1
   lng_LastName = 1
   lng_OfficerType = 1
   lng_PositionCode = 1
   lng_PositionName = 1
   lng_Remark = 1
   lng_Status = 1
   lng_CreateUser = 1
   lng_CreateDate = 1
   lng_UpdateUser = 1
   lng_UpdateDate = 1
   
   For i = 0 To Rowcount - 1
      pData(COL.Card_ID) = Trim$(GetParam(out_CARD_ID, lng_CARD_ID, blnEOF))
      pData(COL.Org_ID) = Trim$(GetParam(out_Org_ID, lng_Org_ID, blnEOF))
      pData(COL.T_Name) = Trim$(GetParam(out_TitleName, lng_TitleName, blnEOF))
      pData(COL.First_Name) = Trim$(GetParam(out_FirstName, lng_FirstName, blnEOF))
      pData(COL.Last_Name) = Trim$(GetParam(out_LastName, lng_LastName, blnEOF))
      
      pData(COL.FullName) = modUtil.FormatFullName(pData(COL.T_Name), pData(COL.First_Name), pData(COL.Last_Name))
      
      pData(COL.Officer_Type) = Trim$(GetParam(out_OfficerType, lng_OfficerType, blnEOF))
      Select Case pData(COL.Officer_Type)
         Case "G": pData(COL.Officer_Type) = modConstants.GOV_OFFICER_NAME
         Case "C": pData(COL.Officer_Type) = modConstants.CON_OFFICER_NAME
         Case "E": pData(COL.Officer_Type) = modConstants.EMP_OFFICER_NAME
         Case "T": pData(COL.Officer_Type) = modConstants.TEMP_OFFICER_NAME
      End Select
      
      pData(COL.Position_Code) = Trim$(GetParam(out_PositionCode, lng_PositionCode, blnEOF))
      pData(COL.Position_Name) = Trim$(GetParam(out_PositionName, lng_PositionName, blnEOF))
      pData(COL.Remark) = Trim$(GetParam(out_Remark, lng_Remark, blnEOF))
      

   
      pData(COL.Create_User) = Trim$(GetParam(out_CreateUser, lng_CreateUser, blnEOF))
      pData(COL.Create_Date) = Trim$(GetParam(out_CreateDate, lng_CreateDate, blnEOF))
      pData(COL.Update_User) = Trim$(GetParam(out_UpdateUser, lng_UpdateUser, blnEOF))
      pData(COL.Update_Date) = Trim$(GetParam(out_UpdateDate, lng_UpdateDate, blnEOF))
      
      pData(COL.FullName) = modUtil.FormatFullName(pData(COL.T_Name), pData(COL.First_Name), pData(COL.Last_Name))
      pData(COL.FullName) = modUtil.FormatFullName(pData(COL.T_Name), pData(COL.First_Name), pData(COL.Last_Name))
      pData(COL.FullName) = modUtil.FormatFullName(pData(COL.T_Name), pData(COL.First_Name), pData(COL.Last_Name))
      
      pData(COL.Officer_ID) = Trim$(GetParam(out_OFFICER_ID, lng_OFFICER_ID, blnEOF))
      
      pData(COL.Status) = Trim$(GetParam(out_Status, lng_Status, blnEOF))
      If pData(COL.Status) = ACTIVE_CODE Then
         pData(COL.Status) = ACTIVE_NAME
         mCArray.Add pData
         Call cboComm1_Name.AddItem(pData(COL.FullName))
         Call cboComm2_Name.AddItem(pData(COL.FullName))
         Call cboComm3_Name.AddItem(pData(COL.FullName))
      Else
         pData(COL.Status) = CANCEL_NAME
      End If
      
   Next i
   
   LoadDataCombo = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
   
   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim sData As String
   Dim pData(CONST_COL_COUNT_COMMITTEE) As String
   Dim i As Long
   Dim Org_ID As String
   Dim BudgetYear As String
   Dim BudgetYearFlag As String

   'ข้อมูลสำหรับเก็บลง pipe
   Dim out_Audit_Comm_ID As String
   Dim out_Org_ID As String
   Dim out_Budget_Year As String
   Dim out_Comm1_ID As String
   Dim out_Comm1_Title_Name As String
   Dim out_Comm1_First_Name As String
   Dim out_Comm1_Last_Name As String
   Dim out_Comm1_Pos_Code As String
   Dim out_Comm1_Pos_Name As String
   Dim out_Comm2_ID As String
   Dim out_Comm2_Title_Name As String
   Dim out_Comm2_First_Name As String
   Dim out_Comm2_Last_Name As String
   Dim out_Comm2_Pos_Code As String
   Dim out_Comm2_Pos_Name As String
   Dim out_Comm3_ID As String
   Dim out_Comm3_Title_Name As String
   Dim out_Comm3_First_Name As String
   Dim out_Comm3_Last_Name As String
   Dim out_Comm3_Pos_Code As String
   Dim out_Comm3_Pos_Name As String
   Dim out_Remark As String
   Dim out_Status As String
   Dim out_CreateUser As String
   Dim out_CreateDate As String
   Dim out_UpdateUser As String
   Dim out_UpdateDate As String

   'ตัวเลขบอกลำดับข้อมูลบน pipe
   Dim lng_Audit_Comm_ID As Long
   Dim lng_Org_ID As Long
   Dim lng_Budget_Year As Long
   Dim lng_Comm1_ID As Long
   Dim lng_Comm1_Title_Name As Long
   Dim lng_Comm1_First_Name As Long
   Dim lng_Comm1_Last_Name As Long
   Dim lng_Comm1_Pos_Code As Long
   Dim lng_Comm1_Pos_Name As Long
   Dim lng_Comm2_ID As Long
   Dim lng_Comm2_Title_Name As Long
   Dim lng_Comm2_First_Name As Long
   Dim lng_Comm2_Last_Name As Long
   Dim lng_Comm2_Pos_Code As Long
   Dim lng_Comm2_Pos_Name As Long
   Dim lng_Comm3_ID As Long
   Dim lng_Comm3_Title_Name As Long
   Dim lng_Comm3_First_Name As Long
   Dim lng_Comm3_Last_Name As Long
   Dim lng_Comm3_Pos_Code As Long
   Dim lng_Comm3_Pos_Name As Long
   Dim lng_Remark As Long
   Dim lng_Status As Long
   Dim lng_CreateUser As Long
   Dim lng_CreateDate As Long
   Dim lng_UpdateUser As Long
   Dim lng_UpdateDate As Long
   Dim blnEOF As Boolean

   LoadData = False

   Call mCArray_Committee.init(CONST_COL_COUNT_COMMITTEE)
   mCArray_Committee.Clear

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
   
   Org_ID = gUser.Org_ID
   BudgetYear = ReplaceStarWithPercent(Trim$(txtYear.Text), BudgetYearFlag)
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", BudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "AUDIT_COMM_ID", CommitteeID) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, "E1_GetEquipAuditCommittee", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   out_Audit_Comm_ID = SASDGetValue(gSaSc, rcode, "AUDIT_COMM_ID")
   out_Org_ID = SASDGetValue(gSaSc, rcode, "ORG_ID")
   out_Budget_Year = SASDGetValue(gSaSc, rcode, "BUDGET_YEAR")
   out_Comm1_ID = SASDGetValue(gSaSc, rcode, "COMM1_ID")
   out_Comm1_Title_Name = SASDGetValue(gSaSc, rcode, "COMM1_TITLE_NAME")
   out_Comm1_First_Name = SASDGetValue(gSaSc, rcode, "COMM1_FIRST_NAME")
   out_Comm1_Last_Name = SASDGetValue(gSaSc, rcode, "COMM1_LAST_NAME")
   out_Comm1_Pos_Code = SASDGetValue(gSaSc, rcode, "COMM1_POS_CODE")
   out_Comm1_Pos_Name = SASDGetValue(gSaSc, rcode, "COMM1_POS_NAME")
   out_Comm2_ID = SASDGetValue(gSaSc, rcode, "COMM2_ID")
   out_Comm2_Title_Name = SASDGetValue(gSaSc, rcode, "COMM2_TITLE_NAME")
   out_Comm2_First_Name = SASDGetValue(gSaSc, rcode, "COMM2_FIRST_NAME")
   out_Comm2_Last_Name = SASDGetValue(gSaSc, rcode, "COMM2_LAST_NAME")
   out_Comm2_Pos_Code = SASDGetValue(gSaSc, rcode, "COMM2_POS_CODE")
   out_Comm2_Pos_Name = SASDGetValue(gSaSc, rcode, "COMM2_POS_NAME")
   out_Comm3_ID = SASDGetValue(gSaSc, rcode, "COMM3_ID")
   out_Comm3_Title_Name = SASDGetValue(gSaSc, rcode, "COMM3_TITLE_NAME")
   out_Comm3_First_Name = SASDGetValue(gSaSc, rcode, "COMM3_FIRST_NAME")
   out_Comm3_Last_Name = SASDGetValue(gSaSc, rcode, "COMM3_LAST_NAME")
   out_Comm3_Pos_Code = SASDGetValue(gSaSc, rcode, "COMM3_POS_CODE")
   out_Comm3_Pos_Name = SASDGetValue(gSaSc, rcode, "COMM3_POS_NAME")
   out_Remark = SASDGetValue(gSaSc, rcode, "REMARK")
   out_Status = SASDGetValue(gSaSc, rcode, "STATUS")
   out_CreateUser = SASDGetValue(gSaSc, rcode, "CREATE_USER")
   out_CreateDate = SASDGetValue(gSaSc, rcode, "CREATE_DATETIME")
   out_UpdateUser = SASDGetValue(gSaSc, rcode, "UPDATE_USER")
   out_UpdateDate = SASDGetValue(gSaSc, rcode, "UPDATE_DATETIME")
   Rowcount = val(SASDGetValue(gSaSc, rcode, ROW_COUNT))

   lng_Audit_Comm_ID = 1
   lng_Org_ID = 1
   lng_Budget_Year = 1
   lng_Comm1_ID = 1
   lng_Comm1_Title_Name = 1
   lng_Comm1_First_Name = 1
   lng_Comm1_Last_Name = 1
   lng_Comm1_Pos_Code = 1
   lng_Comm1_Pos_Name = 1
   lng_Comm2_ID = 1
   lng_Comm2_Title_Name = 1
   lng_Comm2_First_Name = 1
   lng_Comm2_Last_Name = 1
   lng_Comm2_Pos_Code = 1
   lng_Comm2_Pos_Name = 1
   lng_Comm3_ID = 1
   lng_Comm3_Title_Name = 1
   lng_Comm3_First_Name = 1
   lng_Comm3_Last_Name = 1
   lng_Comm3_Pos_Code = 1
   lng_Comm3_Pos_Name = 1
   lng_Remark = 1
   lng_Status = 1
   lng_CreateUser = 1
   lng_CreateDate = 1
   lng_UpdateUser = 1
   lng_UpdateDate = 1

   For i = 0 To Rowcount - 1
      pData(FIELD.Audit_Comm_ID) = Trim$(GetParam(out_Audit_Comm_ID, lng_Audit_Comm_ID, blnEOF))
      pData(FIELD.Org_ID) = Trim$(GetParam(out_Org_ID, lng_Org_ID, blnEOF))
      pData(FIELD.Year_Budget) = Trim$(GetParam(out_Budget_Year, lng_Budget_Year, blnEOF))
      pData(FIELD.Comm1_ID) = Trim$(GetParam(out_Comm1_ID, lng_Comm1_ID, blnEOF))
      pData(FIELD.Title_Name_1) = Trim$(GetParam(out_Comm1_Title_Name, lng_Comm1_Title_Name, blnEOF))
      pData(FIELD.First_Name_1) = Trim$(GetParam(out_Comm1_First_Name, lng_Comm1_First_Name, blnEOF))
      pData(FIELD.Last_Name_1) = Trim$(GetParam(out_Comm1_Last_Name, lng_Comm1_Last_Name, blnEOF))
      pData(FIELD.Pos_Code_1) = Trim$(GetParam(out_Comm1_Pos_Code, lng_Comm1_Pos_Code, blnEOF))
      pData(FIELD.Pos_Name_1) = Trim$(GetParam(out_Comm1_Pos_Name, lng_Comm1_Pos_Name, blnEOF))
      pData(FIELD.Comm2_ID) = Trim$(GetParam(out_Comm2_ID, lng_Comm2_ID, blnEOF))
      pData(FIELD.TITLE_NAME_2) = Trim$(GetParam(out_Comm2_Title_Name, lng_Comm2_Title_Name, blnEOF))
      pData(FIELD.First_Name_2) = Trim$(GetParam(out_Comm2_First_Name, lng_Comm2_First_Name, blnEOF))
      pData(FIELD.Last_Name_2) = Trim$(GetParam(out_Comm2_Last_Name, lng_Comm2_Last_Name, blnEOF))
      pData(FIELD.Pos_Code_2) = Trim$(GetParam(out_Comm2_Pos_Code, lng_Comm2_Pos_Code, blnEOF))
      pData(FIELD.Pos_Name_2) = Trim$(GetParam(out_Comm2_Pos_Name, lng_Comm2_Pos_Name, blnEOF))
      pData(FIELD.Comm3_ID) = Trim$(GetParam(out_Comm3_ID, lng_Comm3_ID, blnEOF))
      pData(FIELD.Title_Name_3) = Trim$(GetParam(out_Comm3_Title_Name, lng_Comm3_Title_Name, blnEOF))
      pData(FIELD.First_Name_3) = Trim$(GetParam(out_Comm3_First_Name, lng_Comm3_First_Name, blnEOF))
      pData(FIELD.Last_Name_3) = Trim$(GetParam(out_Comm3_Last_Name, lng_Comm3_Last_Name, blnEOF))
      pData(FIELD.Pos_Code_3) = Trim$(GetParam(out_Comm3_Pos_Code, lng_Comm3_Pos_Code, blnEOF))
      pData(FIELD.Pos_Name_3) = Trim$(GetParam(out_Comm3_Pos_Name, lng_Comm3_Pos_Name, blnEOF))
      pData(FIELD.Remark) = Trim$(GetParam(out_Remark, lng_Remark, blnEOF))

      pData(FIELD.Status) = Trim$(GetParam(out_Status, lng_Status, blnEOF))
      If pData(FIELD.Status) = ACTIVE_CODE Then
         pData(FIELD.Status) = ACTIVE_NAME
      Else
         pData(FIELD.Status) = CANCEL_NAME
      End If

      pData(FIELD.Create_User) = Trim$(GetParam(out_CreateUser, lng_CreateUser, blnEOF))
      pData(FIELD.Create_Date) = modDate.ThaiDate(Trim$(GetParam(out_CreateDate, lng_CreateDate, blnEOF)))
      pData(FIELD.Update_User) = Trim$(GetParam(out_UpdateUser, lng_UpdateUser, blnEOF))
      pData(FIELD.Update_Date) = modDate.ThaiDate(Trim$(GetParam(out_UpdateDate, lng_UpdateDate, blnEOF)))
      
      pData(FIELD.Full_Name_1) = modUtil.FormatFullName(pData(FIELD.Title_Name_1), pData(FIELD.First_Name_1), pData(FIELD.Last_Name_1))
      pData(FIELD.Full_Name_2) = modUtil.FormatFullName(pData(FIELD.TITLE_NAME_2), pData(FIELD.First_Name_2), pData(FIELD.Last_Name_2))
      pData(FIELD.Full_Name_3) = modUtil.FormatFullName(pData(FIELD.Title_Name_3), pData(FIELD.First_Name_3), pData(FIELD.Last_Name_3))
      
      mCArray_Committee.Add pData
   Next i
   CommitteeID = pData(FIELD.Audit_Comm_ID)
   txtYear.Text = mCArray_Committee(1, FIELD.Year_Budget)
   mOldBudgetYear = txtYear.Text
   
   
      
   If mCArray_Committee.ItemCount > 0 Then
      CommitteeID = mCArray_Committee(1, FIELD.Audit_Comm_ID)
   
      cboComm1_Name.Text = mCArray_Committee(1, FIELD.Full_Name_1)
      cboComm2_Name.Text = mCArray_Committee(1, FIELD.Full_Name_2)
      cboComm3_Name.Text = mCArray_Committee(1, FIELD.Full_Name_3)
      
      txtComm1_Pos.Text = mCArray_Committee(1, FIELD.Pos_Name_1)
      txtComm2_Pos.Text = mCArray_Committee(1, FIELD.Pos_Name_2)
      txtComm3_Pos.Text = mCArray_Committee(1, FIELD.Pos_Name_3)
      
      txtRemark.Text = mCArray_Committee(1, FIELD.Remark)
   
      If mCArray_Committee(1, FIELD.Status) = ACTIVE_NAME Then
         chkStatus.value = 1
      Else
         chkStatus.value = 0
      End If
      
      txtCreateUser.Text = mCArray_Committee(1, FIELD.Create_User)
      txtCreateDate.Text = mCArray_Committee(1, FIELD.Create_Date)
      txtUpdateUser.Text = mCArray_Committee(1, FIELD.Update_User)
      txtUpdateDate.Text = mCArray_Committee(1, FIELD.Update_Date)
      
      iMode = Ready
      Call SetMode(Me, iMode)
   Else
      iMode = Initial
      mLock.UnlockUI

      Call SetMode(Me, iMode)
      Call ClearField
      Call SetControl(False)
   End If
   
   LoadData = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function SaveData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim OrgID As String
   Dim Year As String
   Dim Comm1 As String
   Dim Comm2 As String
   Dim Comm3 As String
   Dim Remark As String
   Dim Status As String
   
   Dim i As Long
   Dim AuditCommID_lng As Long
   Dim AuditCommID_out As String
   Dim Rowcount As Long
   Dim blnEOF As Boolean
  
   SaveData = False

   OrgID = gUser.Org_ID
   Year = Trim$(txtYear.Text)
   Comm1 = mCArray(GetListIndexByText(cboComm1_Name) + 1, COL.Officer_ID)
   Comm2 = mCArray(GetListIndexByText(cboComm2_Name) + 1, COL.Officer_ID)
   Comm3 = mCArray(GetListIndexByText(cboComm3_Name) + 1, COL.Officer_ID)
  
   Remark = Trim$(txtRemark.Text)

   If chkStatus.value = 0 Then
      Status = CANCEL_CODE
   Else
      Status = ACTIVE_CODE
   End If

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", OrgID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", Year) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "COMM1_ID", Comm1) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "COMM2_ID", Comm2) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "COMM3_ID", Comm3) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REMARK", Remark) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "STATUS", Status) Then GoTo BEFORE_EXIT

   If iMode = Add Then
      If Not modUtil.CallService(gSaSc, "E1_InsEquipAuditCommittee", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
      If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
   Else: iMode = edit
      If Not SASDAddVar(gSaSc, pSASD, "AUDIT_COMM_ID", CommitteeID) Then GoTo BEFORE_EXIT

      If Not modUtil.CallService(gSaSc, "E1_UpdEquipAuditCommittee", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT
      If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT
   End If
   
   AuditCommID_lng = 1
   
   AuditCommID_out = SASDGetValue(gSaSc, rcode, "AUDIT_COMM_ID")
   Rowcount = val(SASDGetValue(gSaSc, rcode, ROW_COUNT))
   
   For i = 0 To Rowcount - 1
      CommitteeID = Trim$(GetParam(AuditCommID_out, AuditCommID_lng, blnEOF))
   Next i
   
   SaveData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "SaveData")
   Err.Raise gErrhandler.LastErrNo, "AddData", gErrhandler.LastErrMsg
End Function

Private Function DeleteData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim Code As String

   DeleteData = False

   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "AUDIT_COMM_ID", CommitteeID) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "E1_DelEquipAuditCommittee", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Delete(gSaSc, rcode) Then GoTo BEFORE_EXIT

   DeleteData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   Err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function

Private Sub cboComm1_Name_Change()
On Error GoTo ErrHandle
If iMode = Ready Or iMode = Initial Then GoTo BEFORE_EXIT

   txtComm1_Pos.Text = mCArray(GetListIndexByText(cboComm1_Name) + 1, COL.Position_Name)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboComm1_Name_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboComm2_Name_Change()
On Error GoTo ErrHandle

If iMode = Ready Or iMode = Initial Then GoTo BEFORE_EXIT
   txtComm2_Pos.Text = mCArray(GetListIndexByText(cboComm2_Name) + 1, COL.Position_Name)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboComm2_Name_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboComm3_Name_Change()
On Error GoTo ErrHandle
If iMode = Ready Or iMode = Initial Then GoTo BEFORE_EXIT
   txtComm3_Pos.Text = mCArray(GetListIndexByText(cboComm3_Name) + 1, COL.Position_Name)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboComm3_Name_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'================================== EVENT ======================================

Private Sub Form_Load()
On Error GoTo ErrHandle

   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Set mCArray = New CgrdArray
   Set mCArray_Committee = New CgrdArray
   
   Me.tag = SCREEN_ID
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   cmdPrint.tag = "PRINT"
   
   Call InitForm_Style(Me, True, True)
   Call LoadDataCombo
   
   Call SetControl(False)
   
   iMode = Initial
   Call SetMode(Me, iMode)
   
   cmdPrint.Visible = True
   cmdPrint.enabled = cBoolTag(cmdPrint.tag)
   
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
   If Not mLock.LockUI Then
      Exit Sub
   End If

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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCGridEx = Nothing
   Set mCArray = Nothing
   Set frmEMSS144 = Nothing
   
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



Private Sub cboComm1_Name_Click()
On Error GoTo ErrHandle

If iMode = Ready Or iMode = Initial Then GoTo BEFORE_EXIT

   txtComm1_Pos.Text = mCArray(GetListIndexByText(cboComm1_Name) + 1, COL.Position_Name)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboComm1_Name_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboComm2_Name_Click()
On Error GoTo ErrHandle

If iMode = Ready Or iMode = Initial Then GoTo BEFORE_EXIT
   txtComm2_Pos.Text = mCArray(GetListIndexByText(cboComm2_Name) + 1, COL.Position_Name)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboComm2_Name_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboComm3_Name_Click()
On Error GoTo ErrHandle

If iMode = Ready Or iMode = Initial Then GoTo BEFORE_EXIT
   txtComm3_Pos.Text = mCArray(GetListIndexByText(cboComm3_Name) + 1, COL.Position_Name)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboComm3_Name_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'======================================= Button ================================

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

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   txtYear.Locked = False
   
   If iMode = Add Then
      iMode = Initial
      Call ClearField
   ElseIf iMode = edit Then
      iMode = Ready
      txtYear.Text = mOldBudgetYear
      Call ClearFieldNonHeader
      Call LoadData
      cmdPrint.Visible = True
      cmdPrint.enabled = cBoolTag(cmdPrint.tag)
   End If
   
   
   Call SetMode(Me, iMode)
   Call SetControl(False)
   
   mLock.UnlockUI
   txtYear.enabled = True
   txtYear.SetFocus
   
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

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   iMode = Add
   
   Call ClearField
   Call SetControl(True)
   Call SetMode(Me, iMode)
   
   mLock.UnlockUI
   txtYear.SetFocus
   chkStatus.value = 1
   
BEFORE_EXIT:
    mLock.UnlockUI
    Exit Sub
ErrHandle:
    mLock.UnlockUI
    Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_Click")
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

   iMode = edit
   
   Call SetControl(True)
   Call SetMode(Me, iMode)
   
   mLock.UnlockUI
   'txtYear.enabled = False
   cboComm1_Name.SetFocus
   
BEFORE_EXIT:
    mLock.UnlockUI
    Exit Sub
ErrHandle:
    mLock.UnlockUI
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

   Screen.MousePointer = vbHourglass

   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not SaveData Then GoTo BEFORE_EXIT
   
   Call LoadData
   iMode = Ready
   
   Call SetControl(False)
   Call SetMode(Me, iMode)
   
  txtYear.enabled = True
  Screen.MousePointer = vbDefault
   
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

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
   
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Screen.MousePointer = vbHourglass
   
   Dim sDetail As String
   sDetail = Replace(TITLE_NAME, "ข้อมูล", "")

   If MsgBox(GetMsg(Delete_Data_Confirm, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   If Not DeleteData Then GoTo BEFORE_EXIT

   Call LoadDataCombo
   Call ClearField
   Call SetControl(False)
   
   iMode = Initial
   Call SetMode(Me, iMode)
   
   txtYear.Locked = False
   
   Screen.MousePointer = vbDefault
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDelete_Click")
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
   
   Dim frm As frmEMSS145
   Set frm = New frmEMSS145
   
   Load frm
   frm.Show vbModal
   
   If frm.AuditCommitteeID <> "" Then
      txtYear.Text = frm.BUDGET_YEAR
      
      Call LoadData
      
'      txtYear.Text = mCArray_Committee(1, FIELD.Year_Budget)
'      cboComm1_Name.Text = mCArray_Committee(1, FIELD.Full_Name_1)
'      cboComm2_Name.Text = mCArray_Committee(1, FIELD.Full_Name_2)
'      cboComm3_Name.Text = mCArray_Committee(1, FIELD.Full_Name_3)
'      txtComm1_Pos.Text = mCArray_Committee(1, FIELD.Pos_Name_1)
'      txtComm2_Pos.Text = mCArray_Committee(1, FIELD.Pos_Name_2)
'      txtComm3_Pos.Text = mCArray_Committee(1, FIELD.Pos_Name_3)
'      txtRemark.Text = mCArray_Committee(1, FIELD.Remark)
'
'      If mCArray_Committee(1, FIELD.Status) = ACTIVE_NAME Then
'         chkStatus.value = 1
'      Else
'         chkStatus.value = 0
'      End If
'
'      txtCreateUser.Text = mCArray_Committee(1, FIELD.Create_User)
'      txtCreateDate.Text = mCArray_Committee(1, FIELD.Create_Date)
'      txtUpdateUser.Text = mCArray_Committee(1, FIELD.Update_User)
'      txtUpdateDate.Text = mCArray_Committee(1, FIELD.Update_Date)
'
'      iMode = Ready
'      Call SetMode(Me, iMode)
   End If
   
BEFORE_EXIT:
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

'======================================= FILE ================================

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim ErrCode As Long

'#############  Load Form Preview ################
   Load frmPreview

   Set mClsReport = New clsRptEMSS144

   Set mClsReport.VSPrinter = frmPreview.mSVSP
   Set mClsReport.CGridArray = mCArray_Committee
   If chkToFile.value Then
      frmPreview.mSVSP.SaveFile = True
      frmPreview.mSVSP.filename = Trim$(txtToFile.Text)
      Call frmPreview.mSVSP.OpenSaveFile
   Else
      frmPreview.mSVSP.SaveFile = False
   End If

'############# Preview Report ################
   If Not mClsReport.Previews(mErrCode) Then GoTo BEFORE_EXIT
'############# Show Report ################
   Call Openform_Child(frmPreview, frmMain.hwnd, True)

BEFORE_EXIT:
   If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   If Not mClsReport Is Nothing Then Set mClsReport = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   If Not mClsReport Is Nothing Then Set mClsReport = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrint_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkToFile_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   If chkToFile.value = Checked Then
      cmdToFile.enabled = True
      txtToFile.Locked = False
      txtToFile.Text = gAppPathReport & SCREEN_ID & ".csv"
   Else
      cmdToFile.enabled = False
      txtToFile.Text = ""
      txtToFile.Locked = True
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkToFile_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtYear_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If iMode <> Ready Then GoTo BEFORE_EXIT
   Call ClearFieldNonHeader
   iMode = Initial
   Call SetMode(Me, iMode)
   SetControl (False)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
 
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Set mCArray_Committee = New CgrdArray
   
   If iMode = edit Or iMode = Add Then GoTo BEFORE_EXIT
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   If Not CheckKeyPress_Permission(cmdSearch.tag, KeyAscii) Then GoTo BEFORE_EXIT
   If Trim$(txtYear.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblyear.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtYear.SetFocus
      GoTo BEFORE_EXIT
   Else
      Call LoadData

   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
