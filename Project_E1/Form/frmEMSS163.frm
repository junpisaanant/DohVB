VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS163 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7740
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11775
   LinkTopic       =   "Form1"
   ScaleHeight     =   7740
   ScaleWidth      =   11775
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   12
      Top             =   6660
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1380
      TabIndex        =   13
      Top             =   6660
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2760
      TabIndex        =   14
      Top             =   6660
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9000
      TabIndex        =   15
      Top             =   6660
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10380
      TabIndex        =   16
      Top             =   6660
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6660
      Left            =   0
      TabIndex        =   18
      Top             =   0
      Width           =   11715
      Begin VB.Frame Frame5 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   495
         Left            =   45
         TabIndex        =   32
         Top             =   6120
         Width           =   11490
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   600
            TabIndex        =   33
            Top             =   120
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   14737632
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
         Begin EMS.SmartTextBox txtCreateDate 
            Height          =   315
            Left            =   3600
            TabIndex        =   34
            Top             =   120
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            Alignment       =   2
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   14737632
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
         Begin EMS.SmartTextBox txtUpdateUser 
            Height          =   315
            Left            =   6480
            TabIndex        =   35
            Top             =   120
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   14737632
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
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9480
            TabIndex        =   36
            Top             =   120
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            Alignment       =   2
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   14737632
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
         Begin VB.Label lblUpdateDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่ปรับปรุง"
            Height          =   195
            Left            =   8520
            TabIndex        =   40
            Top             =   120
            Width           =   885
         End
         Begin VB.Label lblUpdateUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ผู้ปรับปรุง"
            Height          =   195
            Left            =   5760
            TabIndex        =   39
            Top             =   120
            Width           =   675
         End
         Begin VB.Label lblCreateDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่สร้าง"
            Height          =   195
            Left            =   2880
            TabIndex        =   38
            Top             =   120
            Width           =   645
         End
         Begin VB.Label lblCreateUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ผู้สร้าง"
            Height          =   195
            Left            =   0
            TabIndex        =   37
            Top             =   120
            Width           =   435
         End
      End
      Begin VB.CommandButton cmdFile 
         Caption         =   "เพิ่ม/แก้ไข เอกสารแนบท้าย"
         Height          =   330
         Left            =   7680
         TabIndex        =   11
         Top             =   5805
         Width           =   3795
      End
      Begin GridEX20.GridEX grdDataFile 
         Height          =   2745
         Left            =   7695
         TabIndex        =   31
         Top             =   3060
         Width           =   3765
         _ExtentX        =   6641
         _ExtentY        =   4842
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         PreviewRowLines =   3
         TabKeyBehavior  =   1
         HideSelection   =   2
         HeaderStyle     =   3
         MethodHoldFields=   -1  'True
         SelectionStyle  =   1
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         ColumnsCount    =   2
         Column(1)       =   "frmEMSS163.frx":0000
         Column(2)       =   "frmEMSS163.frx":0164
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmEMSS163.frx":02B4
         FormatStyle(2)  =   "frmEMSS163.frx":0394
         FormatStyle(3)  =   "frmEMSS163.frx":04F0
         FormatStyle(4)  =   "frmEMSS163.frx":05A0
         FormatStyle(5)  =   "frmEMSS163.frx":0654
         FormatStyle(6)  =   "frmEMSS163.frx":072C
         FormatStyle(7)  =   "frmEMSS163.frx":07E4
         ImageCount      =   0
         PrinterProperties=   "frmEMSS163.frx":0804
      End
      Begin VB.ComboBox cboProvince 
         Height          =   315
         ItemData        =   "frmEMSS163.frx":09DC
         Left            =   4455
         List            =   "frmEMSS163.frx":09E3
         Style           =   2  'Dropdown List
         TabIndex        =   5
         Top             =   4410
         Width           =   1815
      End
      Begin VB.ComboBox cboRegion 
         Height          =   315
         ItemData        =   "frmEMSS163.frx":09F7
         Left            =   1995
         List            =   "frmEMSS163.frx":09FE
         Style           =   2  'Dropdown List
         TabIndex        =   4
         Top             =   4410
         Width           =   1815
      End
      Begin VB.CheckBox chkStatus 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ใช้งาน"
         Height          =   195
         Left            =   1995
         TabIndex        =   10
         Top             =   5880
         Width           =   855
      End
      Begin GridEX20.GridEX grdDataCompany 
         Height          =   2700
         Left            =   90
         TabIndex        =   19
         Top             =   240
         Width           =   11415
         _ExtentX        =   20135
         _ExtentY        =   4763
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         PreviewRowLines =   3
         TabKeyBehavior  =   1
         HideSelection   =   2
         HeaderStyle     =   3
         MethodHoldFields=   -1  'True
         SelectionStyle  =   1
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         ColumnsCount    =   12
         Column(1)       =   "frmEMSS163.frx":0A08
         Column(2)       =   "frmEMSS163.frx":0B6C
         Column(3)       =   "frmEMSS163.frx":0CB0
         Column(4)       =   "frmEMSS163.frx":0DCC
         Column(5)       =   "frmEMSS163.frx":0EFC
         Column(6)       =   "frmEMSS163.frx":1054
         Column(7)       =   "frmEMSS163.frx":1188
         Column(8)       =   "frmEMSS163.frx":129C
         Column(9)       =   "frmEMSS163.frx":13DC
         Column(10)      =   "frmEMSS163.frx":1518
         Column(11)      =   "frmEMSS163.frx":1634
         Column(12)      =   "frmEMSS163.frx":1750
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmEMSS163.frx":188C
         FormatStyle(2)  =   "frmEMSS163.frx":196C
         FormatStyle(3)  =   "frmEMSS163.frx":1AC8
         FormatStyle(4)  =   "frmEMSS163.frx":1B78
         FormatStyle(5)  =   "frmEMSS163.frx":1C2C
         FormatStyle(6)  =   "frmEMSS163.frx":1D04
         FormatStyle(7)  =   "frmEMSS163.frx":1DBC
         ImageCount      =   0
         PrinterProperties=   "frmEMSS163.frx":1DDC
      End
      Begin EMS.SmartTextBox txtCompanyName 
         Height          =   315
         Left            =   1995
         TabIndex        =   1
         Top             =   3330
         Width           =   4215
         _ExtentX        =   7435
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   100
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
      Begin EMS.SmartTextBox txtCompanyCode 
         Height          =   315
         Left            =   1995
         TabIndex        =   0
         Top             =   2970
         Width           =   1650
         _ExtentX        =   2910
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   5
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
      Begin EMS.SmartTextBox txtRemark 
         Height          =   315
         Left            =   1995
         TabIndex        =   9
         Top             =   5490
         Width           =   5280
         _ExtentX        =   9313
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   250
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
      Begin EMS.SmartTextBox txtAddress1 
         Height          =   315
         Left            =   1995
         TabIndex        =   2
         Top             =   3690
         Width           =   5310
         _ExtentX        =   9366
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   100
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
      Begin EMS.SmartTextBox txtAddress2 
         Height          =   315
         Left            =   1995
         TabIndex        =   3
         Top             =   4050
         Width           =   5310
         _ExtentX        =   9366
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   100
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
      Begin EMS.SmartTextBox txtTel 
         Height          =   315
         Left            =   1995
         TabIndex        =   6
         Top             =   4770
         Width           =   1785
         _ExtentX        =   3149
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   50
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
      Begin EMS.SmartTextBox txtFax 
         Height          =   315
         Left            =   4470
         TabIndex        =   7
         Top             =   4770
         Width           =   1785
         _ExtentX        =   3149
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   50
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
      Begin EMS.SmartTextBox txtWebSite 
         Height          =   315
         Left            =   1995
         TabIndex        =   8
         Top             =   5130
         Width           =   5280
         _ExtentX        =   9313
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   50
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
      Begin VB.Label lblWebSite 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "Web Site"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1275
         TabIndex        =   30
         Top             =   5175
         Width           =   660
      End
      Begin VB.Label lblFax 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "โทรสาร"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3900
         TabIndex        =   29
         Top             =   4800
         Width           =   525
      End
      Begin VB.Label lblTel 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "โทรศัพท์"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1335
         TabIndex        =   28
         Top             =   4800
         Width           =   615
      End
      Begin VB.Label lblProvince 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "จังหวัด"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   3960
         TabIndex        =   27
         Top             =   4455
         Width           =   465
      End
      Begin VB.Label lblRegion 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ภาค"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1665
         TabIndex        =   26
         Top             =   4455
         Width           =   285
      End
      Begin VB.Label lblAddress2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ที่อยู่สำนักงานใหญ่ 2"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   540
         TabIndex        =   25
         Top             =   4080
         Width           =   1425
      End
      Begin VB.Label lblAddress1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ที่อยู่สำนักงานใหญ่ 1"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   555
         TabIndex        =   24
         Top             =   3720
         Width           =   1410
      End
      Begin VB.Label lblRemark 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "หมายเหตุ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1260
         TabIndex        =   23
         Top             =   5535
         Width           =   675
      End
      Begin VB.Label lblCompanyName 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ชื่อบริษัท"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1350
         TabIndex        =   22
         Top             =   3360
         Width           =   615
      End
      Begin VB.Label lblStatus 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "สถานะ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1485
         TabIndex        =   21
         Top             =   5880
         Width           =   465
      End
      Begin VB.Label lblCompanyCode 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "รหัสบริษัท"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1245
         TabIndex        =   20
         Top             =   3015
         Width           =   705
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   17
      Top             =   6645
      Width           =   1335
   End
End
Attribute VB_Name = "frmEMSS163"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Const MODULE_NAME = "frmEMSS163"
Private Const SCREEN_ID = "EMSS163"
Private Const TITLE_NAME = "ข้อมูลทะเบียนบริษัทประกันภัย"

Private mLock As clsLockUI
Private mCArray_Company As CgrdArray
Private mCArray_File As CgrdArray
Private mCArray_Tmp As CgrdArray
Private mCArray_Region As CgrdArray
Private mCArray_Province As CgrdArray

Private mCArrayN As CgrdArray
Private mCArrayE As CgrdArray
Private mCArrayS As CgrdArray
Private mCArrayM As CgrdArray

Private mCGridEX_Company As CGridEX
Private mCGridEX_File As CGridEX

Private iMode As Enum_ScrMode
Private CurrentRow As Long

Private Const CONST_COL_COUNT_COMPANY = 16
Private Const CONST_COL_COUNT_FILE = 7
Private Const CONST_COL_COUNT_REGION = 2
Private Const CONST_COL_COUNT_PROVINCE = 3

Private Enum col
   ORDER_NO = 0
   INSUR_COP_CODE
   Insur_Cop_Name
   Addr1
   Addr2
   Region
   Province
   Tel
   Fax
   Website
   Remark
   Status
   Create_User
   Create_Date
   Update_User
   Update_Date
End Enum

Private Enum COL_FILE_ID
   ORDER_NO = 0
   EFF_DATE
   file
   FILE_ID
   FILE_NAME
   INSUR_COP_FILE_ID
   INSUR_COP_CODE
End Enum


Private Enum COL_REGION
   Region_Code
   Region_Name
End Enum

Private Enum COL_PROVINCE
   Province_ID
   Province_Name
   Region_Code
End Enum

'==================================== SUB PROGRAM ==============================

Private Sub ClearField()
On Error GoTo ErrHandle

   Dim obj As control
   For Each obj In Me
       If (TypeOf obj Is SmartTextBox) Then
           obj.Text = ""
       End If
       
       If TypeOf obj Is ComboBox Then
         obj.listindex = -1
      End If
      
      If TypeOf obj Is CheckBox Then
         obj.value = False
      End If
   Next obj

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub SetControl(pFlag As Boolean)
On Error GoTo ErrHandle

   Dim obj As control
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Locked = Not pFlag
      End If

      If TypeOf obj Is CheckBox Then
         obj.enabled = pFlag
      End If
      
      If TypeOf obj Is ComboBox Then
         obj.enabled = pFlag
      End If
   Next
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetControl")
   Err.Raise gErrhandler.LastErrNo, "SetControl", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False
'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@
'@@@@@  Check Null  @@@@@  Check Null  @@@@@  Check Null  @@@@@  Check Null  @@@@@  Check Null  @
'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@

   If Trim$(txtCompanyCode.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblCompanyCode.Caption, "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtCompanyCode.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Len(Trim$(txtCompanyCode.Text)) <> 5 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblCompanyCode.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtCompanyCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(txtCompanyName.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblCompanyName.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtCompanyName.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Trim$(txtAddress1.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblAddress1.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtAddress1.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If cboRegion.listindex = -1 Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblRegion.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      cboRegion.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If cboProvince.listindex = -1 Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblProvince.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      cboProvince.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub SetFocusGridCompany(ByVal pCode As String)
On Error GoTo ErrHandle

   Dim i As Long
   For i = 1 To mCArray_Company.ItemCount
      If pCode = mCArray_Company.data(i, col.INSUR_COP_CODE) Then
         grdDataCompany.row = i

         txtCompanyCode.Text = mCArray_Company.data(i, col.INSUR_COP_CODE)
         txtCompanyName.Text = mCArray_Company.data(i, col.Insur_Cop_Name)
         txtAddress1.Text = mCArray_Company.data(i, col.Addr1)
         txtAddress2.Text = mCArray_Company.data(i, col.Addr2)
         
         cboRegion.Text = mCArray_Company.data(i, col.Region)
         cboProvince.Text = mCArray_Company.data(i, col.Province)
         
         txtTel.Text = mCArray_Company.data(i, col.Tel)
         txtFax.Text = mCArray_Company.data(i, col.Fax)
         txtWebSite.Text = mCArray_Company.data(i, col.Website)
         txtRemark.Text = mCArray_Company.data(i, col.Remark)

         If mCArray_Company.data(i, col.Status) = ACTIVE_NAME Then
            chkStatus.value = 1
         Else
            chkStatus.value = 0
         End If

         txtCreateUser.Text = mCArray_Company.data(i, col.Create_User)
         txtCreateDate.Text = mCArray_Company.data(i, col.Create_Date)
         txtUpdateUser.Text = mCArray_Company.data(i, col.Update_User)
         txtUpdateDate.Text = mCArray_Company.data(i, col.Update_Date)
         
         Call ShowGridFile(mCArray_Company(i, col.INSUR_COP_CODE))

         Exit For
      End If
   Next

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Set_Focus_Grid")
   Err.Raise gErrhandler.LastErrNo, "Set_Focus_Grid", gErrhandler.LastErrMsg
End Sub

Private Sub ShowGridFile(ByVal pCode As String)
On Error GoTo ErrHandle

   mCArray_File.Clear
   
   Dim pData(CONST_COL_COUNT_FILE) As String
   Dim i As Long
   Dim num As Long
   
   num = 1
   For i = 1 To mCArray_Tmp.ItemCount
      If pCode = mCArray_Tmp.data(i, COL_FILE_ID.INSUR_COP_CODE) Then
      
         pData(COL_FILE_ID.ORDER_NO) = num
         pData(COL_FILE_ID.EFF_DATE) = mCArray_Tmp.data(i, COL_FILE_ID.EFF_DATE)
         pData(COL_FILE_ID.file) = mCArray_Tmp.data(i, COL_FILE_ID.file)
         pData(COL_FILE_ID.FILE_ID) = mCArray_Tmp.data(i, COL_FILE_ID.FILE_ID)
         pData(COL_FILE_ID.INSUR_COP_FILE_ID) = mCArray_Tmp.data(i, COL_FILE_ID.INSUR_COP_FILE_ID)
         pData(COL_FILE_ID.INSUR_COP_CODE) = mCArray_Tmp.data(i, COL_FILE_ID.INSUR_COP_CODE)
         num = num + 1
         mCArray_File.Add pData
      End If
   Next
   
   grdDataFile.row = 1
   mCGridEX_File.Rebind
   


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetFocusGridFile")
   Err.Raise gErrhandler.LastErrNo, "Set_Focus_Grid", gErrhandler.LastErrMsg
End Sub

Private Function initGrid() As Boolean
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_ColCount_File As Long
   Dim m_GXColumns() As GXColumn
   Dim m_GXColumns_File() As GXColumn
   Dim m_TotalWidth As Long
   
   Set mCGridEX_Company = New CGridEX
   Set mCArray_Company = New CgrdArray
   Set mCGridEX_File = New CGridEX
   Set mCArray_File = New CgrdArray

   Call Grid_Init_Default(grdDataCompany, False, True, True)
   Call Grid_Init_Default(grdDataFile, False, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสบริษัท", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อบริษัท", 9, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ที่อยู่สำนักงานใหญ่ 1", 9, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ที่อยู่สำนักงานใหญ' 2", 9, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ภาค", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จังหวัด", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "โทรศัพท์", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "โทรสาร", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "Web Site", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเหตุ", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 5, jgexAlignCenter)
   
   Call AddGridColumn(m_GXColumns_File, m_ColCount_File, jgexText, jgexEditNone, "ลำดับที่", 10, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns_File, m_ColCount_File, jgexText, jgexEditNone, "วันที่เริ่มใช้งาน", 20, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns_File, m_ColCount_File, jgexText, jgexEditNone, "ไฟล์", 11, jgexAlignCenter)
   
   m_TotalWidth = 41

   Call CrateGrid(grdDataCompany, m_GXColumns, m_TotalWidth, 400)
   Call CrateGrid(grdDataFile, m_GXColumns_File, m_TotalWidth, 400)
   
   Call mCArray_Company.init(CONST_COL_COUNT_COMPANY)
   Call mCArray_File.init(CONST_COL_COUNT_FILE)
   
   Call mCGridEX_Company.InitObject(grdDataCompany, mCArray_Company, , False)
   Call mCGridEX_File.InitObject(grdDataFile, mCArray_File, , False)

   mCGridEX_Company.AutoSortColumn = False
   mCGridEX_File.AutoSortColumn = False
   
   mCGridEX_Company.NotColumnResize = True
   mCGridEX_File.NotColumnResize = True
   
   grdDataCompany.AllowEdit = False
   grdDataFile.AllowEdit = False

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "initGrid")
   Err.Raise gErrhandler.LastErrNo, "initGrid", gErrhandler.LastErrMsg
End Function

Private Function LoadDataRegion() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim sData As String
   Dim pData(CONST_COL_COUNT_REGION) As String
   Dim i As Long

   LoadDataRegion = False

   Call mCArray_Region.init(CONST_COL_COUNT_REGION)
   mCArray_Region.Clear
   
   cboRegion.Clear

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_ID", gUser.UserID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, "ORG_LstRegion", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   RowCount = val(gSaSc.SASDGetValue(rcode, "RECORD_COUNT"))
   
   For i = 0 To RowCount - 1
      pData(COL_REGION.Region_Code) = SASDGetValue_Array(gSaSc, rcode, "REGION_CODE", i)
      pData(COL_REGION.Region_Name) = SASDGetValue_Array(gSaSc, rcode, "REGION_NAME", i)

      mCArray_Region.Add pData

      Call cboRegion.AddItem(pData(COL_REGION.Region_Name), i)
   Next i
   
   LoadDataRegion = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataRegion")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function LoadDataProvince() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim sData As String
   Dim pData(CONST_COL_COUNT_PROVINCE) As String
   Dim i As Long

   LoadDataProvince = False

   Call mCArray_Province.init(CONST_COL_COUNT_PROVINCE)
   mCArray_Province.Clear
   
   Call mCArrayS.init(CONST_COL_COUNT_PROVINCE)
   mCArrayS.Clear
   
   Call mCArrayM.init(CONST_COL_COUNT_PROVINCE)
   mCArrayM.Clear
   
   Call mCArrayN.init(CONST_COL_COUNT_PROVINCE)
   mCArrayN.Clear
   
   Call mCArrayE.init(CONST_COL_COUNT_PROVINCE)
   mCArrayE.Clear
   
   cboProvince.Clear

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then
      GoTo BEFORE_EXIT
   End If




   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "STATUS", gSTATUS_OK) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORDER_BY", gSTATUS_CANCEL) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "E1_LstProvince", pSASD, rcode, CALL_SERVICE_TIMEOUT + 100, Load_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   RowCount = val(gSaSc.SASDGetValue(rcode, "ROWS"))
   
   For i = 0 To RowCount - 1
      pData(COL_PROVINCE.Province_ID) = SASDGetValue_Array(gSaSc, rcode, "PRV_ID", i)
      pData(COL_PROVINCE.Province_Name) = SASDGetValue_Array(gSaSc, rcode, "PRV_NAME", i)
      pData(COL_PROVINCE.Region_Code) = SASDGetValue_Array(gSaSc, rcode, "REGION_CODE", i)

      mCArray_Province.Add pData
      
      Select Case pData(COL_PROVINCE.Region_Code)
         Case 3
            mCArrayS.Add pData
         Case 4
            mCArrayM.Add pData
         Case 5
            mCArrayN.Add pData
         Case 6
            mCArrayE.Add pData
      End Select

      Call cboProvince.AddItem(pData(COL_PROVINCE.Province_Name), i)
   Next i

   LoadDataProvince = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataProvince")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function LoadDataCompany() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim sData As String
   Dim pData(CONST_COL_COUNT_COMPANY) As String
   Dim i As Long

   'ข้อมูลสำหรับเก็บลง pipe
   Dim out_CompanyCode As String
   Dim out_CompanyName As String
   Dim out_Address1 As String
   Dim out_Address2 As String
   Dim out_Region As String
   Dim out_Province As String
   Dim out_Tel As String
   Dim out_Fax As String
   Dim out_Website As String
   Dim out_Remark As String
   Dim out_STATUS As String
   Dim out_CreateUser As String
   Dim out_CreateDate As String
   Dim out_UpdateUser As String
   Dim out_UpdateDate As String

   'ตัวเลขบอกลำดับข้อมูลบน pipe
   Dim lng_CompanyCode As Long
   Dim lng_CompanyName As Long
   Dim lng_Address1 As Long
   Dim lng_Address2 As Long
   Dim lng_Region As Long
   Dim lng_Province As Long
   Dim lng_Tel As Long
   Dim lng_Fax As Long
   Dim lng_Website As Long
   Dim lng_Remark As Long
   Dim lng_STATUS As Long
   Dim lng_CreateUser As Long
   Dim lng_CreateDate As Long
   Dim lng_UpdateUser As Long
   Dim lng_UpdateDate As Long
   Dim blnEOF As Boolean

   LoadDataCompany = False

   mCArray_Company.Clear
   mCGridEX_Company.Rebind

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then
      GoTo BEFORE_EXIT
   End If

   If Not modUtil.CallService(gSaSc, "E1_LstInsurCompany", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   out_CompanyCode = SASDGetValue(gSaSc, rcode, "INSUR_COP_CODE")
   out_CompanyName = SASDGetValue(gSaSc, rcode, "INSUR_COP_NAME")
   out_Address1 = SASDGetValue(gSaSc, rcode, "ADDR1")
   out_Address2 = SASDGetValue(gSaSc, rcode, "ADDR2")
   out_Region = SASDGetValue(gSaSc, rcode, "REGION_NAME")
   out_Province = SASDGetValue(gSaSc, rcode, "PRV_NAME")
   out_Tel = SASDGetValue(gSaSc, rcode, "ADDR_TEL")
   out_Fax = SASDGetValue(gSaSc, rcode, "ADDR_FAX")
   out_Website = SASDGetValue(gSaSc, rcode, "WEB_SITE")
   out_Remark = SASDGetValue(gSaSc, rcode, "REMARK")
   out_STATUS = SASDGetValue(gSaSc, rcode, "STATUS")
   out_CreateUser = SASDGetValue(gSaSc, rcode, "CREATE_USER")
   out_CreateDate = SASDGetValue(gSaSc, rcode, "CREATE_DATETIME")
   out_UpdateUser = SASDGetValue(gSaSc, rcode, "UPDATE_USER")
   out_UpdateDate = SASDGetValue(gSaSc, rcode, "UPDATE_DATETIME")
   RowCount = val(SASDGetValue(gSaSc, rcode, ROW_COUNT))

   lng_CompanyCode = 1
   lng_CompanyName = 1
   lng_Address1 = 1
   lng_Address2 = 1
   lng_Region = 1
   lng_Province = 1
   lng_Tel = 1
   lng_Fax = 1
   lng_Website = 1
   lng_Remark = 1
   lng_STATUS = 1
   lng_CreateUser = 1
   lng_CreateDate = 1
   lng_UpdateUser = 1
   lng_UpdateDate = 1

   For i = 0 To RowCount - 1
      pData(col.ORDER_NO) = i + 1
      pData(col.INSUR_COP_CODE) = Trim$(GetParam(out_CompanyCode, lng_CompanyCode, blnEOF))
      pData(col.Insur_Cop_Name) = Trim$(GetParam(out_CompanyName, lng_CompanyName, blnEOF))
      pData(col.Addr1) = Trim$(GetParam(out_Address1, lng_Address1, blnEOF))
      pData(col.Addr2) = Trim$(GetParam(out_Address2, lng_Address2, blnEOF))
      pData(col.Region) = Trim$(GetParam(out_Region, lng_Region, blnEOF))
      pData(col.Province) = Trim$(GetParam(out_Province, lng_Province, blnEOF))
      pData(col.Tel) = Trim$(GetParam(out_Tel, lng_Tel, blnEOF))
      pData(col.Fax) = Trim$(GetParam(out_Fax, lng_Fax, blnEOF))
      pData(col.Website) = Trim$(GetParam(out_Website, lng_Website, blnEOF))
      pData(col.Remark) = Trim$(GetParam(out_Remark, lng_Remark, blnEOF))

      pData(col.Status) = Trim$(GetParam(out_STATUS, lng_STATUS, blnEOF))
      If pData(col.Status) = ACTIVE_CODE Then
         pData(col.Status) = ACTIVE_NAME
      Else
         pData(col.Status) = CANCEL_NAME
      End If

      pData(col.Create_User) = Trim$(GetParam(out_CreateUser, lng_CreateUser, blnEOF))
      pData(col.Create_Date) = modDate.ThaiDate(Trim$(GetParam(out_CreateDate, lng_CreateDate, blnEOF)))
      pData(col.Update_User) = Trim$(GetParam(out_UpdateUser, lng_UpdateUser, blnEOF))
      pData(col.Update_Date) = modDate.ThaiDate(Trim$(GetParam(out_UpdateDate, lng_UpdateDate, blnEOF)))

      mCArray_Company.Add pData
   Next i

   mCGridEX_Company.Rebind
   LoadDataCompany = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataCompany")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function LoadDataFile() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim sData As String
   Dim pData(CONST_COL_COUNT_FILE) As String
   Dim i As Long

   Dim out_EffDate As String
   Dim out_FileID As String
   Dim out_INSUR_COP_FILE_ID As String
   Dim out_INSUR_COP_CODE As String

   Dim lng_EffDate As Long
   Dim lng_FileID As Long
   Dim lng_INSUR_COP_FILE_ID As Long
   Dim lng_INSUR_COP_CODE As Long
   Dim blnEOF As Boolean

   LoadDataFile = False

   Call mCArray_Tmp.init(CONST_COL_COUNT_FILE)
   mCArray_Tmp.Clear

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then
      GoTo BEFORE_EXIT
   End If

   If Not modUtil.CallService(gSaSc, "E1_LstInsurCompanyFile", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode, , , False) Then GoTo BEFORE_EXIT

   out_EffDate = SASDGetValue(gSaSc, rcode, "EFF_DATE")
   out_FileID = SASDGetValue(gSaSc, rcode, "FILE_ID")
   out_INSUR_COP_FILE_ID = SASDGetValue(gSaSc, rcode, "INSUR_COP_FILE_ID")
   out_INSUR_COP_CODE = SASDGetValue(gSaSc, rcode, "INSUR_COP_CODE")
   RowCount = val(SASDGetValue(gSaSc, rcode, ROW_COUNT))

   lng_EffDate = 1
   lng_FileID = 1
   lng_INSUR_COP_FILE_ID = 1
   lng_INSUR_COP_CODE = 1

   For i = 0 To RowCount - 1
      pData(COL_FILE_ID.ORDER_NO) = i + 1
      pData(COL_FILE_ID.EFF_DATE) = modDate.ThaiDate(Trim$(GetParam(out_EffDate, lng_EffDate, blnEOF)))
      pData(COL_FILE_ID.FILE_ID) = Trim$(GetParam(out_FileID, lng_FileID, blnEOF))
      
      If pData(COL_FILE_ID.FILE_ID) <> "" Then
         pData(COL_FILE_ID.file) = modConstants.FILE_NAME
      Else
         pData(COL_FILE_ID.file) = modConstants.NON_FILE_NAME
      End If
      
      pData(COL_FILE_ID.INSUR_COP_FILE_ID) = Trim$(GetParam(out_INSUR_COP_FILE_ID, lng_INSUR_COP_FILE_ID, blnEOF))
      pData(COL_FILE_ID.INSUR_COP_CODE) = Trim$(GetParam(out_INSUR_COP_CODE, lng_INSUR_COP_CODE, blnEOF))

      mCArray_Tmp.Add pData
   Next i
   
   LoadDataFile = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataFile")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function


Private Function SaveData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim Code As String
   Dim Name As String
   Dim Addr1 As String
   Dim Addr2 As String
   Dim PrvID As String
   Dim Tel As String
   Dim Fax As String
   Dim Website As String
   Dim Remark As String
   Dim Status As String
   Dim FileCnt As String

   SaveData = False

   Code = Trim$(txtCompanyCode.Text)
   Name = Trim$(txtCompanyName.Text)
   Addr1 = Trim$(txtAddress1.Text)
   Addr2 = Trim$(txtAddress2.Text)
   PrvID = mCArray_Province(cboProvince.listindex + 1, COL_PROVINCE.Province_ID)
   Tel = Trim$(txtTel.Text)
   Fax = Trim$(txtFax.Text)
   Website = Trim$(txtWebSite.Text)

   Remark = Trim$(txtRemark.Text)

   If chkStatus.value = 0 Then
      Status = CANCEL_CODE
   Else
      Status = ACTIVE_CODE
   End If

'   FileCnt = grdDataFile.ItemCount

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "INSUR_COP_CODE", Code) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "INSUR_COP_NAME", Name) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ADDR1", Addr1) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ADDR2", Addr2) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ADDR_PRV_ID", PrvID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ADDR_TEL", Tel) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ADDR_FAX", Fax) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "WEB_SITE", Website) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REMARK", Remark) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "STATUS", Status) Then GoTo BEFORE_EXIT

'   If Not SASDAddVar(gSaSc, pSASD, "ROW_COUNT", Status) Then GoTo BEFORE_EXIT

   If iMode = Add Then
      If Not modUtil.CallService(gSaSc, "E1_InsInsurCompany", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
      If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
   Else: iMode = edit
      If Not modUtil.CallService(gSaSc, "E1_UpdInsurCompany", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT
      If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT
   End If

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
   Code = Trim$(mCArray_Company.data(grdDataCompany.RowIndex(grdDataCompany.row), col.INSUR_COP_CODE))

   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "INSUR_COP_CODE", Code) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "E1_DelInsurCompany", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT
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

'================================== EVENT ======================================

Private Sub Form_Load()
On Error GoTo ErrHandle

   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set mCGridEX_Company = New CGridEX
   Set mCGridEX_File = New CGridEX
   Set mCArray_Company = New CgrdArray
   Set mCArray_File = New CgrdArray
   Set mCArray_Tmp = New CgrdArray
   Set mCArray_Region = New CgrdArray
   Set mCArray_Province = New CgrdArray
   
   Set mCArrayN = New CgrdArray
   Set mCArrayE = New CgrdArray
   Set mCArrayS = New CgrdArray
   Set mCArrayM = New CgrdArray
   
   Me.tag = SCREEN_ID
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdFile.tag = "UPLOAD"
   
   Call InitForm_Style(Me, True, True)
   Call initGrid

   Call LoadDataRegion
   Call LoadDataProvince
   Call LoadDataFile
   Call LoadDataCompany

   If grdDataCompany.ItemCount > 0 Then
      iMode = Ready
      cmdFile.enabled = cBoolTag(cmdFile.tag)
   Else
      iMode = Initial
      cmdFile.enabled = False
   End If

   Call SetMode(Me, iMode)
   Call SetControl(False)
   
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
   Set mCGridEX_Company = Nothing
   Set mCGridEX_File = Nothing
   Set mCArray_Company = Nothing
   Set mCArray_File = Nothing
   Set mCArray_Tmp = Nothing
   Set mCArray_Region = Nothing
   Set mCArray_Province = Nothing
   Set frmEMSS163 = Nothing

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdDataCompany_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle

   If Not mCArray_Company Is Nothing Then
      If mCArray_Company.ItemCount > 0 Then

         If grdDataCompany.row = -1 Then
            grdDataCompany.row = 0
         End If

         txtCompanyCode.Text = mCArray_Company(grdDataCompany.row, col.INSUR_COP_CODE)
         txtCompanyName.Text = mCArray_Company(grdDataCompany.row, col.Insur_Cop_Name)
         txtAddress1.Text = mCArray_Company(grdDataCompany.row, col.Addr1)
         txtAddress2.Text = mCArray_Company(grdDataCompany.row, col.Addr2)
         cboRegion.Text = mCArray_Company(grdDataCompany.row, col.Region)
         cboProvince.Text = mCArray_Company(grdDataCompany.row, col.Province)
         txtTel.Text = mCArray_Company(grdDataCompany.row, col.Tel)
         txtFax.Text = mCArray_Company(grdDataCompany.row, col.Fax)
         txtWebSite.Text = mCArray_Company(grdDataCompany.row, col.Website)
         txtRemark.Text = mCArray_Company(grdDataCompany.row, col.Remark)

         If mCArray_Company(grdDataCompany.row, col.Status) = ACTIVE_NAME Then
            chkStatus.value = 1
         Else
            chkStatus.value = 0
         End If

         txtCreateUser.Text = mCArray_Company(grdDataCompany.row, col.Create_User)
         txtCreateDate.Text = mCArray_Company(grdDataCompany.row, col.Create_Date)
         txtUpdateUser.Text = mCArray_Company(grdDataCompany.row, col.Update_User)
         txtUpdateDate.Text = mCArray_Company(grdDataCompany.row, col.Update_Date)
         
         Call ShowGridFile(mCArray_Company(grdDataCompany.row, col.INSUR_COP_CODE))
         
      End If
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdDataCompany_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboRegion_Click()
On Error GoTo ErrHandle

   Dim pData(CONST_COL_COUNT_PROVINCE) As String
   Dim i As Long
   Dim tmp As String
   
   tmp = mCArray_Region(cboRegion.listindex + 1, COL_REGION.Region_Code)
   
   mCArray_Province.Clear
   cboProvince.Clear
   
   Select Case tmp
      Case 3
         For i = 0 To mCArrayS.ItemCount - 1
            pData(COL_PROVINCE.Province_ID) = mCArrayS.data(i, COL_PROVINCE.Province_ID)
            pData(COL_PROVINCE.Province_Name) = mCArrayS.data(i, COL_PROVINCE.Province_Name)
            pData(COL_PROVINCE.Region_Code) = mCArrayS.data(i, COL_PROVINCE.Region_Code)
            
            mCArray_Province.Add pData
            Call cboProvince.AddItem(pData(COL_PROVINCE.Province_Name), i)
         Next i
      Case 4
         For i = 0 To mCArrayM.ItemCount - 1
            pData(COL_PROVINCE.Province_ID) = mCArrayM.data(i, COL_PROVINCE.Province_ID)
            pData(COL_PROVINCE.Province_Name) = mCArrayM.data(i, COL_PROVINCE.Province_Name)
            pData(COL_PROVINCE.Region_Code) = mCArrayM.data(i, COL_PROVINCE.Region_Code)
            
            mCArray_Province.Add pData
            Call cboProvince.AddItem(pData(COL_PROVINCE.Province_Name), i)
         Next i
      Case 5
         For i = 0 To mCArrayN.ItemCount - 1
            pData(COL_PROVINCE.Province_ID) = mCArrayN.data(i, COL_PROVINCE.Province_ID)
            pData(COL_PROVINCE.Province_Name) = mCArrayN.data(i, COL_PROVINCE.Province_Name)
            pData(COL_PROVINCE.Region_Code) = mCArrayN.data(i, COL_PROVINCE.Region_Code)
            
            mCArray_Province.Add pData
            Call cboProvince.AddItem(pData(COL_PROVINCE.Province_Name), i)
         Next i
      Case 6
         For i = 0 To mCArrayE.ItemCount - 1
            pData(COL_PROVINCE.Province_ID) = mCArrayE.data(i, COL_PROVINCE.Province_ID)
            pData(COL_PROVINCE.Province_Name) = mCArrayE.data(i, COL_PROVINCE.Province_Name)
            pData(COL_PROVINCE.Region_Code) = mCArrayE.data(i, COL_PROVINCE.Region_Code)
            
            mCArray_Province.Add pData
            Call cboProvince.AddItem(pData(COL_PROVINCE.Province_Name), i)
         Next i
   End Select

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboRegion_Click")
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
   
   Dim Code As String
   Code = mCArray_Company(grdDataCompany.row, col.INSUR_COP_CODE)

   If grdDataCompany.ItemCount = 0 Then
      iMode = Initial
      mLock.UnlockUI
   Else
      iMode = Ready
   End If
   
   txtCompanyCode.enabled = True

   Call SetMode(Me, iMode)
   Call ClearField
   Call SetControl(False)
   Call SetFocusGridCompany(Code)
   
   cmdFile.enabled = cBoolTag(cmdFile.tag)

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
   Call ClearGridFile
   Call SetControl(True)
   Call SetMode(Me, iMode)
   
   mLock.UnlockUI
   txtCompanyCode.SetFocus
   chkStatus.value = 1
   cmdFile.enabled = False

BEFORE_EXIT:
    If Not mLock Is Nothing Then mLock.UnlockUI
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
   txtCompanyCode.enabled = False
   txtCompanyName.SetFocus

BEFORE_EXIT:
    If Not mLock Is Nothing Then mLock.UnlockUI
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

   Dim Code As String
   Code = Trim$(txtCompanyCode.Text)

   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not SaveData Then GoTo BEFORE_EXIT
   
   Call LoadDataFile
   Call LoadDataCompany
   If grdDataCompany.ItemCount = 0 Then
      iMode = Initial
   Else
      iMode = Ready
   End If

   Call SetFocusGridCompany(Code)
   Call SetControl(False)
   Call SetMode(Me, iMode)
   
   txtCompanyCode.enabled = True
   cmdFile.enabled = cBoolTag(cmdFile.tag)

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

   Dim sRow As String
   sRow = grdDataCompany.row

   Dim sDetail As String
   sDetail = Replace(TITLE_NAME, "ข้อมูล", "")

   If MsgBox(GetMsg(Delete_Data_Confirm, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   If Not DeleteData Then GoTo BEFORE_EXIT

   Call LoadDataFile
   Call LoadDataCompany
   If Not grdDataCompany.ItemCount > 0 Then
      Call ClearField
      iMode = Initial
      mLock.UnlockUI
   Else
      grdDataCompany.row = sRow
      Call grdDataCompany_RowColChange(grdDataCompany.row, 1)
      iMode = Ready
   End If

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

Private Sub cmdFile_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim row As Long
   Dim frm As frmEMSS153
   Set frm = New frmEMSS153
   row = grdDataFile.row
   
   frm.INSUR_COP_FILE_ID = mCArray_File(grdDataFile.row, COL_FILE_ID.INSUR_COP_FILE_ID)
   frm.INSUR_COP_CODE = mCArray_Company(grdDataCompany.row, col.INSUR_COP_CODE)
   frm.FILE_ID = mCArray_File(grdDataFile.row, COL_FILE_ID.FILE_ID)
   frm.EFF_DATE = mCArray_File(grdDataFile.row, COL_FILE_ID.EFF_DATE)
   
   Load frm
   frm.Show vbModal
   
   Call LoadDataFile
   Call ShowGridFile(mCArray_Company(grdDataCompany.row, col.INSUR_COP_CODE))
  

   If grdDataCompany.ItemCount > 0 Then
      iMode = Ready
   Else
      iMode = Initial
   End If

   Call SetMode(Me, iMode)
   Call SetControl(False)
   
   If row > mCArray_File.ItemCount Then row = mCArray_File.ItemCount
   grdDataFile.row = row
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFile_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Function ClearGridFile()
On Error GoTo ErrHandle
   
   If mCArray_File.ItemCount <= 0 Then GoTo BEFORE_EXIT
   
   mCArray_File.Clear
   mCGridEX_File.Rebind
   
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGridFile")
   Err.Raise gErrhandler.LastErrNo, "ClearGridFile", gErrhandler.LastErrMsg
End Function
