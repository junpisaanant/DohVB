VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS151 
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
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10380
      TabIndex        =   12
      Top             =   6525
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   8
      Top             =   6525
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1395
      TabIndex        =   9
      Top             =   6525
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2790
      TabIndex        =   10
      Top             =   6525
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6480
      Left            =   0
      TabIndex        =   14
      Top             =   0
      Width           =   11715
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         Height          =   2535
         Left            =   120
         TabIndex        =   24
         Top             =   3360
         Width           =   11415
         Begin VB.ComboBox cboInsurGroup 
            Height          =   315
            Left            =   7750
            TabIndex        =   39
            Top             =   645
            Width           =   2385
         End
         Begin VB.CheckBox chkStatus 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ใช้งาน"
            Height          =   195
            Left            =   2280
            TabIndex        =   7
            Top             =   2220
            Width           =   855
         End
         Begin EMS.SmartTextBox txtInsurPriceName 
            Height          =   315
            Left            =   2280
            TabIndex        =   1
            Top             =   645
            Width           =   3450
            _ExtentX        =   6085
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   50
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
         Begin EMS.SmartTextBox txtLawPrice 
            Height          =   315
            Left            =   2280
            TabIndex        =   2
            Top             =   1020
            Width           =   1030
            _ExtentX        =   1826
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
         Begin EMS.SmartTextBox txtCLS1Price 
            Height          =   315
            Left            =   2280
            TabIndex        =   3
            Top             =   1425
            Width           =   1030
            _ExtentX        =   1826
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
         Begin EMS.SmartTextBox txtCLS2Price 
            Height          =   315
            Left            =   4380
            TabIndex        =   4
            Top             =   1425
            Width           =   1030
            _ExtentX        =   1826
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
         Begin EMS.SmartTextBox txtCLS3Price 
            Height          =   315
            Left            =   6540
            TabIndex        =   5
            Top             =   1425
            Width           =   1030
            _ExtentX        =   1826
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
            TabIndex        =   6
            Top             =   1815
            Width           =   7820
            _ExtentX        =   13785
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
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
         Begin EMS.SmartTextBox txtInsurPriceCode 
            Height          =   315
            Left            =   2280
            TabIndex        =   0
            Top             =   240
            Width           =   1530
            _ExtentX        =   2699
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   10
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
         Begin EMS.SmartTextBox txtCLS3PricePlus 
            Height          =   315
            Left            =   9060
            TabIndex        =   42
            Top             =   1425
            Width           =   1030
            _ExtentX        =   1826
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
         Begin VB.Label lblBath 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "บาท"
            Height          =   195
            Index           =   1
            Left            =   10200
            TabIndex        =   43
            Top             =   1425
            Width           =   285
         End
         Begin VB.Label lblCLS3Plus 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ชั้น 3 พลัส"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   8250
            TabIndex        =   41
            Top             =   1425
            Width           =   705
         End
         Begin VB.Label lblInsurGrpName 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "อัตราเบี้ยประกันภัย"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   6310
            TabIndex        =   40
            Top             =   705
            Width           =   1350
         End
         Begin VB.Label lblInsurPriceName 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ชื่อประเภทรถ/ขนาด/ที่นั่ง"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   405
            TabIndex        =   37
            Top             =   645
            Width           =   1785
         End
         Begin VB.Label lblStatus 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "สถานะ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1725
            TabIndex        =   36
            Top             =   2205
            Width           =   465
         End
         Begin VB.Label lblLawPrice 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ราคาภาคบังคับ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1170
            TabIndex        =   35
            Top             =   1020
            Width           =   1020
         End
         Begin VB.Label lblCLS 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ราคาภาคสมัครใจ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   510
            TabIndex        =   34
            Top             =   1425
            Width           =   1200
         End
         Begin VB.Label lblCLS2 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ชั้น 2"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   3930
            TabIndex        =   33
            Top             =   1425
            Width           =   360
         End
         Begin VB.Label lblCLS3 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ชั้น 3"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   6060
            TabIndex        =   32
            Top             =   1425
            Width           =   360
         End
         Begin VB.Label lblRemark 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "หมายเหตุ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1515
            TabIndex        =   31
            Top             =   1815
            Width           =   675
         End
         Begin VB.Label lblInsurPriceCode 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "รหัสประเภทรถ / ขนาด / ที่นั่ง"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   135
            TabIndex        =   30
            Top             =   240
            Width           =   2055
         End
         Begin VB.Label lblBath 
            BackColor       =   &H00FFFFFF&
            Caption         =   "บาท"
            Height          =   255
            Index           =   0
            Left            =   3400
            TabIndex        =   29
            Top             =   1020
            Width           =   375
         End
         Begin VB.Label lblCLS1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ชั้น 1"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1845
            TabIndex        =   28
            Top             =   1425
            Width           =   345
         End
         Begin VB.Label lblBath 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "บาท"
            Height          =   195
            Index           =   2
            Left            =   5520
            TabIndex        =   27
            Top             =   1425
            Width           =   285
         End
         Begin VB.Label lblBath 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "บาท"
            Height          =   195
            Index           =   3
            Left            =   7680
            TabIndex        =   26
            Top             =   1425
            Width           =   285
         End
         Begin VB.Label lblBath 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "บาท"
            Height          =   195
            Index           =   4
            Left            =   3400
            TabIndex        =   25
            Top             =   1425
            Width           =   285
         End
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   495
         Left            =   120
         TabIndex        =   15
         Top             =   5940
         Width           =   11535
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   600
            TabIndex        =   16
            TabStop         =   0   'False
            Top             =   75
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
            Left            =   3600
            TabIndex        =   17
            Top             =   75
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            Alignment       =   2
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   14737632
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
         Begin EMS.SmartTextBox txtUpdateUser 
            Height          =   315
            Left            =   6480
            TabIndex        =   18
            TabStop         =   0   'False
            Top             =   75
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
            Left            =   9480
            TabIndex        =   19
            TabStop         =   0   'False
            Top             =   75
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
         Begin VB.Label Label4 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ผู้สร้าง"
            Height          =   255
            Left            =   0
            TabIndex        =   23
            Top             =   75
            Width           =   495
         End
         Begin VB.Label Label5 
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2880
            TabIndex        =   22
            Top             =   75
            Width           =   735
         End
         Begin VB.Label Label6 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ผู้ปรับปรุง"
            Height          =   255
            Left            =   5760
            TabIndex        =   21
            Top             =   75
            Width           =   735
         End
         Begin VB.Label Label7 
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8520
            TabIndex        =   20
            Top             =   75
            Width           =   975
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   3015
         Left            =   150
         TabIndex        =   38
         Top             =   270
         Width           =   11385
         _ExtentX        =   20082
         _ExtentY        =   5318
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
         ColumnsCount    =   1
         Column(1)       =   "frmEMSS151.frx":0000
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmEMSS151.frx":00C8
         FormatStyle(2)  =   "frmEMSS151.frx":0224
         FormatStyle(3)  =   "frmEMSS151.frx":02D4
         FormatStyle(4)  =   "frmEMSS151.frx":0388
         FormatStyle(5)  =   "frmEMSS151.frx":0460
         FormatStyle(6)  =   "frmEMSS151.frx":0518
         FormatStyle(7)  =   "frmEMSS151.frx":05F8
         ImageCount      =   0
         PrinterProperties=   "frmEMSS151.frx":0618
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   13
      Top             =   6525
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   8985
      TabIndex        =   11
      Top             =   6525
      Visible         =   0   'False
      Width           =   1335
   End
End
Attribute VB_Name = "frmEMSS151"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmEMSS151"
Private Const SCREEN_ID = "EMSS151"
Private Const TITLE_NAME = "ข้อมูลประเภทรถ/ขนาด/ที่นั่ง"

Private mLock As clsLockUI
Private mCArray As CgrdArray
Private mCArray_cbo As CgrdArray
Private mCGridEx As CGridEX
Private iMode As Enum_ScrMode
Private CurrentRow As Long

Private Const CONST_COL_COUNT = 16

Private Enum COL
   ORDER_NO = 0
   Insur_Price_Code
   Insur_Price_Name
   Insur_Grp_Name
   Insur_Law_Price
   Insur_CLS1_Price
   Insur_CLS2_Price
   Insur_CLS3_Price
   Insur_CLS3_Price_Plus
   Remark
   Status
   INSUR_GRP_ID
   Create_User
   Create_Date
   Update_User
   Update_Date
End Enum

Private Enum COL_CBO
   C_INSUR_GRP_ID = 0
   C_INSUR_GRP_NAME
   C_COUNT
End Enum

'==================================== SUB PROGRAM ==============================

Private Sub ClearField()
On Error GoTo ErrHandle

   Dim obj As control
   For Each obj In Me
       If (TypeOf obj Is SmartTextBox) Then
           obj.Text = ""
       End If
   Next obj
   
   chkStatus.value = False
   cboInsurGroup.Text = ""
   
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

Private Function CDbl_EX(strTEMP As String) As Double
On Error GoTo ErrHandle
   
   If Trim$(strTEMP) = "" Then
      CDbl_EX = "0"
      GoTo BEFORE_EXIT
   End If
   
   CDbl_EX = CDbl(strTEMP)
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CDbl_EX")
   Err.Raise gErrhandler.LastErrNo, "CDbl_EX", gErrhandler.LastErrMsg
End Function

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False
'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@
'@@@@@  Check Null  @@@@@  Check Null  @@@@@  Check Null  @@@@@  Check Null  @@@@@  Check Null  @
'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@
   
   If Trim$(txtInsurPriceCode.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblInsurPriceCode.Caption, " โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtInsurPriceCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtInsurPriceName.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblInsurPriceName.Caption, " โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtInsurPriceName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If GetListIndexByText(cboInsurGroup) < 0 Then
      MsgBox GetMsg(Missing_Data, lblInsurGrpName.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If cboInsurGroup.enabled Then
         cboInsurGroup.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not IsNumeric(txtLawPrice.Text) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblLawPrice.Caption, " โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtLawPrice.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(txtLawPrice.Text) <> "" Then
      If Not CheckNumberFloating(txtLawPrice.Text, gConstFormat_16Digit) Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblLawPrice.Caption, " [ตัวเลขทศนิยม 14,2]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtLawPrice.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not IsNumeric(txtCLS1Price.Text) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblCLS.Caption & lblCLS1.Caption, " โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtCLS1Price.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(txtCLS1Price.Text) <> "" Then
      If Not CheckNumberFloating(txtCLS1Price.Text, gConstFormat_16Digit) Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblCLS1.Caption, " [ตัวเลขทศนิยม 14,2]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtCLS1Price.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not IsNumeric(txtCLS2Price.Text) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblCLS.Caption & lblCLS2.Caption, " โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtCLS2Price.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(txtCLS2Price.Text) <> "" Then
      If Not CheckNumberFloating(txtCLS2Price.Text, gConstFormat_16Digit) Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblCLS.Caption & lblCLS2.Caption, " [ตัวเลขทศนิยม 14,2]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtCLS2Price.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not IsNumeric(txtCLS3Price.Text) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblCLS.Caption & lblCLS3.Caption, " โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtCLS3Price.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(txtCLS3Price.Text) <> "" Then
      If Not CheckNumberFloating(txtCLS3Price.Text, gConstFormat_16Digit) Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblCLS.Caption & lblCLS3.Caption, " [ตัวเลขทศนิยม 14,2]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtCLS3Price.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Trim$(txtCLS3PricePlus.Text) <> "" Then
      If Not IsNumeric(txtCLS3PricePlus.Text) Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblCLS.Caption & lblCLS3Plus.Caption, " โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtCLS3PricePlus.SetFocus
         GoTo BEFORE_EXIT
      End If
      If Not CheckNumberFloating(txtCLS3PricePlus.Text, gConstFormat_16Digit) Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblCLS.Caption & lblCLS3Plus.Caption, " [ตัวเลขทศนิยม 14,2]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtCLS3PricePlus.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   ValidateData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub SetFocusGrid(ByVal pCode As String)
On Error GoTo ErrHandle
   
   Dim i As Long
   For i = 1 To mCArray.ItemCount
      If pCode = mCArray.data(i, COL.Insur_Price_Code) Then
         grdData.row = i
         
         txtInsurPriceCode.Text = mCArray.data(i, COL.Insur_Price_Code)
         txtInsurPriceName.Text = mCArray.data(i, COL.Insur_Price_Name)
         txtLawPrice.Text = mCArray.data(i, COL.Insur_Law_Price)
         txtCLS1Price.Text = mCArray.data(i, COL.Insur_CLS1_Price)
         txtCLS2Price.Text = mCArray.data(i, COL.Insur_CLS2_Price)
         txtCLS3Price.Text = mCArray.data(i, COL.Insur_CLS3_Price)
         txtRemark.Text = mCArray.data(i, COL.Remark)
   
         If mCArray.data(i, COL.Status) = ACTIVE_NAME Then
            chkStatus.value = 1
         Else
            chkStatus.value = 0
         End If
         
         txtCreateUser.Text = mCArray.data(i, COL.Create_User)
         txtCreateDate.Text = mCArray.data(i, COL.Create_Date)
         txtUpdateUser.Text = mCArray.data(i, COL.Update_User)
         txtUpdateDate.Text = mCArray.data(i, COL.Update_Date)
         
         cboInsurGroup.Text = mCArray.data(i, COL.Insur_Grp_Name)
         
         Exit For
      End If
   Next
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Set_Focus_Grid")
   Err.Raise gErrhandler.LastErrNo, "Set_Focus_Grid", gErrhandler.LastErrMsg
End Sub

Private Function initGrid() As Boolean
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   
   Call Grid_Init_Default(grdData, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสประเภทรถ/ขนาด/ที่นั่ง", 7, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อประเภทรถ/ขนาด/ที่นั่ง", 7, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "อัตราเบี้ยประกันภัย", 7, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคากรมธรรม์ภาคบังคับ", 7, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคากรมธรรม์ภาคสมัครใจชั้น 1", 7, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคากรมธรรม์ภาคสมัครใจชั้น 2", 7, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคากรมธรรม์ภาคสมัครใจชั้น 3", 7, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคากรมธรรม์ภาคสมัครใจชั้น 3 พลัส", 7, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายละเอียด", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 3, jgexAlignCenter)
   m_TotalWidth = 37

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 400)
   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   grdData.AllowEdit = False

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "initGrid")
   Err.Raise gErrhandler.LastErrNo, "initGrid", gErrhandler.LastErrMsg
End Function

Private Function loadCboInsurGroup() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim pData(COL_CBO.C_COUNT) As String
   Dim i As Long
   Dim cls As clsPipeData

   loadCboInsurGroup = False
   
   Set mCArray_cbo = New CgrdArray
   Call mCArray_cbo.init(COL_CBO.C_COUNT)
   
   mCArray_cbo.Clear
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSaSc, pSASD, "STATUS", "Y") Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, "E1_LstInsurGroup", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode, , , False) Then GoTo BEFORE_EXIT
   
   RowCount = SASDGetValue(gSaSc, rcode, row_count)
   
   Set cls = New clsPipeData
   Call cls.init(gSaSc, ColumnPipe, RowCount, COL_CBO.C_COUNT, rcode)
   Call cls.SetValue(COL_CBO.C_INSUR_GRP_ID, "INSUR_GRP_ID")
   Call cls.SetValue(COL_CBO.C_INSUR_GRP_NAME, "INSUR_GRP_NAME")
   
   For i = 0 To RowCount - 1
      pData(COL_CBO.C_INSUR_GRP_ID) = cls.GetValue(COL_CBO.C_INSUR_GRP_ID)
      pData(COL_CBO.C_INSUR_GRP_NAME) = cls.GetValue(COL_CBO.C_INSUR_GRP_NAME)
      
      cboInsurGroup.AddItem pData(COL_CBO.C_INSUR_GRP_NAME)
      mCArray_cbo.Add pData
   Next i
   
   loadCboInsurGroup = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "loadCboInsurGroup")
   Err.Raise gErrhandler.LastErrNo, "loadCboInsurGroup", gErrhandler.LastErrMsg
End Function

Private Function LoadData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim sData As String
   Dim pData(CONST_COL_COUNT) As String
   Dim i As Long
   
   'ข้อมูลสำหรับเก็บลง pipe
   Dim out_InsurPriceCode As String
   Dim out_InsurPriceName As String
   Dim out_InsurGrpId As String
   Dim out_InsurGrpName As String
   Dim out_LawPrice As String
   Dim out_CLS1Price As String
   Dim out_CLS2Price As String
   Dim out_CLS3Price As String
   Dim out_CLS3PricePlus As String
   Dim out_Remark As String
   Dim out_STATUS As String
   Dim out_CreateUser As String
   Dim out_CreateDate As String
   Dim out_UpdateUser As String
   Dim out_UpdateDate As String
   
   'ตัวเลขบอกลำดับข้อมูลบน pipe
   Dim lng_InsurPriceCode As Long
   Dim lng_InsurPriceName As Long
   Dim lng_InsurGrpId As Long
   Dim lng_InsurGrpName As Long
   Dim lng_LawPrice As Long
   Dim lng_CLS1Price As Long
   Dim lng_CLS2Price As Long
   Dim lng_CLS3Price As Long
   Dim Ing_CLS3PricePlus As Long
   Dim lng_Remark As Long
   Dim lng_STATUS As Long
   Dim lng_CreateUser As Long
   Dim lng_CreateDate As Long
   Dim lng_UpdateUser As Long
   Dim lng_UpdateDate As Long
   Dim blnEOF As Boolean
   
   LoadData = False

   mCArray.Clear
   mCGridEx.Rebind
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not modUtil.CallService(gSaSc, "E1_LstInsurPrice", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   out_InsurPriceCode = SASDGetValue(gSaSc, rcode, "INSUR_PRICE_CODE")
   out_InsurPriceName = SASDGetValue(gSaSc, rcode, "INSUR_PRICE_NAME")
   out_InsurGrpId = SASDGetValue(gSaSc, rcode, "INSUR_GRP_ID")
   out_InsurGrpName = SASDGetValue(gSaSc, rcode, "INSUR_GRP_NAME")
   out_LawPrice = SASDGetValue(gSaSc, rcode, "INSUR_LAW_PRICE")
   out_CLS1Price = SASDGetValue(gSaSc, rcode, "INSUR_CLS1_PRICE")
   out_CLS2Price = SASDGetValue(gSaSc, rcode, "INSUR_CLS2_PRICE")
   out_CLS3Price = SASDGetValue(gSaSc, rcode, "INSUR_CLS3_PRICE")
   out_CLS3PricePlus = SASDGetValue(gSaSc, rcode, "INSUR_CLS3_PRICE_PLUS")
   out_Remark = SASDGetValue(gSaSc, rcode, "REMARK")
   out_STATUS = SASDGetValue(gSaSc, rcode, "STATUS")
   out_CreateUser = SASDGetValue(gSaSc, rcode, "CREATE_USER")
   out_CreateDate = SASDGetValue(gSaSc, rcode, "CREATE_DATETIME")
   out_UpdateUser = SASDGetValue(gSaSc, rcode, "UPDATE_USER")
   out_UpdateDate = SASDGetValue(gSaSc, rcode, "UPDATE_DATETIME")
   RowCount = val(SASDGetValue(gSaSc, rcode, row_count))
   
   lng_InsurPriceCode = 1
   lng_InsurPriceName = 1
   lng_InsurGrpId = 1
   lng_InsurGrpName = 1
   lng_LawPrice = 1
   lng_CLS1Price = 1
   lng_CLS2Price = 1
   lng_CLS3Price = 1
   Ing_CLS3PricePlus = 1
   lng_Remark = 1
   lng_STATUS = 1
   lng_CreateUser = 1
   lng_CreateDate = 1
   lng_UpdateUser = 1
   lng_UpdateDate = 1
   
   For i = 0 To RowCount - 1
      pData(COL.ORDER_NO) = i + 1
      pData(COL.Insur_Price_Code) = Trim$(GetParam(out_InsurPriceCode, lng_InsurPriceCode, blnEOF))
      pData(COL.Insur_Price_Name) = Trim$(GetParam(out_InsurPriceName, lng_InsurPriceName, blnEOF))
      pData(COL.Insur_Law_Price) = Format_Number(Trim$(GetParam(out_LawPrice, lng_LawPrice, blnEOF)))
      pData(COL.Insur_CLS1_Price) = Format_Number(Trim$(GetParam(out_CLS1Price, lng_CLS1Price, blnEOF)))
      pData(COL.Insur_CLS2_Price) = Format_Number(Trim$(GetParam(out_CLS2Price, lng_CLS2Price, blnEOF)))
      pData(COL.Insur_CLS3_Price) = Format_Number(Trim$(GetParam(out_CLS3Price, lng_CLS3Price, blnEOF)))
      pData(COL.Insur_CLS3_Price_Plus) = Format_Number(Trim$(GetParam(out_CLS3PricePlus, Ing_CLS3PricePlus, blnEOF)))
      pData(COL.Remark) = Trim$(GetParam(out_Remark, lng_Remark, blnEOF))
      
      pData(COL.Status) = Trim$(GetParam(out_STATUS, lng_STATUS, blnEOF))
      If pData(COL.Status) = ACTIVE_CODE Then
         pData(COL.Status) = ACTIVE_NAME
      Else
         pData(COL.Status) = CANCEL_NAME
      End If
   
      pData(COL.INSUR_GRP_ID) = Trim$(GetParam(out_InsurGrpId, lng_InsurGrpId, blnEOF))
      pData(COL.Insur_Grp_Name) = Trim$(GetParam(out_InsurGrpName, lng_InsurGrpName, blnEOF))
   
      pData(COL.Create_User) = Trim$(GetParam(out_CreateUser, lng_CreateUser, blnEOF))
      pData(COL.Create_Date) = modDate.ThaiDate(Trim$(GetParam(out_CreateDate, lng_CreateDate, blnEOF)))
      pData(COL.Update_User) = Trim$(GetParam(out_UpdateUser, lng_UpdateUser, blnEOF))
      pData(COL.Update_Date) = modDate.ThaiDate(Trim$(GetParam(out_UpdateDate, lng_UpdateDate, blnEOF)))
      
      mCArray.Add pData
   Next i
   
   mCGridEx.Rebind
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
   Dim Code As String
   Dim Name As String
   Dim LawPrice As String
   Dim CLS1Price As String
   Dim CLS2Price As String
   Dim CLS3Price As String
   Dim CLS3PricePlus As String
   Dim Remark As String
   Dim Status As String
   Dim INSUR_GRP_ID As String
   Dim INSUR_PRICE_CODE_OLD As String

   SaveData = False

   Code = Trim$(txtInsurPriceCode.Text)
   Name = Trim$(txtInsurPriceName.Text)
   INSUR_GRP_ID = mCArray_cbo(cboInsurGroup.listindex + 1, COL_CBO.C_INSUR_GRP_ID)
   
   LawPrice = txtLawPrice.Text
   LawPrice = CDbl_EX(LawPrice)
   
   CLS1Price = txtCLS1Price.Text
   CLS1Price = CDbl_EX(CLS1Price)

   CLS2Price = txtCLS2Price.Text
   CLS2Price = CDbl_EX(CLS2Price)
   
   CLS3Price = txtCLS3Price.Text
   CLS3Price = CDbl_EX(CLS3Price)
   
   CLS3PricePlus = txtCLS3PricePlus.Text
   CLS3PricePlus = CDbl_EX(CLS3PricePlus)
   
   Remark = Trim$(txtRemark.Text)
   
   If chkStatus.value = 0 Then
      Status = CANCEL_CODE
   Else
      Status = ACTIVE_CODE
   End If
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "INSUR_PRICE_CODE", Code) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "INSUR_PRICE_NAME", Name) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "INSUR_GRP_ID", INSUR_GRP_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "INSUR_LAW_PRICE", LawPrice) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "INSUR_CLS1_PRICE", CLS1Price) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "INSUR_CLS2_PRICE", CLS2Price) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "INSUR_CLS3_PRICE", CLS3Price) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "INSUR_CLS3_PRICE_PLUS", CLS3PricePlus) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REMARK", Remark) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "STATUS", Status) Then GoTo BEFORE_EXIT
   
   If iMode = Add Then
      If Not modUtil.CallService(gSaSc, "E1_InsInsurPrice", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
      If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
   Else: iMode = edit
      INSUR_PRICE_CODE_OLD = mCArray(grdData.row, COL.Insur_Price_Code)
      If Not SASDAddVar(gSaSc, pSASD, "INSUR_PRICE_CODE_OLD", INSUR_PRICE_CODE_OLD) Then GoTo BEFORE_EXIT
      If Not modUtil.CallService(gSaSc, "E1_UpdInsurPrice", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT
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
   Code = Trim$(mCArray.data(grdData.RowIndex(grdData.row), COL.Insur_Price_Code))

   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "INSUR_PRICE_CODE", Code) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "E1_DelInsurPrice", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT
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
   
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   
   Me.tag = SCREEN_ID
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   
   Call ClearField
   Call SetControl(False)
   
   Call InitForm_Style(Me, True, True)
   Call loadCboInsurGroup
   Call initGrid
   Call LoadData
   
   If grdData.ItemCount > 0 Then
      iMode = Ready
   Else
      iMode = Initial
   End If
   
   Call SetMode(Me, iMode)
    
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
   Set frmEMSS151 = Nothing
   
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

Private Sub grdData_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle

   If Not mCArray Is Nothing Then
      If mCArray.ItemCount > 0 Then
      
         If grdData.row = -1 Then
            grdData.row = 0
         End If
      
         txtInsurPriceCode.Text = mCArray(grdData.row, COL.Insur_Price_Code)
         txtInsurPriceName.Text = mCArray(grdData.row, COL.Insur_Price_Name)
         txtLawPrice.Text = mCArray(grdData.row, COL.Insur_Law_Price)
         txtCLS1Price.Text = mCArray(grdData.row, COL.Insur_CLS1_Price)
         txtCLS2Price.Text = mCArray(grdData.row, COL.Insur_CLS2_Price)
         txtCLS3Price.Text = mCArray(grdData.row, COL.Insur_CLS3_Price)
         txtCLS3PricePlus.Text = mCArray(grdData.row, COL.Insur_CLS3_Price_Plus)
         txtRemark.Text = mCArray(grdData.row, COL.Remark)
         
         If mCArray(grdData.row, COL.Status) = ACTIVE_NAME Then
            chkStatus.value = 1
         Else
            chkStatus.value = 0
         End If
         
         txtCreateUser.Text = mCArray(grdData.row, COL.Create_User)
         txtCreateDate.Text = mCArray(grdData.row, COL.Create_Date)
         txtUpdateUser.Text = mCArray(grdData.row, COL.Update_User)
         txtUpdateDate.Text = mCArray(grdData.row, COL.Update_Date)
         
         cboInsurGroup.Text = mCArray(grdData.row, COL.Insur_Grp_Name)
      End If
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_RowColChange")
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
   Code = mCArray(grdData.row, COL.Insur_Price_Code)
   
   If grdData.ItemCount = 0 Then
      iMode = Initial
      mLock.UnlockUI
   Else
      iMode = Ready
   End If
   
   Call SetMode(Me, iMode)
   Call ClearField
   Call SetControl(False)
   Call SetFocusGrid(Code)
   
   txtInsurPriceCode.enabled = True
   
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
   txtInsurPriceCode.SetFocus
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
'   txtInsurPriceCode.enabled = False
   txtInsurPriceCode.SetFocus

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
   
   Dim Code As String
   Code = Trim$(txtInsurPriceCode.Text)

   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not SaveData Then GoTo BEFORE_EXIT
   
   Call LoadData
   If grdData.ItemCount = 0 Then
      iMode = Initial
      mLock.UnlockUI
   Else
      iMode = Ready
   End If
   
   Call SetFocusGrid(Code)
   Call SetControl(False)
   Call SetMode(Me, iMode)
   
  txtInsurPriceCode.enabled = True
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
   sRow = grdData.row
   
   Dim sDetail As String
   sDetail = Replace(TITLE_NAME, "ข้อมูล", "")
   
   If MsgBox(GetMsg(Delete_Data_Confirm, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   If Not DeleteData Then GoTo BEFORE_EXIT
   
   Call LoadData
   If Not grdData.ItemCount > 0 Then
      Call ClearField
      iMode = Initial
      mLock.UnlockUI
   Else
      grdData.row = sRow
      Call grdData_RowColChange(grdData.row, 1)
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
