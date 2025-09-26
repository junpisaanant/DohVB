VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS215 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7095
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11760
   LinkTopic       =   "Form1"
   ScaleHeight     =   7095
   ScaleWidth      =   11760
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdDetailAccount 
      Caption         =   "รายละเอียดการลงบัญชี"
      Height          =   375
      Left            =   3540
      TabIndex        =   69
      Top             =   6690
      Width           =   2025
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "บันทึกเลขที่หนังสือ"
      Height          =   375
      Left            =   0
      TabIndex        =   0
      Top             =   6690
      Width           =   1605
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10380
      TabIndex        =   45
      Top             =   6690
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9000
      TabIndex        =   39
      Top             =   6690
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6765
      Left            =   0
      TabIndex        =   3
      Top             =   -90
      Width           =   11715
      Begin VB.Frame Frame5 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   2160
         Left            =   75
         TabIndex        =   19
         Top             =   120
         Width           =   11580
         Begin VB.ComboBox cboOrgTask 
            Height          =   315
            Left            =   8250
            Style           =   2  'Dropdown List
            TabIndex        =   68
            Top             =   1710
            Width           =   1980
         End
         Begin EMS.SmartTextBox txtRentYear 
            Height          =   315
            Left            =   10140
            TabIndex        =   66
            Top             =   1350
            Width           =   795
            _ExtentX        =   1402
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
            Left            =   8250
            Style           =   2  'Dropdown List
            TabIndex        =   64
            Top             =   1350
            Width           =   1485
         End
         Begin VB.ComboBox cboRenterType 
            Height          =   315
            Left            =   480
            Style           =   2  'Dropdown List
            TabIndex        =   62
            Top             =   1710
            Width           =   1815
         End
         Begin MSMask.MaskEdBox mskRentCode 
            Height          =   315
            Left            =   2310
            TabIndex        =   61
            Top             =   1350
            Width           =   735
            _ExtentX        =   1296
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtRenterName 
            Height          =   315
            Left            =   3450
            TabIndex        =   60
            TabStop         =   0   'False
            Top             =   1710
            Width           =   3480
            _ExtentX        =   6138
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
         Begin VB.CommandButton cmdRenter 
            Caption         =   "..."
            Height          =   315
            Left            =   3060
            TabIndex        =   59
            Top             =   1710
            Width           =   375
         End
         Begin EMS.SmartTextBox txtRenterCode 
            Height          =   315
            Left            =   2310
            TabIndex        =   58
            Top             =   1710
            Width           =   735
            _ExtentX        =   1296
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
            MaxLength       =   5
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
         Begin EMS.SmartTextBox txtRentOrgName 
            Height          =   315
            Left            =   3450
            TabIndex        =   56
            TabStop         =   0   'False
            Top             =   1350
            Width           =   3480
            _ExtentX        =   6138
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
         Begin VB.CommandButton cmdRentOrg 
            Caption         =   "..."
            Height          =   315
            Left            =   3060
            TabIndex        =   55
            Top             =   1350
            Width           =   375
         End
         Begin VB.CheckBox chkStage 
            BackColor       =   &H00FFFFFF&
            Caption         =   "เอกสารที่มีการดำเนินการต่อแล้ว"
            Height          =   315
            Left            =   4230
            TabIndex        =   53
            Top             =   990
            Width           =   2595
         End
         Begin VB.CommandButton cmdOrg 
            Caption         =   "..."
            Enabled         =   0   'False
            Height          =   315
            Left            =   3060
            TabIndex        =   46
            Top             =   270
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   3
            Left            =   9135
            Style           =   1  'Graphical
            TabIndex        =   44
            TabStop         =   0   'False
            Top             =   990
            Width           =   375
         End
         Begin EMS.SmartTextBox txtBudgetYear 
            Height          =   315
            Left            =   6240
            TabIndex        =   41
            Top             =   630
            Width           =   690
            _ExtentX        =   1217
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   0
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
         Begin VB.ComboBox cboDocStatus 
            Height          =   315
            Left            =   2310
            Style           =   2  'Dropdown List
            TabIndex        =   35
            Top             =   990
            Width           =   1545
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   0
            Left            =   9135
            Style           =   1  'Graphical
            TabIndex        =   27
            TabStop         =   0   'False
            Top             =   630
            Width           =   375
         End
         Begin EMS.SmartTextBox txtSrhDocNo 
            Height          =   315
            Left            =   8010
            TabIndex        =   26
            Top             =   270
            Width           =   2190
            _ExtentX        =   3863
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
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   345
            Left            =   10290
            TabIndex        =   22
            Top             =   210
            Width           =   1200
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   345
            Left            =   10290
            TabIndex        =   21
            Top             =   585
            Width           =   1200
         End
         Begin VB.ComboBox cboDocType 
            Height          =   315
            Left            =   2310
            Style           =   2  'Dropdown List
            TabIndex        =   20
            Top             =   630
            Width           =   2805
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   0
            Left            =   8010
            TabIndex        =   28
            Top             =   630
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            AllowPrompt     =   -1  'True
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   3
            Left            =   8010
            TabIndex        =   43
            Top             =   990
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            AllowPrompt     =   -1  'True
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskOrgCOde 
            Height          =   315
            Left            =   2310
            TabIndex        =   47
            Top             =   270
            Width           =   735
            _ExtentX        =   1296
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            Enabled         =   0   'False
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Left            =   3450
            TabIndex        =   48
            TabStop         =   0   'False
            Top             =   270
            Width           =   3480
            _ExtentX        =   6138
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
         Begin VB.Label Label9 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ประเภทงาน"
            Height          =   195
            Left            =   7140
            TabIndex        =   67
            Top             =   1770
            Width           =   1005
         End
         Begin VB.Label Label8 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ปี"
            Height          =   195
            Left            =   9840
            TabIndex        =   65
            Top             =   1410
            Width           =   225
         End
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ค่าเช่าของเดือน"
            Height          =   195
            Left            =   7020
            TabIndex        =   63
            Top             =   1410
            Width           =   1125
         End
         Begin VB.Label Label6 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้เช่า"
            Height          =   195
            Left            =   60
            TabIndex        =   57
            Top             =   1770
            Width           =   360
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ศูนย์ฯ ผู้ให้เช่า"
            Height          =   195
            Left            =   975
            TabIndex        =   54
            Top             =   1410
            Width           =   1275
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ถึง"
            Height          =   195
            Left            =   7770
            TabIndex        =   42
            Top             =   990
            Width           =   180
         End
         Begin VB.Label Label3 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ปีงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   5295
            TabIndex        =   40
            Top             =   630
            Width           =   900
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "สถานะการบันทึก"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1035
            TabIndex        =   34
            Top             =   1050
            Width           =   1215
         End
         Begin VB.Label lblStartDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่หนังสือ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   7155
            TabIndex        =   29
            Top             =   683
            Width           =   795
         End
         Begin VB.Label lbl_NO 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่หนังสือ"
            Height          =   195
            Left            =   7110
            TabIndex        =   25
            Top             =   330
            Width           =   840
         End
         Begin VB.Label lblDivision 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "หน่วยงานผู้จัดทำเอกสาร"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   555
            TabIndex        =   24
            Top             =   330
            Width           =   1695
         End
         Begin VB.Label lblDocType 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ประเภทเอกสาร"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1170
            TabIndex        =   23
            Top             =   690
            Width           =   1080
         End
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         Height          =   2850
         Left            =   75
         TabIndex        =   17
         Top             =   2235
         Width           =   11580
         Begin VB.CommandButton cmdDetail 
            Caption         =   "รายละเอียดเอกสาร"
            Height          =   375
            Left            =   9330
            TabIndex        =   33
            Top             =   2385
            Width           =   2055
         End
         Begin GridEX20.GridEX grdData 
            Height          =   2205
            Left            =   90
            TabIndex        =   18
            Top             =   165
            Width           =   11325
            _ExtentX        =   19976
            _ExtentY        =   3889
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
            FormatStyle(1)  =   "frmACCS215.frx":0000
            FormatStyle(2)  =   "frmACCS215.frx":015C
            FormatStyle(3)  =   "frmACCS215.frx":020C
            FormatStyle(4)  =   "frmACCS215.frx":02C0
            FormatStyle(5)  =   "frmACCS215.frx":0398
            FormatStyle(6)  =   "frmACCS215.frx":0450
            FormatStyle(7)  =   "frmACCS215.frx":0530
            ImageCount      =   0
            PrinterProperties=   "frmACCS215.frx":0550
         End
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H80000018&
         Caption         =   "รายละเอียดการบันทึก"
         Height          =   1155
         Left            =   75
         TabIndex        =   13
         Top             =   5115
         Width           =   11580
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   2
            Left            =   5520
            Style           =   1  'Graphical
            TabIndex        =   38
            TabStop         =   0   'False
            Top             =   660
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   1
            Left            =   2355
            Style           =   1  'Graphical
            TabIndex        =   30
            TabStop         =   0   'False
            Top             =   660
            Width           =   375
         End
         Begin EMS.SmartTextBox txtDocNo 
            Height          =   315
            Left            =   1215
            TabIndex        =   14
            Top             =   270
            Width           =   4275
            _ExtentX        =   7541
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   1
            Left            =   1215
            TabIndex        =   31
            Top             =   660
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            AllowPrompt     =   -1  'True
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   2
            Left            =   4395
            TabIndex        =   37
            Top             =   660
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            AllowPrompt     =   -1  'True
            PromptChar      =   "_"
         End
         Begin EMS.ComboSelect cboApprName 
            Height          =   315
            Left            =   7425
            TabIndex        =   49
            Top             =   270
            Width           =   3600
            _ExtentX        =   6350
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
         Begin EMS.SmartTextBox txtApprPos 
            Height          =   315
            Left            =   7425
            TabIndex        =   51
            Top             =   660
            Width           =   3600
            _ExtentX        =   6350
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
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H80000013&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่งผู้บันทึก"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   6255
            TabIndex        =   50
            Top             =   720
            Width           =   1140
         End
         Begin VB.Label lblDueDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "วันที่ครบกำหนดชำระ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   2895
            TabIndex        =   36
            Top             =   720
            Width           =   1470
         End
         Begin VB.Label lblDocDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "วันที่หนังสือ"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   400
               Underline       =   -1  'True
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   360
            TabIndex        =   32
            Top             =   720
            Width           =   795
         End
         Begin VB.Label lblCode 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "เลขที่หนังสือ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   315
            TabIndex        =   16
            Top             =   330
            Width           =   840
         End
         Begin VB.Label lblUser 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "ผู้บันทึก"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   6855
            TabIndex        =   15
            Top             =   330
            Width           =   540
         End
      End
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   435
         Left            =   120
         TabIndex        =   4
         Top             =   6225
         Width           =   11535
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9480
            TabIndex        =   5
            TabStop         =   0   'False
            Top             =   120
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   16777215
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
         Begin EMS.SmartTextBox txtUpdateUser 
            Height          =   315
            Left            =   6360
            TabIndex        =   6
            TabStop         =   0   'False
            Top             =   120
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   16777215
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
         Begin EMS.SmartTextBox txtCreateDate 
            Height          =   315
            Left            =   3480
            TabIndex        =   7
            TabStop         =   0   'False
            Top             =   120
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   16777215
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
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   600
            TabIndex        =   8
            TabStop         =   0   'False
            Top             =   120
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   16777215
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
         Begin VB.Label lblCreateUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   195
            Left            =   120
            TabIndex        =   12
            Top             =   120
            Width           =   435
         End
         Begin VB.Label lblCreateDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   195
            Left            =   2790
            TabIndex        =   11
            Top             =   120
            Width           =   645
         End
         Begin VB.Label lblUpdateDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   195
            Left            =   8550
            TabIndex        =   10
            Top             =   135
            Width           =   885
         End
         Begin VB.Label lblUpdateUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   195
            Left            =   5640
            TabIndex        =   9
            Top             =   120
            Width           =   675
         End
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   2
      Top             =   6690
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   0
      TabIndex        =   1
      Top             =   6690
      Width           =   1425
   End
   Begin VB.CommandButton cmdCancelRec 
      Caption         =   "ยกเลิกบันทึกเลขที่หนังสือ"
      Height          =   375
      Left            =   1500
      TabIndex        =   52
      Top             =   6690
      Width           =   1995
   End
End
Attribute VB_Name = "frmACCS215"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME As String = "frmACCS215"
Private Const SCREEN_ID As String = "ACCS215"
Private Const TITLE_NAME As String = "การบันทึกเลขที่หนังสือและวันที่หนังสือ"

Private mClsJournal As clsAccJournal
Private mCArray As CgrdArray
Private mCGridEX As CGridEX
Private mLock As ClsLockUI
Private mClsOrg As clsOrg
Private mClsRentOrg As clsOrg
Private Const C_SUM_RECORD_FLAG As String = "Y"
Private ACC_A2_INVOICE_PREIOD As Long
   
Private iMode As Enum_ScrMode
Private Enum DATE_INDEX
   SRH_FR = 0
   doc_date
   DUE_DATE
   SRH_TO
End Enum

Private Enum COL
   C_SELECT = 0
   seq
   DOC_TYPE
   REF_DOC_ID
   RENT_ORG_NAME
   REF_DOC_DATE
   REF_DOC_NO
   detail
   doc_no
   doc_date
   DOC_AMT
   RENT_ORG_ID
   SUM_RECORD_FLAG
   APPR_NAME
   APPR_POS
   DUE_DATE
   APPR_USER
   APPR_UPDATE_USER
   APPR_DATETIME
   APPR_UPDATE_DATETIME
   create_user
   update_user
   create_datetime
   update_datetime
   count
End Enum

Private Enum DOC_TYPE
   INV = 0
   DN_CN_1
   DN_CN_2
   DN_CN_3
   WITHDRAW
   PURSUE
End Enum
'=================================== Sub Program ================================

Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub InitCbo()
On Error GoTo ErrHandle
   
   cboDocType.Clear
   cboDocType.AddItem ("ใบแจ้งหนี้ค่าเช่า (EF15)")
   cboDocType.AddItem ("ใบเพิ่มหนี้ค่าเช่า (EF15/1)")
   cboDocType.AddItem ("ใบลดหนี้ค่าเช่า (EF15/2)")
   cboDocType.AddItem ("ใบขอแก้ไขรหัสค่าเช่า (EF15/3)")
   cboDocType.AddItem ("ใบแจ้งขอถอนคืนเงิน")
   cboDocType.AddItem ("ใบแจ้งเตือนการค้างชำระค่าเช่า")
   
   cboDocStatus.Clear
   cboDocStatus.AddItem ("รอการบันทึก")
   cboDocStatus.AddItem ("บันทึกแล้ว")
      
   cboOrgTask.Clear
   cboOrgTask.AddItem "ทั้งหมด"
   cboOrgTask.AddItem "งานบำรุง"
   cboOrgTask.AddItem "งานก่อสร้าง"
   cboOrgTask.listindex = 0
   
   cboMonth.Clear
   Call LoadComboMonth(cboMonth)
   Call cboMonth.AddItem("", 0)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitCbo")
   err.Raise gErrhandler.LastErrNo, "InitCbo", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray
Dim mFmtCondi As JSFmtCondition

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditCheckBox, "", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทเอกสาร", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสอ้างอิง", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์ฯ ผู้ให้เช่า/ผู้บันทึก", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่เอกสาร", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เอกสาร", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายละเอียด", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่หนังสือ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่หนังสือ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่แจ้งหนี้", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์ฯ ผู้ให้เช่า", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "SUM_RECORD_FLAG", 0, jgexAlignLeft, , , False)
     
   m_TotalWidth = 30
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   
   Call mCArray.Init(COL.count)
   
   
   Call mCGridEX.InitObject(grdData, mCArray, , False)

   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True
   
   Set mFmtCondi = grdData.FmtConditions.Add(COL.SUM_RECORD_FLAG + 1, jgexEqual, C_SUM_RECORD_FLAG)
   With mFmtCondi.FormatStyle
      .FontBold = True
      .BackColor = &HC0E0FF
      .TextAlignment = jgexAlignRight
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub


Private Sub cboApprName_Change()
On Error GoTo ErrHandle
   txtApprPos.Text = cboApprName.Text2
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboApprName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboApprName_Click()
On Error GoTo ErrHandle
   txtApprPos.Text = cboApprName.Text2
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboApprName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub OnDocStatusChange()
On Error GoTo ErrHandle
      
   Dim bVal As Boolean
   Call mLock.LockFilling
   If cboDocStatus.listindex = 0 Then
      bVal = False
      mskDate(DATE_INDEX.SRH_FR).Text = gConstMskDate
      mskDate(DATE_INDEX.SRH_TO).Text = gConstMskDate
      txtSrhDocNo.Text = ""
      chkStage.value = Unchecked
   Else
      bVal = iMode <> Add And iMode <> edit
   End If
   
   mskDate(DATE_INDEX.SRH_FR).Enabled = bVal
   cmdDate(DATE_INDEX.SRH_FR).Enabled = bVal
   mskDate(DATE_INDEX.SRH_TO).Enabled = bVal
   cmdDate(DATE_INDEX.SRH_TO).Enabled = bVal
   chkStage.Enabled = bVal
   txtSrhDocNo.Locked = Not bVal
   
BEFORE_EXIT:
   Call mLock.UnLockFilling
   Exit Sub
ErrHandle:
   Call mLock.UnLockFilling
   Call gErrhandler.LogError(MODULE_NAME, "OnDocStatusChange")
   err.Raise gErrhandler.LastErrNo, "OnDocStatusChange", gErrhandler.LastErrMsg
End Sub

Private Sub InitComboRenterType()
On Error GoTo ErrHandle

   cboRenterType.Clear
   cboRenterType.AddItem RENTER_TYPE_DESC_A
   cboRenterType.AddItem RENTER_TYPE_DESC_B
   cboRenterType.AddItem RENTER_TYPE_DESC_C
   cboRenterType.AddItem RENTER_TYPE_DESC_D
   cboRenterType.AddItem "ทั้งหมด"
   cboRenterType.listindex = 4

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitComboRenterType")
   err.Raise gErrhandler.LastErrNo, "InitComboRenterType", gErrhandler.LastErrMsg
End Sub

Private Sub OnDocTypeChange()
On Error GoTo ErrHandle

   'txtRenterName.Enabled = False
   'txtRentOrgName.Enabled = False
      
   Dim bVal As Boolean
   Call mLock.LockFilling
   If cboDocType.listindex = 4 Then
      bVal = False
      
      '#### RENT ####
      mskRentCode.Mask = gConstOrg
      mskRentCode.Enabled = bVal
      mskRentCode.Text = gConstOrgFormat
      
      cmdRentOrg.Enabled = bVal
      txtRentOrgName.Text = ""
      
      '#### RENTER ####
      txtRenterCode.Enabled = bVal
      txtRenterCode.Text = ""
      txtRenterCode.tag = ""
      
      cmdRenter.Enabled = bVal
      txtRenterName.Text = ""
      
      cboRenterType.Enabled = bVal
      
      cboMonth.Enabled = bVal
      txtRentYear.Enabled = bVal
      cboOrgTask.Enabled = bVal

   ElseIf cboDocType.listindex <> 4 And (iMode <> Add And iMode <> edit) Then
      bVal = True
      
      '#### RENT ####
      mskRentCode.Enabled = bVal
      cmdRentOrg.Enabled = bVal
      cmdRenter.Enabled = bVal
      
      '#### RENTER ####
      txtRenterCode.Enabled = bVal
      txtRenterCode.Text = ""
      txtRenterCode.tag = ""
      
      cmdRenter.Enabled = bVal
      txtRenterName.Text = ""
      
      cboRenterType.Enabled = bVal
      
      cboMonth.Enabled = bVal
      txtRentYear.Enabled = bVal
      cboOrgTask.Enabled = bVal
      
   Else
      bVal = iMode <> Add And iMode <> edit
   End If
   
   mskRentCode.Enabled = bVal
   cmdRentOrg.Enabled = bVal
   cmdRenter.Enabled = bVal

   cboMonth.Enabled = bVal
   txtRentYear.Enabled = bVal
   cboOrgTask.Enabled = bVal

BEFORE_EXIT:
   Call mLock.UnLockFilling
   Exit Sub
ErrHandle:
   Call mLock.UnLockFilling
   Call gErrhandler.LogError(MODULE_NAME, "OnDocTypeChange")
   err.Raise gErrhandler.LastErrNo, "OnDocTypeChange", gErrhandler.LastErrMsg
End Sub

Private Sub cboDocStatus_Click()
On Error GoTo ErrHandle
   Call OnDocStatusChange
   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboDocStatus_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboDocType_Click()
On Error GoTo ErrHandle

   Call OnDocTypeChange
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboDocType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboMonth_Click()
On Error GoTo ErrHandle

   Call OnDocTypeChange
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboMonth_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboOrgTask_Click()
On Error GoTo ErrHandle

   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboOrgTask_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboRenterType_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearGrid
   
   txtRenterName.Text = ""
   txtRenterCode.Text = ""
   txtRenterCode.tag = ""
   
   If cboRenterType.Text = "ทั้งหมด" Then
      txtRenterCode.Locked = True
      cmdRenter.Enabled = False
   Else
      txtRenterCode.Locked = False
      cmdRenter.Enabled = True
   End If
   
BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboRenterType_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboRenterType_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearGrid
   
   txtRenterName.Text = ""
   txtRenterCode.Text = ""
   txtRenterCode.tag = ""
   
   If cboRenterType.Text = "ทั้งหมด" Then
      txtRenterCode.Locked = True
      cmdRenter.Enabled = False
   Else
      txtRenterCode.Locked = False
      cmdRenter.Enabled = True
   End If
   
BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboRenterType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkStage_Click()
On Error GoTo ErrHandle
   If mLock.IsFilling Then GoTo BEFORE_EXIT
   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkStage_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   Dim count As Long
   Dim i As Long

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   count = 0
   For i = 0 To mCArray.ItemCount - 1
      If val(mCArray(i + 1, COL.C_SELECT)) <> 0 Then
         count = count + 1
      End If
   Next i

   If count = 0 Then
         Call GetResMsg(0, "กรุณาเลือกรายการเอกสาร อย่างน้อย 1 รายการ", , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If grdData.Enabled Then grdData.SetFocus
         grdData.COL = 1
         GoTo BEFORE_EXIT
   End If
   
   Call SetButton(Add)
   mLock.UnlockUI
   txtDocNo.SetFocus
   
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_Click")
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

   Call clearDetail
   Call SetButton(Ready)
   Call FocusGrid
   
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

Private Sub cmdCancelRec_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If MsgBox(GetMsg(Confirmation, "ยกเลิกบันทึกเลขที่หนังสือ"), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) <> vbYes Then
      GoTo BEFORE_EXIT
   End If
   
   If Not A2_CancelRecDocNo Then GoTo BEFORE_EXIT
      
   Call GetData(False)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelRec_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClear_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearField
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDetailAccount_Click()
On Error GoTo ErrHandle
Dim frm As frmACCL06
Dim frm2 As frmJournalTracking
   If Not mLock.LockUI Then
      Exit Sub
   End If

Set frm = New frmACCL06
   Load frm
   frm.Show vbModal
   
  If Not frm.SelectCancel Then
      Set frm2 = New frmJournalTracking
         frm2.P_ORG_ID = gUser.ORG_ID
         frm2.P_ORG_CENTER = gUser.ORG_CENTER
         If cboDocStatus.listindex = 1 Then
           If cboDocType.listindex = 0 Then
              frm2.P_DOC_TYPE = "A200"
           ElseIf cboDocType.listindex = 1 Then
              frm2.P_DOC_TYPE = "A201"
           ElseIf cboDocType.listindex = 2 Then
              frm2.P_DOC_TYPE = "A202"
           End If
         End If
                 
         frm2.P_DOC_ID = mCArray(grdData.Row, COL.REF_DOC_ID)
         frm2.P_SERVICE_OPTION = frm.ServiceOption
         frm2.P_APP_CODE = "A2"
         Load frm2
         Call Openform_Child(frm2, frmMain.hwnd, True)
   End If
 
BEFORE_EXIT:
   Unload frm
   Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDetailAccount_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub cmdEdit_Click()
On Error GoTo ErrHandle
   Dim count As Long
   Dim i As Long
   
   If Not mLock.LockUI Then
      Exit Sub
   End If

   count = 0
   For i = 0 To mCArray.ItemCount - 1
      If val(mCArray(i + 1, COL.C_SELECT)) <> 0 Then
         count = count + 1
      End If
   Next i

   If count = 0 Then
         Call GetResMsg(0, "กรุณาเลือกรายการเอกสาร อย่างน้อย 1 รายการ", , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If grdData.Enabled Then grdData.SetFocus
         grdData.COL = 1
         GoTo BEFORE_EXIT
   End If
   
   Call SetButton(edit)
   mLock.UnlockUI
   txtDocNo.SetFocus
   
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

Private Sub cmdOrg_Click()
On Error GoTo ErrHandle
   
   Call OnCmdOrgClick(mskOrgCOde, txtOrgName, mClsOrg)
   cmdOrg.tag = mClsOrg.ORG_CENTER
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrg_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function getCheckedRowID() As String()
On Error GoTo ErrHandle
Dim strIds(10) As String
Dim chuck As Integer
   
   

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "getCheckedRowID")
   err.Raise gErrhandler.LastErrNo, "getCheckedRowID", gErrhandler.LastErrMsg
End Function

Private Function AddVar(ByRef pSASD As Long) As Boolean
On Error GoTo ErrHandle
Dim sREF_DOC_ID As String
Dim sJrDocId As String
Dim count As Integer
Dim i As Long

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If ChkEFType Then
      If Not ShowLookUpJournal Then GoTo BEFORE_EXIT
      If Not mClsJournal.AddVar_InsAcc(pSASD) Then GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CENTER", cmdOrg.tag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", txtBudgetYear.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_TYPE", cboDocType.listindex + 1) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", Trim$(txtDocNo.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_DATE", DateDMY2YMD(mskDate(DATE_INDEX.doc_date))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DUE_DATE", DateDMY2YMD(mskDate(DATE_INDEX.DUE_DATE))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "APPR_NAME", Trim$(cboApprName.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "APPR_POS", Trim$(txtApprPos.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "APPR_USER", gUserName) Then GoTo BEFORE_EXIT
   
   count = 0
   For i = 0 To mCArray.ItemCount - 1
      If val(mCArray(i + 1, COL.C_SELECT)) <> 0 Then
         sREF_DOC_ID = mCArray(i + 1, COL.REF_DOC_ID)
         If Not SASDAddVar_Array(gSaSc, pSASD, "REF_DOC_ID", sREF_DOC_ID, count) Then GoTo BEFORE_EXIT
         count = count + 1
      End If
   Next i
   
   If Not SASDAddVar(gSaSc, pSASD, "REC_COUNT", count) Then GoTo BEFORE_EXIT
      
   If count = 0 Then
         Call GetResMsg(0, "กรุณาเลือกรายการเอกสาร อย่างน้อย 1 รายการ", , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If grdData.Enabled Then grdData.SetFocus
         grdData.COL = 1
         GoTo BEFORE_EXIT
   End If
   
   AddVar = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVar")
   err.Raise gErrhandler.LastErrNo, "AddVar", gErrhandler.LastErrMsg
End Function

Private Function A2_InsRecDocNo() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   
   pSASD = gSaSc.SASDAlloc
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A2_InsRecDocNo", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   A2_InsRecDocNo = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_InsRecDocNo")
   err.Raise gErrhandler.LastErrNo, "A2_InsRecDocNo", gErrhandler.LastErrMsg
End Function

Private Function A2_UpdRecDocNo() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   
   pSASD = gSaSc.SASDAlloc
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A2_UpdRecDocNo", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   A2_UpdRecDocNo = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_UpdRecDocNo")
   err.Raise gErrhandler.LastErrNo, "A2_UpdRecDocNo", gErrhandler.LastErrMsg
End Function

Private Function A2_CancelRecDocNo() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim count As Long
   Dim sData As String
   Dim i As Long
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CENTER", cmdOrg.tag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", txtBudgetYear.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_TYPE", cboDocType.listindex + 1) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_DATE", DateDMY2YMD(mskDate(DATE_INDEX.doc_date))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUserName) Then GoTo BEFORE_EXIT
   
   count = 0
   For i = 0 To mCArray.ItemCount - 1
      If val(mCArray(i + 1, COL.C_SELECT)) <> 0 Then
         sData = mCArray(i + 1, COL.REF_DOC_ID)
         If Not SASDAddVar_Array(gSaSc, pSASD, "REF_DOC_ID", sData, count) Then GoTo BEFORE_EXIT
         sData = mCArray(i + 1, COL.REF_DOC_NO)
         If Not SASDAddVar_Array(gSaSc, pSASD, "REF_DOC_NO", sData, count) Then GoTo BEFORE_EXIT
         count = count + 1
      End If
   Next i

   If Not SASDAddVar(gSaSc, pSASD, "REC_COUNT", count) Then GoTo BEFORE_EXIT

   If count = 0 Then
         Call GetResMsg(0, "กรุณาเลือกรายการเอกสาร อย่างน้อย 1 รายการ", , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If grdData.Enabled Then grdData.SetFocus
         grdData.COL = 1
         GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSaSc, "A2_CancelRecDocNo", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   A2_CancelRecDocNo = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_CancelRecDocNo")
   err.Raise gErrhandler.LastErrNo, "A2_InsRecDocNo", gErrhandler.LastErrMsg
End Function

Private Function A2_LstRecDocNo(Optional bShowMsg As Boolean = True) As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim sData As String
   Dim i As Long
   Dim pCode As String
   Dim cls As clsPipeData
   Dim pData() As String
   Dim sDocStatus As String
   Dim sDocStage As String
   Dim sMonth As String
   Dim sORG_TASK As String
   Dim totalAmt As Double
   Dim tmp As String
      
   pSASD = gSaSc.SASDAlloc
   
   Select Case cboDocStatus.listindex
      Case 0: sDocStatus = "M"
      Case 1: sDocStatus = "A"
   End Select
   
   Select Case cboOrgTask.listindex
      Case 0: sORG_TASK = ""
      Case 1: sORG_TASK = "B"   ' งานบำรุง
      Case 2: sORG_TASK = "K"   ' งานก่อสร้าง
      Case Else: sORG_TASK = ""
   End Select
   
   If chkStage.value = Checked Then
      sDocStage = "Y"
   Else
      sDocStage = "N"
   End If
   
   If cboMonth.Text <> "" Then
      Call GetIndexOfCboMonth(cboMonth, sMonth)
      sMonth = Format$(val(sMonth), "00")
   End If
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CENTER", cmdOrg.tag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mskOrgCOde.tag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", txtBudgetYear.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_TYPE", cboDocType.listindex + 1) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_STATUS", sDocStatus) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", Trim(txtSrhDocNo.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_DATE_FR", DateDMY2YMD(mskDate(DATE_INDEX.SRH_FR))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_DATE_TO", DateDMY2YMD(mskDate(DATE_INDEX.SRH_TO))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_STAGE", sDocStage) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENT_MONTH", sMonth) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENT_YEAR", Trim(txtRentYear.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_TASK", sORG_TASK) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "RENT_ORG_ID", mskRentCode.tag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENTER_ID", txtRenterCode.tag) Then GoTo BEFORE_EXIT
   
   mCArray.Clear
   If Not CallService(gSaSc, "A2_LstRecDocNo", pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode, , , bShowMsg) Then GoTo BEFORE_EXIT
   
   ACC_A2_INVOICE_PREIOD = val(gSaSc.SASDGetValue(rcode, "COMMON_VALUE"))
   RowCount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))
   Set cls = New clsPipeData
   Call cls.Init(gSaSc, ColumnPipe, RowCount, COL.count, rcode)
   Call cls.SetValue(COL.DOC_TYPE, "DOC_TYPE")
   Call cls.SetValue(COL.REF_DOC_ID, "REF_DOC_ID")
   Call cls.SetValue(COL.RENT_ORG_NAME, "RENT_ORG_NAME")
   Call cls.SetValue(COL.REF_DOC_DATE, "REF_DOC_DATE")
   Call cls.SetValue(COL.REF_DOC_NO, "REF_DOC_NO")
   Call cls.SetValue(COL.detail, "DETAIL")
   Call cls.SetValue(COL.doc_no, "DOC_NO")
   Call cls.SetValue(COL.doc_date, "DOC_DATE")
   Call cls.SetValue(COL.DOC_AMT, "DOC_AMT")
   Call cls.SetValue(COL.APPR_NAME, "APPR_NAME")
   Call cls.SetValue(COL.APPR_POS, "APPR_POS")
   Call cls.SetValue(COL.DUE_DATE, "DUE_DATE")
   Call cls.SetValue(COL.APPR_USER, "APPR_USER")
   Call cls.SetValue(COL.APPR_DATETIME, "APPR_DATETIME")
   Call cls.SetValue(COL.APPR_UPDATE_USER, "APPR_UPDATE_USER")
   Call cls.SetValue(COL.APPR_UPDATE_DATETIME, "APPR_UPDATE_DATETIME")
   Call cls.SetValue(COL.create_user, "CREATE_USER")
   Call cls.SetValue(COL.create_datetime, "CREATE_DATETIME")
   Call cls.SetValue(COL.update_user, "UPDATE_USER")
   Call cls.SetValue(COL.update_datetime, "UPDATE_DATETIME")
   Call cls.SetValue(COL.RENT_ORG_ID, "RENT_ORG_ID")
   
   totalAmt = 0
   
   For i = 0 To RowCount - 1
      ReDim pData(0 To COL.count) As String
      pData(COL.DOC_TYPE) = cls.GetValue(COL.DOC_TYPE)
      pData(COL.REF_DOC_ID) = cls.GetValue(COL.REF_DOC_ID)
      pData(COL.RENT_ORG_NAME) = cls.GetValue(COL.RENT_ORG_NAME)
      pData(COL.REF_DOC_DATE) = ThaiDate(cls.GetValue(COL.REF_DOC_DATE))
      pData(COL.REF_DOC_NO) = cls.GetValue(COL.REF_DOC_NO)
      pData(COL.detail) = cls.GetValue(COL.detail)
      pData(COL.doc_no) = cls.GetValue(COL.doc_no)
      pData(COL.doc_date) = ThaiDate(cls.GetValue(COL.doc_date))
      
      tmp = cls.GetValue(COL.DOC_AMT)
       
      pData(COL.DOC_AMT) = Format_Money(tmp)
      pData(COL.APPR_NAME) = cls.GetValue(COL.APPR_NAME)
      pData(COL.APPR_POS) = cls.GetValue(COL.APPR_POS)
      pData(COL.DUE_DATE) = ThaiDate(cls.GetValue(COL.DUE_DATE))
      pData(COL.APPR_USER) = cls.GetValue(COL.APPR_USER)
      pData(COL.APPR_DATETIME) = ThaiDate(cls.GetValue(COL.APPR_DATETIME))
      pData(COL.APPR_UPDATE_USER) = cls.GetValue(COL.APPR_UPDATE_USER)
      pData(COL.APPR_UPDATE_DATETIME) = ThaiDate(cls.GetValue(COL.APPR_UPDATE_DATETIME))
      pData(COL.create_user) = cls.GetValue(COL.create_user)
      pData(COL.create_datetime) = ThaiDate(cls.GetValue(COL.create_datetime))
      pData(COL.update_user) = cls.GetValue(COL.update_user)
      pData(COL.update_datetime) = ThaiDate(cls.GetValue(COL.update_datetime))
      pData(COL.RENT_ORG_ID) = cls.GetValue(COL.RENT_ORG_ID)
      pData(COL.seq) = i + 1
      mCArray.Add pData
      
       totalAmt = totalAmt + val(tmp)
   Next i
   
      ReDim pData(0 To COL.count) As String
      pData(COL.DOC_TYPE) = ""
      pData(COL.REF_DOC_ID) = ""
      pData(COL.RENT_ORG_NAME) = ""
      pData(COL.REF_DOC_DATE) = ""
      pData(COL.REF_DOC_NO) = ""
      pData(COL.detail) = ""
      pData(COL.doc_no) = ""
      pData(COL.doc_date) = "รวมทั้งสิ้น"
       
      pData(COL.DOC_AMT) = Format_Money(str(totalAmt))
      pData(COL.APPR_NAME) = ""
      pData(COL.APPR_POS) = ""
      pData(COL.DUE_DATE) = ""
      pData(COL.APPR_USER) = ""
      pData(COL.APPR_DATETIME) = ""
      pData(COL.APPR_UPDATE_USER) = ""
      pData(COL.APPR_UPDATE_DATETIME) = ""
      pData(COL.create_user) = ""
      pData(COL.create_datetime) = ""
      pData(COL.update_user) = ""
      pData(COL.update_datetime) = ""
      pData(COL.RENT_ORG_ID) = ""
      pData(COL.SUM_RECORD_FLAG) = "Y"
      pData(COL.seq) = ""
      mCArray.Add pData
   
   A2_LstRecDocNo = True
BEFORE_EXIT:
   mCGridEX.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_LstRecDocNo")
   err.Raise gErrhandler.LastErrNo, "A2_LstRecDocNo", gErrhandler.LastErrMsg
End Function


Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
ValidateData = False
Dim Date1 As Date
Dim Date2 As Date
Dim enumDate As Enum_ErrorType
Dim cls As clsValidateCboOfficer
   
   If Not AccValidate_Lengh(txtDocNo.Text, "เลขที่หนังสือ", 1, 40, True) Then
      mLock.UnlockUI
      If txtDocNo.Enabled Then txtDocNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(DATE_INDEX.doc_date).Text, True, , "วันที่หนังสือ") Then
      mLock.UnlockUI
      mskDate(DATE_INDEX.doc_date).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date_FromTo(mCArray(grdData.Row, COL.REF_DOC_DATE), mskDate(DATE_INDEX.doc_date), "วันที่เอกสาร", "วันที่หนังสือ", True, cmdDate(DATE_INDEX.DUE_DATE).Visible, , enumDate) Then
      mLock.UnlockUI
      If enumDate = ERR_TYPE_FROM Then
         mskDate(DATE_INDEX.doc_date).SetFocus
      Else
         mskDate(DATE_INDEX.DUE_DATE).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   
   If Not AccValidate_Date_FromTo(mskDate(DATE_INDEX.doc_date), mskDate(DATE_INDEX.DUE_DATE), "วันที่หนังสือ", "วันที่ครบกำหนดชำระ", True, cmdDate(DATE_INDEX.DUE_DATE).Visible, , enumDate) Then
      mLock.UnlockUI
      If enumDate = ERR_TYPE_FROM Then
         mskDate(DATE_INDEX.doc_date).SetFocus
      Else
         mskDate(DATE_INDEX.DUE_DATE).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   
 '  if DateCompare(
   '##### Compare DD/MM/YYYY <=> DD/MM/YYYY   เช่น  02/01/2547 <=> 02/01/2547
   'return 0    sDateFrom = sDateTo
   'return < 0  sDateFrom > sDateTo
   'return > 0  sDateFrom < sDateTo
   
   If Not AccValidate_Lengh(cboApprName.Text, "ผู้บันทึก", 1, 100, True) Then
      mLock.UnlockUI
      If cboApprName.Enabled Then cboApprName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtApprPos.Text, "ตำแหน่งผู้บันทึก", 1, 100, True) Then
      mLock.UnlockUI
      If txtApprPos.Enabled Then txtApprPos.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   Set cls = New clsValidateCboOfficer
   Call cls.AddCombo(cboApprName)
   
   If Not cls.Validate Then GoTo BEFORE_EXIT
   
   
ValidateData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validatedata")
   err.Raise gErrhandler.LastErrNo, "Validatedata", gErrhandler.LastErrMsg
End Function

Private Function ValidatedataSearch() As Boolean
On Error GoTo ErrHandle
ValidatedataSearch = False

   Dim cls As clsOrg
   Dim clsRent As clsOrg
   Dim enumDate As Enum_ErrorType
   Dim sMonth As String
   Set cls = New clsOrg
   
   If Not AccValidate_Org_Ex(mskOrgCOde, txtOrgName, "หน่วยงานผู้จัดทำเอกสาร", True, cls) Then
      mLock.UnlockUI
      If mskOrgCOde.Enabled Then mskOrgCOde.SetFocus
      GoTo BEFORE_EXIT
   ElseIf cls.ORG_ID <> "" Then
      Set mClsOrg = cls
      cmdOrg.tag = cls.ORG_CENTER
   End If
   
   Set clsRent = New clsOrg
   If Not AccValidate_Org_Ex(mskRentCode, txtRentOrgName, "ศูนย์ฯ ผู้ให้เช่า", False, clsRent) Then
      mLock.UnlockUI
      If mskRentCode.Enabled Then mskRentCode.SetFocus
      GoTo BEFORE_EXIT
   ElseIf clsRent.ORG_ID <> "" Then
      Set mClsRentOrg = clsRent
      cmdRentOrg.tag = clsRent.ORG_CENTER
   End If
      
   If cboDocType.listindex < 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ประเภทเอกสาร"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboDocType.Enabled Then cboDocType.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtBudgetYear.Text, "ปีงบประมาณ", 4, 4, True) Then
      mLock.UnlockUI
      If txtBudgetYear.Enabled Then txtBudgetYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   
      If Not AccValidate_Lengh(txtRentYear.Text, "ค่าเช่าของปี", 4, 4, False) Then
      mLock.UnlockUI
      If txtRentYear.Enabled Then txtRentYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date_FromTo(mskDate(DATE_INDEX.SRH_FR).Text, mskDate(DATE_INDEX.SRH_TO).Text, "วันที่หนังสือ", "ถึงวันที่", , , , enumDate) Then
      mLock.UnlockUI
      If enumDate = ERR_TYPE_FROM Then
         mskDate(DATE_INDEX.SRH_FR).SetFocus
      Else
         mskDate(DATE_INDEX.SRH_TO).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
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
   
ValidatedataSearch = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidatedataSearch")
   err.Raise gErrhandler.LastErrNo, "ValidatedataSearch", gErrhandler.LastErrMsg
End Function

Private Function ShowLookUpJournal() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim i As Long
   Dim count As Integer
   Dim sRefDocId As String
   
   If Not ChkEFType Then
      ShowLookUpJournal = True
      GoTo BEFORE_EXIT
   End If
   
   Set mClsJournal = New clsAccJournal
   mClsJournal.Initialize (A2_LstDefaultJR)
   
   Call mClsJournal.AddHeader(txtBudgetYear.Text, gUser.ORG_ID, _
                           DateDMY2YMD(mskDate(1).Text), txtDocNo.Text, _
                           mCArray(grdData.Row, COL.DOC_TYPE), "")
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_TYPE", cboDocType.listindex + 1) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", txtDocNo.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_DATE", DateDMY2YMD(mskDate(1).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", txtBudgetYear.Text) Then GoTo BEFORE_EXIT
   
   count = 0
   For i = 0 To mCArray.ItemCount - 1
      If val(mCArray(i + 1, COL.C_SELECT)) <> 0 Then
         sRefDocId = mCArray(i + 1, COL.REF_DOC_ID)
         If Not SASDAddVar_Array(gSaSc, pSASD, "REF_DOC_ID", sRefDocId, count) Then GoTo BEFORE_EXIT
         count = count + 1
      End If
   Next i
   
   If Not SASDAddVar(gSaSc, pSASD, "REF_DOC_CNT", count) Then GoTo BEFORE_EXIT
   
   If count = 0 Then
         Call GetResMsg(0, "กรุณาเลือกรายการเอกสาร อย่างน้อย 1 รายการ", , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If grdData.Enabled Then grdData.SetFocus
         grdData.COL = 1
         GoTo BEFORE_EXIT
   End If
   
   If Not mClsJournal.AddVar_A2_LstReceiptJR(pSASD) Then GoTo BEFORE_EXIT

   If Not mClsJournal.ShowLookUpAccJR Then GoTo BEFORE_EXIT
   
   
'   Set mClsJournal = New clsAccJournal
'   Call mClsJournal.Initialize(A2_LstDefaultJR)
'
'   Call mClsJournal.AddHeader(txtBudgetYear.Text, gUser.ORG_ID, _
'                              DateDMY2YMD(mskDate(1).Text), txtDocNo.Text, _
'                              mCArray(grdData.row, COL.DOC_TYPE), mCArray(grdData.row, COL.REF_DOC_ID))
'
'   If Not mClsJournal.ShowLookUpAccJR Then GoTo BEFORE_EXIT
   
   ShowLookUpJournal = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowLookUpJournal")
   err.Raise gErrhandler.LastErrNo, "ShowLookUpJournal", gErrhandler.LastErrMsg
End Function

Private Function ChkEFType() As Boolean
On Error GoTo ErrHandle
   
   If cboDocType.listindex <= 2 Then ChkEFType = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChkEFType")
   err.Raise gErrhandler.LastErrNo, "ChkEFType", gErrhandler.LastErrMsg
End Function

Private Sub cmdRenter_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim cls As clsRenter
   Set cls = New clsRenter

   If Not OnCmdRenterClick(txtRenterCode, txtRenterName, cboRenterType, cls) Then
      GoTo BEFORE_EXIT
   End If
   
   txtRenterCode.tag = cls.gRenterID

BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdRenter_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdRentOrg_Click()
On Error GoTo ErrHandle
   
   Call OnCmdOrgClick(mskRentCode, txtRentOrgName, mClsRentOrg)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdRentOrg_Click")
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
   
   If Not ValidateData Then GoTo BEFORE_EXIT
'   If Not ShowLookUpJournal Then GoTo BEFORE_EXIT
   
   If iMode = Add Then
      If Not A2_InsRecDocNo Then GoTo BEFORE_EXIT
   Else
      If Not A2_UpdRecDocNo Then GoTo BEFORE_EXIT
   End If
   Call GetData(False)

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
Private Sub clearDetail()
On Error GoTo ErrHandle
   
   txtDocNo.Text = ""
   cboApprName.Text = ""
   txtApprPos.Text = ""
   Call ClearControlData(mskDate(DATE_INDEX.doc_date))
   Call ClearControlData(mskDate(DATE_INDEX.DUE_DATE))
   
   Dim i As Integer
   For i = 1 To mCArray.ItemCount
      mCArray(i, COL.C_SELECT) = ""
   Next i
   
   mCGridEX.Rebind
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearDetail")
   err.Raise gErrhandler.LastErrNo, "ClearDetail", gErrhandler.LastErrMsg
End Sub

Private Sub GetData(Optional bShowMsg As Boolean = True)
On Error GoTo ErrHandle

   Dim Row As Long
   Row = grdData.Row
   
   If Not A2_LstRecDocNo(bShowMsg) Then
      Call SetButton(Initial)
   Else
      Call SetButton(Ready)
'      If grdData.row < 1 Then row = 1
'      grdData.row = row
      If grdData.RowCount > 0 Then
         Row = 1
         grdData.Row = Row
      End If
      Call FocusGrid
   End If
         
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Sub

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not ValidatedataSearch Then GoTo BEFORE_EXIT
   Call GetData
   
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

'==================================== Event ====================================

Private Sub Form_Load()
On Error GoTo ErrHandle
Set mLock = New ClsLockUI
Call mLock.Init(Me)
If Not mLock.LockUI Then Exit Sub

   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   Me.tag = SCREEN_ID
   cmdAdd.tag = "ADD"
   cmdSearch.tag = "SEARCH"
   cmdEdit.tag = "EDIT"
   cmdCancelRec.tag = "CANCEL"
   
   Call InitForm_Style(Me, True, True)
   Call InitComboRenterType
   Call initGrid
   Call SET_UI
   
   SendKeys "{Tab}"
   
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

Private Sub cmdDetail_Click()
    On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim frm206 As frmACCS206
   Dim frm208 As frmACCS208
   Dim frm211 As frmACCS211
   Dim frm216 As frmACCS216
   Select Case cboDocType.listindex
      Case 0
         Set frm206 = New frmACCS206
         frm206.pINV_DOC_NO = mCArray(grdData.Row, COL.REF_DOC_NO)
         frm206.pDOC_DATE_FR = DateDMY2YMD(mCArray(grdData.Row, COL.REF_DOC_DATE))
         frm206.pDOC_DATE_TO = DateDMY2YMD(mCArray(grdData.Row, COL.REF_DOC_DATE))
         frm206.pRENT_ORG_ID = mCArray(grdData.Row, COL.RENT_ORG_ID)
         frm206.pFrom215 = True
         Load frm206
         Call Openform_Child(frm206, frmMain.hwnd, True)
      Case 1, 2, 3
         
         Set frm208 = New frmACCS208
         frm208.pDCC_DOC_NO = mCArray(grdData.Row, COL.REF_DOC_NO)
         frm208.pDOC_DATE_FR = DateDMY2YMD(mCArray(grdData.Row, COL.REF_DOC_DATE))
         frm208.pDOC_DATE_TO = DateDMY2YMD(mCArray(grdData.Row, COL.REF_DOC_DATE))
         frm208.pRENT_ORG_ID = mCArray(grdData.Row, COL.RENT_ORG_ID)
         frm208.pFrom215 = True
         Load frm208
         Call Openform_Child(frm208, frmMain.hwnd, True)
         
      Case 4
         Set frm216 = New frmACCS216
         frm216.pFrom215 = True
         frm216.pWD_DOC_NO = mCArray(grdData.Row, COL.REF_DOC_NO)
         Call Openform_Child(frm216, frmMain.hwnd, True)
      Case 5
         Set frm211 = New frmACCS211
         frm211.pFromS215 = True
         frm211.pInvNo = mCArray(grdData.Row, COL.REF_DOC_NO)
         Call Openform_Child(frm211, frmMain.hwnd, True)
      
      
   End Select
   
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

'==================================== Button ====================================

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDate(Index))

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

Private Sub SET_UI()
On Error GoTo ErrHandle
   Dim i As Integer
   
   For i = 0 To cmdDate.count - 1
      cmdDate(i).Picture = LoadResPicture("CALENDAR", 0)
      mskDate(i).Mask = "##/##/####"
   Next
 
   
   Call InitCbo
   Set mClsJournal = New clsAccJournal
   Frame1.BackColor = COLOR_TAB_PANEL
   mskOrgCOde.Mask = gConstOrg
   mskRentCode.Mask = gConstOrg
   cboApprName.Clone = gCboOfficer
   cboApprName.LockLevel = cbsOffice
     
   mskOrgCOde.Text = Format_Org(gUser.org_fullcode)
   mskOrgCOde.tag = gUser.ORG_ID
   txtOrgName.Text = gUser.org_name
   cmdOrg.tag = gUser.ORG_CENTER
   If Not gUser.IsOrgCenter Then
      mskOrgCOde.Enabled = False
      cmdOrg.Enabled = False
   End If
   
   i = 0
   Call SetCtrlProperty(mskOrgCOde, i)
   Call SetCtrlProperty(cmdOrg, i)
   Call SetSmartTextBoxProperty(txtOrgName, i, True)
   Call SetCtrlProperty(cboDocType, i)
   Call SetSmartTextBoxProperty(txtBudgetYear, i, , eNumberOnly, 4)
   
   Call SetCtrlProperty(cboDocStatus, i)
   
   Call SetCtrlProperty(mskRentCode, i)
   Call SetCtrlProperty(cmdRentOrg, i)
   Call SetSmartTextBoxProperty(txtRentOrgName, i, True)
       
   Call SetCtrlProperty(cboRenterType, i)
   Call SetSmartTextBoxProperty(txtRenterCode, i, , , 5)
   Call SetCtrlProperty(cmdRenter, i)
   Call SetSmartTextBoxProperty(txtRenterName, i, True)
   
   Call SetSmartTextBoxProperty(txtSrhDocNo, i, , TextBoxStyle_String, 40)
   Call SetCtrlProperty(mskDate(DATE_INDEX.SRH_FR), i)
   Call SetCtrlProperty(cmdDate(DATE_INDEX.SRH_FR), i)
   Call SetCtrlProperty(mskDate(DATE_INDEX.SRH_TO), i)
   Call SetCtrlProperty(cmdDate(DATE_INDEX.SRH_TO), i)
   
   Call SetCtrlProperty(cboMonth, i)
   Call SetSmartTextBoxProperty(txtRentYear, i, , eNumberOnly, 4)
   Call SetCtrlProperty(cboOrgTask, i)
   
   Call SetCtrlProperty(cmdSearch, i)
   Call SetCtrlProperty(cmdClear, i)
   Call SetCtrlProperty(grdData, i)
   Call SetCtrlProperty(cmdDetail, i)
   
   Call SetSmartTextBoxProperty(txtDocNo, i, , TextBoxStyle_String, 40)
   Call SetCtrlProperty(mskDate(DATE_INDEX.doc_date), i)
   Call SetCtrlProperty(cmdDate(DATE_INDEX.doc_date), i)
   Call SetCtrlProperty(mskDate(DATE_INDEX.DUE_DATE), i)
   Call SetCtrlProperty(cmdDate(DATE_INDEX.DUE_DATE), i)
   Call SetCtrlProperty(cboApprName, i)
   Call SetSmartTextBoxProperty(txtApprPos, i, , TextBoxStyle_String, 100)
   
   Call SetCtrlProperty(cmdAdd, i)
   Call SetCtrlProperty(cmdEdit, i)
   Call SetCtrlProperty(cmdCancelRec, i)
   Call SetCtrlProperty(cmdSave, i)
   Call SetCtrlProperty(cmdCancel, i)
   Call SetCtrlProperty(cmdExit, i)
   
   Call SetButton(Initial)
   
   cboDocType.listindex = 0
   cboDocStatus.listindex = 0
   txtBudgetYear.Text = gUser.Default_Budget_Year
   txtRenterCode.Locked = True
   cmdRenter.Enabled = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SET_UI")
   err.Raise gErrhandler.LastErrNo, "SET_UI", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle

   txtCreateDate.Text = ""
   txtCreateUser.Text = ""
   txtUpdateDate.Text = ""
   txtUpdateUser.Text = ""
   
   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   If iMode = Ready Then
      Call SetButton(Initial)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle
   
   Dim ctrl As control
   
   For Each ctrl In Me.Controls
      Call ClearControlData(ctrl)
   Next ctrl
      
   Call ClearGrid
   
   cboDocStatus.listindex = 0
   cboDocType.listindex = 0
   cboRenterType.listindex = 4
   cboOrgTask.listindex = 0
   
   mskOrgCOde.Text = Format_Org(gUser.org_fullcode)
   mskOrgCOde.tag = gUser.ORG_ID
   txtOrgName.Text = gUser.org_name
   cmdOrg.tag = gUser.ORG_CENTER
   txtBudgetYear.Text = gUser.Default_Budget_Year
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub EnableCondition(bVal As Boolean)
On Error GoTo ErrHandle
   
   mskOrgCOde.Enabled = bVal
   cmdOrg.Enabled = bVal
   
   If cboDocType.listindex <> 4 Then
      mskRentCode.Enabled = bVal
      cmdRentOrg.Enabled = bVal
      cboRenterType.Enabled = bVal
      txtRenterCode.Enabled = bVal
      cmdRenter.Enabled = bVal
      
      cboMonth.Enabled = bVal
'      txtRentYear.Enabled = bVal
      cboOrgTask.Enabled = bVal
   End If
   
   mskDate(DATE_INDEX.SRH_FR).Enabled = bVal
   mskDate(DATE_INDEX.SRH_TO).Enabled = bVal
   cmdDate(DATE_INDEX.SRH_FR).Enabled = bVal
   cmdDate(DATE_INDEX.SRH_TO).Enabled = bVal
   chkStage.Enabled = bVal
   txtSrhDocNo.Locked = Not bVal
   cboDocStatus.Enabled = bVal
   cboDocType.Enabled = bVal
   txtBudgetYear.Locked = Not bVal
   txtRentYear.Locked = Not bVal
   cmdSearch.Enabled = bVal And cBoolTag(cmdSearch.tag)
   cmdClear.Enabled = bVal
   grdData.Enabled = bVal
   
   If Not gUser.IsOrgCenter Then
      mskOrgCOde.Enabled = False
      cmdOrg.Enabled = False
   End If
   Call OnDocStatusChange
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EnableCondition")
   err.Raise gErrhandler.LastErrNo, "EnableCondition", gErrhandler.LastErrMsg
End Sub

Private Sub EnableControl(bVal As Boolean)
On Error GoTo ErrHandle

   txtDocNo.Locked = Not bVal
   cboApprName.Enabled = bVal
   txtApprPos.Locked = Not bVal
      
   cmdDate(DATE_INDEX.doc_date).Enabled = bVal
   mskDate(DATE_INDEX.doc_date).Enabled = bVal
   cmdDate(DATE_INDEX.DUE_DATE).Enabled = bVal
   mskDate(DATE_INDEX.DUE_DATE).Enabled = bVal

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EnableControl")
   err.Raise gErrhandler.LastErrNo, "EnableControl", gErrhandler.LastErrMsg
End Sub

Private Sub SetUIMode()
On Error GoTo ErrHandle
   
   Dim bVal As Boolean
   
   If cboDocStatus.listindex = 0 Then
      cmdEdit.Visible = False
      cmdAdd.Visible = True
      cmdCancelRec.Visible = False
   Else
      cmdEdit.Visible = True
      cmdAdd.Visible = False
      cmdCancelRec.Visible = True
   End If
      
   Select Case cboDocType.listindex
      Case 0, 1, 2
         lblDocDate.FontUnderline = True
      Case Else
         lblDocDate.FontUnderline = False
   End Select
   
   If cboDocType.Text = "ใบแจ้งขอถอนคืนเงิน" Then
      bVal = False
   Else
      bVal = True
   End If
   
   lblDueDate.Visible = bVal
   mskDate(DATE_INDEX.DUE_DATE).Visible = bVal
   cmdDate(DATE_INDEX.DUE_DATE).Visible = bVal
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetUIMode")
   err.Raise gErrhandler.LastErrNo, "SetUIMode", gErrhandler.LastErrMsg
End Sub

Private Sub FocusGrid()
On Error GoTo ErrHandle
   
   Dim Row As Long
   
   Row = grdData.Row
   
   If mCArray.ItemCount <= 0 And Row < 1 Then GoTo BEFORE_EXIT
   If grdData.Row = grdData.ItemCount Then GoTo BEFORE_EXIT
   
   txtDocNo.Text = mCArray(Row, COL.doc_no)
   mskDate(DATE_INDEX.doc_date) = IIf(mCArray(Row, COL.doc_date) <> "", mCArray(Row, COL.doc_date), gConstMskDate)
   mskDate(DATE_INDEX.DUE_DATE) = IIf(mCArray(Row, COL.DUE_DATE) <> "", mCArray(Row, COL.DUE_DATE), gConstMskDate)
   cboApprName.Text = mCArray(Row, COL.APPR_NAME)
   txtApprPos.Text = mCArray(Row, COL.APPR_POS)
   
   txtCreateDate.Text = mCArray(Row, COL.create_datetime)
   txtCreateUser.Text = mCArray(Row, COL.create_user)
   txtUpdateDate.Text = mCArray(Row, COL.update_datetime)
   txtUpdateUser.Text = mCArray(Row, COL.update_user)
   
   
   If cboDocStatus.listindex = 0 Then
      cmdEdit.Visible = False
      cmdCancelRec.Visible = False
      cmdAdd.Visible = True
   Else
      cmdAdd.Visible = False
      cmdEdit.Visible = True
      cmdCancelRec.Visible = True
   End If
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FocusGrid")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ChkDocType()
On Error GoTo ErrHandle
   Dim bVal As Boolean
   
   If cboDocType.listindex = 0 Or cboDocType.listindex = 1 Or cboDocType.listindex = 5 Then
      bVal = True
   Else
      bVal = False
   End If
   
   lblDueDate.Visible = bVal
   mskDate(2).Visible = bVal
   cmdDate(2).Visible = bVal
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChkDocType")
   err.Raise gErrhandler.LastErrNo, "ChkDocType", gErrhandler.LastErrMsg
End Sub

Private Sub SetButton(sMode As Enum_ScrMode)
On Error GoTo ErrHandle
   
   If sMode = Ready And mCArray.ItemCount <= 0 Then sMode = Initial
   
   iMode = sMode
   Call SetMode(Me, sMode)
   
   mCGridEX.Prompt_Clear
   grdData.AllowEdit = False
   
   'Grid on each Mode
   Select Case sMode
      Case Ready, Add, edit
         grdData.Enabled = True
         grdData.AllowEdit = True
         Call mCGridEX.Prompt_Add(COL.C_SELECT + 1)
      Case Else
         'Do nothing
   End Select
   
   Select Case sMode
      Case Initial
         Call ChkDocType
         Call ClearGrid
         Call clearDetail
         Call EnableCondition(True)
         Call EnableControl(False)
         cmdDetail.Enabled = False
         cmdAdd.Visible = False
         cmdCancelRec.Visible = False
         cmdDetailAccount.Visible = False
         cmdDetailAccount.Enabled = False
         
      Case Ready
         Call ChkDocType
         Call EnableCondition(True)
         Call EnableControl(False)
         cmdDetail.Enabled = True
         
           If cboDocStatus.listindex = 1 Then
           If cboDocType.listindex = 0 Then
               cmdDetailAccount.Visible = True
               cmdDetailAccount.Enabled = True
           ElseIf cboDocType.listindex = 1 Or cboDocType.listindex = 2 Then
               cmdDetailAccount.Visible = True
               cmdDetailAccount.Enabled = True
           End If
         End If
      
      Case Add, edit
         cmdSearch.Visible = True
         
         Call EnableCondition(False)
         Call EnableControl(True)
         cmdDetail.Enabled = True
         cmdCancelRec.Visible = False
         cmdDetailAccount.Visible = False
         cmdDetailAccount.Enabled = False
         
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetButton")
   err.Raise gErrhandler.LastErrNo, "SetButton", gErrhandler.LastErrMsg
End Sub


Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   
   Set mLock = Nothing
   Set mCArray = Nothing
   Set mCGridEX = Nothing
   Set mClsJournal = Nothing
   Set mClsOrg = Nothing
   Unload Me
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If grdData.Row = grdData.ItemCount Then
      grdData.Row = LastRow
   End If
   
   Call FocusGrid
   
   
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



Private Sub mskDate_Change(Index As Integer)
On Error GoTo ErrHandle
   If mLock.IsFilling Then GoTo BEFORE_EXIT
     
   If Index = DATE_INDEX.doc_date Then
         If AccValidate_Date(mskDate(1).Text, lblDocDate.Caption, True, False, False) Then
            mskDate(2).Text = ThaiDate(AddDate(DateDMY2YMD(mskDate(1).Text), ACC_A2_INVOICE_PREIOD))
         Else
            mskDate(2).Text = gConstMskDate
         End If
   End If

   If Index = DATE_INDEX.doc_date Or Index = DATE_INDEX.DUE_DATE Then GoTo BEFORE_EXIT
   
   Call ClearGrid
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_GotFocus(Index As Integer)
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskDate(Index))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_Change()
On Error GoTo ErrHandle
   mskOrgCOde.tag = ""
   txtOrgName.Text = ""
   cmdOrg.tag = ""
   Set mClsOrg = New clsOrg
   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCOde_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightMaskEdBox(mskOrgCOde)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCOde_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   Set mClsOrg = New clsOrg
   Call GetOrg_Acc(mClsOrg, mskOrgCOde)
   txtOrgName.Text = mClsOrg.org_name
   cmdOrg.tag = mClsOrg.ORG_CENTER
   
BEFORE_EXIT:
   mLock.UnlockUI
   mskOrgCOde.SetFocus
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCOde_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskRentCode_Change()
On Error GoTo ErrHandle

   mskRentCode.tag = ""
   txtRentOrgName.Text = ""
   cmdRentOrg.tag = ""
   
   Set mClsOrg = New clsOrg
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskRentCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskRentCode_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightMaskEdBox(mskRentCode)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskRentCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskRentCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   Set mClsRentOrg = New clsOrg
   Call GetOrg_Acc(mClsRentOrg, mskRentCode)
   txtRentOrgName.Text = mClsRentOrg.org_name
   cmdRentOrg.tag = mClsRentOrg.ORG_CENTER
   
BEFORE_EXIT:
   mLock.UnlockUI
   mskRentCode.SetFocus
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskRentCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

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

Private Sub txtRenterCode_Change()
On Error GoTo ErrHandle
   
   txtRenterName.Text = ""
   txtRenterCode.tag = ""
   
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRenterCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRenterCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim cls As clsRenter
   Set cls = New clsRenter
   
   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
  If Not AccGetRenter(cboRenterType, txtRenterCode, txtRenterName, cls) Then
      GoTo BEFORE_EXIT
   End If
   
   txtRenterCode.tag = cls.gRenterID
  
BEFORE_EXIT:
   Set cls = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtRenterCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRentYear_Change()
On Error GoTo ErrHandle

   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRentYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtSrhDocNo_Change()
On Error GoTo ErrHandle
   If mLock.IsFilling Then GoTo BEFORE_EXIT
   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtSrhDocNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



