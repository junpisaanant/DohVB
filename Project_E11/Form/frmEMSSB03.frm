VERSION 5.00
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSSB03 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   25500
   ClientLeft      =   60
   ClientTop       =   1575
   ClientWidth     =   12015
   LinkTopic       =   "Form3"
   LockControls    =   -1  'True
   ScaleHeight     =   25803.23
   ScaleMode       =   0  'User
   ScaleWidth      =   12015
   ShowInTaskbar   =   0   'False
   Begin VB.Frame fraTab1_SGrd 
      BackColor       =   &H00E8EFE0&
      Caption         =   "รายการ"
      Height          =   3276
      Left            =   180
      TabIndex        =   263
      Top             =   21600
      Width           =   11415
      Begin EMS.SmartTextBox txtRemarkD 
         Height          =   315
         Left            =   1440
         TabIndex        =   35
         Top             =   2900
         Width           =   3405
         _ExtentX        =   6006
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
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
      Begin VB.CommandButton cmdEdit_List 
         Caption         =   "แก้ไขรายการ"
         Height          =   300
         Left            =   10140
         TabIndex        =   41
         Top             =   2580
         Width           =   1185
      End
      Begin VB.CommandButton cmdAdd_List 
         Caption         =   "เพิ่มรายการ"
         Height          =   300
         Left            =   10140
         TabIndex        =   40
         Top             =   2260
         Width           =   1185
      End
      Begin VB.CommandButton cmdDel_List 
         Caption         =   "ลบรายการ"
         Height          =   300
         Left            =   10140
         TabIndex        =   42
         Top             =   2890
         Width           =   1185
      End
      Begin GridEX20.GridEX grdDataS 
         Height          =   1605
         Left            =   60
         TabIndex        =   32
         Top             =   255
         Width           =   11295
         _ExtentX        =   19923
         _ExtentY        =   2831
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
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
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmEMSSB03.frx":0000
         FormatStyle(2)  =   "frmEMSSB03.frx":015C
         FormatStyle(3)  =   "frmEMSSB03.frx":020C
         FormatStyle(4)  =   "frmEMSSB03.frx":02C0
         FormatStyle(5)  =   "frmEMSSB03.frx":0398
         FormatStyle(6)  =   "frmEMSSB03.frx":0450
         FormatStyle(7)  =   "frmEMSSB03.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmEMSSB03.frx":0550
      End
      Begin EMS.SmartTextBox txtTotQuotationPriceS 
         Height          =   315
         Left            =   9880
         TabIndex        =   273
         TabStop         =   0   'False
         Top             =   1920
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         InputStyle      =   3
         MaxValue        =   9999999
         MaxLength       =   30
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
      Begin EMS.SmartTextBox txtRepairDesc 
         Height          =   600
         Left            =   1440
         TabIndex        =   34
         Top             =   2265
         Width           =   3405
         _ExtentX        =   6006
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   2000
         MultiLine       =   -1  'True
         ScrollBars      =   2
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
      Begin EMS.SmartTextBox txtTotAmtNoVatS 
         Height          =   315
         Left            =   6870
         TabIndex        =   36
         TabStop         =   0   'False
         Top             =   1920
         Width           =   1500
         _ExtentX        =   2646
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         InputStyle      =   3
         MaxValue        =   9999999
         MaxLength       =   30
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
      Begin EMS.SmartTextBox txtQutPriceS 
         Height          =   315
         Left            =   6870
         TabIndex        =   38
         Top             =   2610
         Width           =   1500
         _ExtentX        =   2646
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   16777215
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
         DisableBorderColor=   12632256
      End
      Begin EMS.SmartTextBox txtSumQutPriceS 
         Height          =   315
         Left            =   8415
         TabIndex        =   274
         TabStop         =   0   'False
         Top             =   2610
         Width           =   1500
         _ExtentX        =   2646
         _ExtentY        =   556
         Alignment       =   1
         BackColor       =   14737632
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         InputStyle      =   3
         MaxValue        =   9999999
         MaxLength       =   30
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
      Begin EMS.SmartTextBox txtQuantityS 
         Height          =   315
         Left            =   6870
         TabIndex        =   37
         Top             =   2265
         Width           =   1500
         _ExtentX        =   2646
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   6
         MaxValue        =   999999
         MaxLength       =   7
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
      Begin EMS.SmartTextBox txtOffEqNo 
         Height          =   315
         Left            =   1440
         TabIndex        =   33
         TabStop         =   0   'False
         Top             =   1920
         Width           =   1650
         _ExtentX        =   2910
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
      Begin EMS.SmartTextBox txtUnit_nameS 
         Height          =   315
         Left            =   8895
         TabIndex        =   39
         Top             =   2265
         Width           =   1020
         _ExtentX        =   1799
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   16777215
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
         DisableBorderColor=   12632256
      End
      Begin VB.CommandButton cmdSave_List 
         Caption         =   "บันทึกรายการ"
         Height          =   300
         Left            =   10140
         TabIndex        =   43
         Top             =   2260
         Width           =   1185
      End
      Begin VB.CommandButton cmdCancel_List 
         Caption         =   "ยกเลิกรายการ"
         Height          =   300
         Left            =   10140
         TabIndex        =   44
         Top             =   2580
         Width           =   1185
      End
      Begin VB.Label lblRemarkD 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเหตุ"
         Height          =   195
         Left            =   700
         TabIndex        =   282
         Top             =   2930
         Width           =   675
      End
      Begin VB.Label lblTotQuotationPriceS 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "รวมเป็นเงิน"
         Height          =   195
         Left            =   8860
         TabIndex        =   281
         Top             =   1920
         Width           =   945
      End
      Begin VB.Label lblTotAmtNoVatS 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ราคาสินค้า"
         Height          =   195
         Left            =   5775
         TabIndex        =   280
         Top             =   1920
         Width           =   1035
      End
      Begin VB.Label lblQutPriceS 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ราคาที่สืบทราบ หน่วยละ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   4890
         TabIndex        =   279
         Top             =   2670
         Width           =   1935
      End
      Begin VB.Label lblQuantityS 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "จำนวน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   6195
         TabIndex        =   278
         Top             =   2295
         Width           =   615
      End
      Begin VB.Label lblOffEqNo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00000000&
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเลขครุภัณฑ์"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   150
         TabIndex        =   277
         Top             =   1920
         Width           =   1200
      End
      Begin VB.Label lblUnit_nameS 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "หน่วย"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   8355
         TabIndex        =   276
         Top             =   2295
         Width           =   495
      End
      Begin VB.Label lblRepairDesc 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "รายละเอียด"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   570
         TabIndex        =   275
         Top             =   2265
         Width           =   810
      End
   End
   Begin VB.Frame fraTab1_S 
      BackColor       =   &H00E8EFE0&
      Height          =   1364
      Left            =   180
      TabIndex        =   262
      Top             =   20200
      Width           =   11415
      Begin VB.CommandButton cmdRefSDay 
         Height          =   315
         Left            =   9900
         Style           =   1  'Graphical
         TabIndex        =   22
         Top             =   195
         Width           =   375
      End
      Begin VB.CommandButton cmdFinishDateS_To 
         Height          =   315
         Left            =   10740
         Style           =   1  'Graphical
         TabIndex        =   31
         Top             =   930
         Width           =   375
      End
      Begin VB.CommandButton cmdFinishDateS_Fr 
         Height          =   315
         Left            =   8760
         Style           =   1  'Graphical
         TabIndex        =   29
         Top             =   930
         Width           =   375
      End
      Begin EMS.SmartTextBox txtProcureReasonS 
         Height          =   315
         Left            =   840
         TabIndex        =   27
         Top             =   930
         Width           =   6050
         _ExtentX        =   10663
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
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
      Begin EMS.SmartTextBox txtRefS 
         Height          =   315
         Left            =   5040
         TabIndex        =   20
         Top             =   195
         Width           =   1860
         _ExtentX        =   3281
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   40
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
      Begin VB.OptionButton optServiceType 
         BackColor       =   &H00E8EFE0&
         Caption         =   "จ้างซ่อมครุภัณฑ์"
         Height          =   255
         Index           =   0
         Left            =   840
         TabIndex        =   18
         Top             =   240
         Width           =   1455
      End
      Begin VB.OptionButton optServiceType 
         BackColor       =   &H00E8EFE0&
         Caption         =   "จ้างทั่วไป"
         Height          =   255
         Index           =   1
         Left            =   2400
         TabIndex        =   19
         Top             =   240
         Width           =   1250
      End
      Begin EMS.ComboSelect cboProcureS 
         Height          =   315
         Left            =   840
         TabIndex        =   23
         Top             =   555
         Width           =   2865
         _ExtentX        =   5054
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
      End
      Begin EMS.SmartTextBox txtExpectPriceS 
         Height          =   315
         Left            =   5040
         TabIndex        =   24
         Top             =   570
         Width           =   1845
         _ExtentX        =   3254
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   16777215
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
         DisableBorderColor=   192
      End
      Begin EMS.ComboSelect cboDayS 
         Height          =   315
         Left            =   9600
         TabIndex        =   26
         Top             =   570
         Width           =   1215
         _ExtentX        =   2143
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
      End
      Begin EMS.SmartTextBox txtFinishDateS 
         Height          =   315
         Left            =   8760
         TabIndex        =   25
         Top             =   570
         Width           =   800
         _ExtentX        =   1402
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   16777215
         DisableForeColor=   0
         InputStyle      =   1
         MaxValue        =   0
         MaxLength       =   3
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
         DisableBorderColor=   12632256
      End
      Begin MSMask.MaskEdBox mskFinishDateS_Fr 
         Height          =   315
         Left            =   7620
         TabIndex        =   28
         Top             =   930
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskFinishDateS_To 
         Height          =   315
         Left            =   9600
         TabIndex        =   30
         Top             =   930
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskRefSDay 
         Height          =   315
         Left            =   8760
         TabIndex        =   21
         Top             =   195
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label lblRefSDay 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่อ้างถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   7980
         TabIndex        =   272
         Top             =   240
         Width           =   735
      End
      Begin VB.Label lblFinishDateS_To 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   9360
         TabIndex        =   271
         Top             =   930
         Width           =   180
      End
      Begin VB.Label lblFinishDateS_Fr 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่จาก"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   6990
         TabIndex        =   270
         Top             =   930
         Width           =   585
      End
      Begin VB.Label lblFinishDateS 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ให้แล้วเสร็จภายใน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   7320
         TabIndex        =   269
         Top             =   600
         Width           =   1365
      End
      Begin VB.Label lblExpectPriceS2 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "บาท"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   6960
         TabIndex        =   268
         Top             =   600
         Width           =   315
      End
      Begin VB.Label lblExpectPriceS 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วงเงินที่จะจ้าง"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   4050
         TabIndex        =   267
         Top             =   600
         Width           =   945
      End
      Begin VB.Label lblProcureReasonS 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "เนื่องจาก"
         Height          =   195
         Left            =   160
         TabIndex        =   266
         Top             =   960
         Width           =   630
      End
      Begin VB.Label lblRefS 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "อ้างถึง"
         Height          =   195
         Left            =   4560
         TabIndex        =   265
         Top             =   240
         Width           =   420
      End
      Begin VB.Label lblProcureS 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "โดยวิธี"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   320
         TabIndex        =   264
         Top             =   600
         Width           =   465
      End
   End
   Begin VB.Frame fraTab5 
      BackColor       =   &H00E8EFE0&
      Height          =   4608
      Left            =   180
      TabIndex        =   234
      Top             =   15540
      Width           =   11415
      Begin EMS.SmartTextBox txtTenderName_Tab5 
         Height          =   315
         Index           =   2
         Left            =   4545
         TabIndex        =   104
         Top             =   1230
         Width           =   3105
         _ExtentX        =   5477
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   16777215
         DisableForeColor=   16777215
         MaxLength       =   100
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
         DisableBorderColor=   12632256
      End
      Begin EMS.SmartTextBox txtTenderName_Tab5 
         Height          =   315
         Index           =   0
         Left            =   4545
         TabIndex        =   98
         Top             =   450
         Width           =   3105
         _ExtentX        =   5477
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   16777215
         DisableForeColor=   0
         MaxLength       =   100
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
         DisableBorderColor=   12632256
      End
      Begin EMS.ComboSelect cboTenderName_Tab5 
         Height          =   315
         Index           =   0
         Left            =   435
         TabIndex        =   97
         Top             =   450
         Width           =   3285
         _ExtentX        =   5794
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
      End
      Begin EMS.ComboSelect cboTender_Tab5 
         Height          =   315
         Index           =   0
         Left            =   9045
         TabIndex        =   99
         Top             =   450
         Width           =   2200
         _ExtentX        =   3889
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
      End
      Begin EMS.ComboSelect cboTenderName_Tab5 
         Height          =   315
         Index           =   1
         Left            =   435
         TabIndex        =   100
         Top             =   840
         Width           =   3285
         _ExtentX        =   5794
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
      End
      Begin EMS.ComboSelect cboTenderName_Tab5 
         Height          =   315
         Index           =   2
         Left            =   435
         TabIndex        =   103
         Top             =   1230
         Width           =   3285
         _ExtentX        =   5794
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
      End
      Begin EMS.ComboSelect cboTenderName_Tab5 
         Height          =   315
         Index           =   3
         Left            =   435
         TabIndex        =   106
         Top             =   1630
         Width           =   3285
         _ExtentX        =   5794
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
      End
      Begin EMS.ComboSelect cboTenderName_Tab5 
         Height          =   315
         Index           =   4
         Left            =   435
         TabIndex        =   109
         Top             =   2040
         Width           =   3285
         _ExtentX        =   5794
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
      End
      Begin EMS.ComboSelect cboTenderName_Tab5 
         Height          =   315
         Index           =   5
         Left            =   435
         TabIndex        =   112
         Top             =   2440
         Width           =   3285
         _ExtentX        =   5794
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
      End
      Begin EMS.ComboSelect cboTenderName_Tab5 
         Height          =   315
         Index           =   6
         Left            =   435
         TabIndex        =   115
         Top             =   2850
         Width           =   3285
         _ExtentX        =   5794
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
      End
      Begin EMS.SmartTextBox txtTenderName_Tab5 
         Height          =   315
         Index           =   1
         Left            =   4545
         TabIndex        =   101
         Top             =   840
         Width           =   3105
         _ExtentX        =   5477
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   16777215
         DisableForeColor=   0
         MaxLength       =   100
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
         DisableBorderColor=   12632256
      End
      Begin EMS.SmartTextBox txtTenderName_Tab5 
         Height          =   315
         Index           =   3
         Left            =   4545
         TabIndex        =   107
         Top             =   1635
         Width           =   3105
         _ExtentX        =   5477
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   16777215
         DisableForeColor=   0
         MaxLength       =   100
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
         DisableBorderColor=   12632256
      End
      Begin EMS.SmartTextBox txtTenderName_Tab5 
         Height          =   315
         Index           =   4
         Left            =   4545
         TabIndex        =   110
         Top             =   2040
         Width           =   3105
         _ExtentX        =   5477
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   16777215
         DisableForeColor=   0
         MaxLength       =   100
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
         DisableBorderColor=   12632256
      End
      Begin EMS.SmartTextBox txtTenderName_Tab5 
         Height          =   315
         Index           =   5
         Left            =   4545
         TabIndex        =   113
         Top             =   2445
         Width           =   3105
         _ExtentX        =   5477
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   16777215
         DisableForeColor=   0
         MaxLength       =   100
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
         DisableBorderColor=   12632256
      End
      Begin EMS.SmartTextBox txtTenderName_Tab5 
         Height          =   315
         Index           =   6
         Left            =   4545
         TabIndex        =   116
         Top             =   2850
         Width           =   3105
         _ExtentX        =   5477
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   16777215
         DisableForeColor=   0
         MaxLength       =   100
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
         DisableBorderColor=   12632256
      End
      Begin EMS.ComboSelect cboTender_Tab5 
         Height          =   315
         Index           =   1
         Left            =   9045
         TabIndex        =   102
         Top             =   840
         Width           =   2200
         _ExtentX        =   3889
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
      End
      Begin EMS.ComboSelect cboTender_Tab5 
         Height          =   315
         Index           =   2
         Left            =   9045
         TabIndex        =   105
         Top             =   1230
         Width           =   2200
         _ExtentX        =   3889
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
      End
      Begin EMS.ComboSelect cboTender_Tab5 
         Height          =   315
         Index           =   3
         Left            =   9045
         TabIndex        =   108
         Top             =   1635
         Width           =   2200
         _ExtentX        =   3889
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
      End
      Begin EMS.ComboSelect cboTender_Tab5 
         Height          =   315
         Index           =   4
         Left            =   9045
         TabIndex        =   111
         Top             =   2040
         Width           =   2200
         _ExtentX        =   3889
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
      End
      Begin EMS.ComboSelect cboTender_Tab5 
         Height          =   315
         Index           =   5
         Left            =   9045
         TabIndex        =   114
         Top             =   2445
         Width           =   2200
         _ExtentX        =   3889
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
      End
      Begin EMS.ComboSelect cboTender_Tab5 
         Height          =   315
         Index           =   6
         Left            =   9045
         TabIndex        =   117
         Top             =   2850
         Width           =   2200
         _ExtentX        =   3889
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
      End
      Begin VB.Label lblTenderName_Tab5_3 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ความรับผิดชอบ"
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   6
         Left            =   7875
         TabIndex        =   255
         Top             =   2850
         Width           =   1095
      End
      Begin VB.Label lblTenderName_Tab5_3 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ความรับผิดชอบ"
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   5
         Left            =   7875
         TabIndex        =   254
         Top             =   2445
         Width           =   1095
      End
      Begin VB.Label lblTenderName_Tab5_3 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ความรับผิดชอบ"
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   4
         Left            =   7875
         TabIndex        =   253
         Top             =   2040
         Width           =   1095
      End
      Begin VB.Label lblTenderName_Tab5_3 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ความรับผิดชอบ"
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   3
         Left            =   7875
         TabIndex        =   252
         Top             =   1635
         Width           =   1095
      End
      Begin VB.Label lblTenderName_Tab5_3 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ความรับผิดชอบ"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Index           =   2
         Left            =   7875
         TabIndex        =   251
         Top             =   1230
         Width           =   1095
      End
      Begin VB.Label lblTenderName_Tab5_3 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ความรับผิดชอบ"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Index           =   1
         Left            =   7875
         TabIndex        =   250
         Top             =   840
         Width           =   1095
      End
      Begin VB.Label lblTenderName_Tab5_2 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ตำแหน่ง"
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   6
         Left            =   3885
         TabIndex        =   249
         Top             =   2850
         Width           =   615
      End
      Begin VB.Label lblTenderName_Tab5_2 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ตำแหน่ง"
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   5
         Left            =   3885
         TabIndex        =   248
         Top             =   2445
         Width           =   615
      End
      Begin VB.Label lblTenderName_Tab5_2 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ตำแหน่ง"
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   4
         Left            =   3885
         TabIndex        =   247
         Top             =   2040
         Width           =   615
      End
      Begin VB.Label lblTenderName_Tab5_2 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ตำแหน่ง"
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   3
         Left            =   3885
         TabIndex        =   246
         Top             =   1635
         Width           =   615
      End
      Begin VB.Label lblTenderName_Tab5_2 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ตำแหน่ง"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Index           =   2
         Left            =   3885
         TabIndex        =   245
         Top             =   1230
         Width           =   615
      End
      Begin VB.Label lblTenderName_Tab5_2 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ตำแหน่ง"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Index           =   1
         Left            =   3885
         TabIndex        =   244
         Top             =   840
         Width           =   615
      End
      Begin VB.Label lblTenderName_Tab5_1 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "7"
         ForeColor       =   &H00000000&
         Height          =   375
         Index           =   6
         Left            =   255
         TabIndex        =   243
         Top             =   2850
         Width           =   135
      End
      Begin VB.Label lblTenderName_Tab5_1 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "6"
         ForeColor       =   &H00000000&
         Height          =   375
         Index           =   5
         Left            =   255
         TabIndex        =   242
         Top             =   2440
         Width           =   135
      End
      Begin VB.Label lblTenderName_Tab5_1 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "5"
         ForeColor       =   &H00000000&
         Height          =   375
         Index           =   4
         Left            =   255
         TabIndex        =   241
         Top             =   2040
         Width           =   135
      End
      Begin VB.Label lblTenderName_Tab5_1 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "4"
         ForeColor       =   &H00000000&
         Height          =   375
         Index           =   3
         Left            =   255
         TabIndex        =   240
         Top             =   1630
         Width           =   135
      End
      Begin VB.Label lblTenderName_Tab5_1 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "3"
         ForeColor       =   &H00FF0000&
         Height          =   375
         Index           =   2
         Left            =   255
         TabIndex        =   239
         Top             =   1230
         Width           =   135
      End
      Begin VB.Label lblTenderName_Tab5_1 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "2"
         ForeColor       =   &H00FF0000&
         Height          =   375
         Index           =   1
         Left            =   255
         TabIndex        =   238
         Top             =   840
         Width           =   135
      End
      Begin VB.Label lblTenderName_Tab5_3 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ความรับผิดชอบ"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Index           =   0
         Left            =   7875
         TabIndex        =   237
         Top             =   450
         Width           =   1095
      End
      Begin VB.Label lblTenderName_Tab5_2 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ตำแหน่ง"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Index           =   0
         Left            =   3885
         TabIndex        =   236
         Top             =   450
         Width           =   615
      End
      Begin VB.Label lblTenderName_Tab5_1 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "1"
         ForeColor       =   &H00FF0000&
         Height          =   375
         Index           =   0
         Left            =   255
         TabIndex        =   235
         Top             =   450
         Width           =   135
      End
   End
   Begin VB.Frame fraTab4 
      BackColor       =   &H00E8EFE0&
      Height          =   4608
      Left            =   150
      TabIndex        =   163
      Top             =   12540
      Width           =   11415
      Begin VB.Frame fraTab4_Commit 
         BackColor       =   &H00E8EFE0&
         Caption         =   "คณะกรรมการเปิดซองสอบราคา"
         Height          =   1755
         Left            =   150
         TabIndex        =   183
         Top             =   1500
         Width           =   11145
         Begin EMS.SmartTextBox txtCommitName_Tab4 
            Height          =   315
            Index           =   2
            Left            =   4800
            TabIndex        =   75
            Top             =   1110
            Width           =   3105
            _ExtentX        =   5477
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            MaxLength       =   100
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
            DisableBorderColor=   12632256
         End
         Begin EMS.SmartTextBox txtCommitName_Tab4 
            Height          =   315
            Index           =   1
            Left            =   4800
            TabIndex        =   73
            Top             =   700
            Width           =   3105
            _ExtentX        =   5477
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            MaxLength       =   100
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
            DisableBorderColor=   12632256
         End
         Begin EMS.SmartTextBox txtCommitName_Tab4 
            Height          =   315
            Index           =   0
            Left            =   4800
            TabIndex        =   71
            Top             =   300
            Width           =   3105
            _ExtentX        =   5477
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            MaxLength       =   100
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
            DisableBorderColor=   12632256
         End
         Begin EMS.ComboSelect cboCommitName_Tab4 
            Height          =   315
            Index           =   2
            Left            =   450
            TabIndex        =   74
            Top             =   1110
            Width           =   3285
            _ExtentX        =   5794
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
         End
         Begin EMS.ComboSelect cboCommitName_Tab4 
            Height          =   315
            Index           =   1
            Left            =   450
            TabIndex        =   72
            Top             =   700
            Width           =   3285
            _ExtentX        =   5794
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
         End
         Begin EMS.ComboSelect cboCommitName_Tab4 
            Height          =   315
            Index           =   0
            Left            =   450
            TabIndex        =   70
            Top             =   300
            Width           =   3285
            _ExtentX        =   5794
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
         End
         Begin VB.Label lblCommitName_Tab4_3 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ความรับผิดชอบ กรรมการ"
            ForeColor       =   &H00000000&
            Height          =   255
            Index           =   2
            Left            =   8010
            TabIndex        =   192
            Top             =   1110
            Width           =   2595
         End
         Begin VB.Label lblCommitName_Tab4_3 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ความรับผิดชอบ กรรมการ"
            ForeColor       =   &H00000000&
            Height          =   255
            Index           =   1
            Left            =   8010
            TabIndex        =   191
            Top             =   700
            Width           =   2595
         End
         Begin VB.Label lblCommitName_Tab4_3 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ความรับผิดชอบ ประธานกรรมการ"
            ForeColor       =   &H00000000&
            Height          =   255
            Index           =   0
            Left            =   8010
            TabIndex        =   190
            Top             =   300
            Width           =   2595
         End
         Begin VB.Label lblCommitName_Tab4_1 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00000000&
            Height          =   255
            Index           =   3
            Left            =   4140
            TabIndex        =   189
            Top             =   1110
            Width           =   615
         End
         Begin VB.Label lblCommitName_Tab4_2 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00000000&
            Height          =   255
            Index           =   1
            Left            =   4140
            TabIndex        =   188
            Top             =   700
            Width           =   615
         End
         Begin VB.Label lblCommitName_Tab4_2 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00000000&
            Height          =   255
            Index           =   0
            Left            =   4140
            TabIndex        =   187
            Top             =   300
            Width           =   615
         End
         Begin VB.Label lblCommitName_Tab4_1 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "3"
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   2
            Left            =   270
            TabIndex        =   186
            Top             =   1110
            Width           =   135
         End
         Begin VB.Label lblCommitName_Tab4_1 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "2"
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   1
            Left            =   270
            TabIndex        =   185
            Top             =   700
            Width           =   135
         End
         Begin VB.Label lblCommitName_Tab4_1 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "1"
            ForeColor       =   &H00000000&
            Height          =   255
            Index           =   0
            Left            =   270
            TabIndex        =   184
            Top             =   300
            Width           =   135
         End
      End
      Begin VB.Frame fraTab4_Receive 
         BackColor       =   &H00E8EFE0&
         Caption         =   "เจ้าหน้าที่รับซองฯ เปิดราคา"
         Height          =   1155
         Left            =   150
         TabIndex        =   176
         Top             =   240
         Width           =   11145
         Begin EMS.ComboSelect cboRecieveName_Tab4 
            Height          =   315
            Index           =   0
            Left            =   450
            TabIndex        =   66
            Top             =   300
            Width           =   3285
            _ExtentX        =   5794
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
         End
         Begin EMS.SmartTextBox txtRecieveName_Tab4 
            Height          =   315
            Index           =   1
            Left            =   4800
            TabIndex        =   69
            Top             =   660
            Width           =   3100
            _ExtentX        =   5477
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            MaxLength       =   100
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
            DisableBorderColor=   12632256
         End
         Begin EMS.SmartTextBox txtRecieveName_Tab4 
            Height          =   315
            Index           =   0
            Left            =   4800
            TabIndex        =   67
            Top             =   300
            Width           =   3100
            _ExtentX        =   5477
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            MaxLength       =   100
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
            DisableBorderColor=   12632256
         End
         Begin EMS.ComboSelect cboRecieveName_Tab4 
            Height          =   315
            Index           =   1
            Left            =   450
            TabIndex        =   68
            Top             =   660
            Width           =   3285
            _ExtentX        =   5794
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
         End
         Begin VB.Label lblRecieveName_Tab4_3 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้รับซองเปิดราคา คนที่ 2"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   1
            Left            =   8000
            TabIndex        =   182
            Top             =   660
            Width           =   1785
         End
         Begin VB.Label lblRecieveName_Tab4_3 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้รับซองเปิดราคา คนที่ 1"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   0
            Left            =   8000
            TabIndex        =   181
            Top             =   300
            Width           =   1890
         End
         Begin VB.Label lblRecieveName_Tab4_2 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   1
            Left            =   4125
            TabIndex        =   180
            Top             =   660
            Width           =   615
         End
         Begin VB.Label lblRecieveName_Tab4_2 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   0
            Left            =   4125
            TabIndex        =   179
            Top             =   300
            Width           =   615
         End
         Begin VB.Label lblRecieveName_Tab4_1 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "2"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   1
            Left            =   240
            TabIndex        =   178
            Top             =   660
            Width           =   135
         End
         Begin VB.Label lblRecieveName_Tab4_1 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "1"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   0
            Left            =   240
            TabIndex        =   177
            Top             =   300
            Width           =   135
         End
      End
   End
   Begin VB.Frame fraTab3 
      BackColor       =   &H00FFF0E1&
      Height          =   4608
      Left            =   150
      TabIndex        =   164
      Top             =   10170
      Width           =   11415
      Begin VB.Frame fraTab3_Assess 
         BackColor       =   &H00E8EFE0&
         Caption         =   "คณะกรรมการประเมินราคากลาง"
         Height          =   1815
         Left            =   150
         TabIndex        =   203
         Top             =   2580
         Width           =   11145
         Begin EMS.SmartTextBox txtAssessName_Tab3 
            Height          =   315
            Index           =   2
            Left            =   4650
            TabIndex        =   96
            Top             =   1110
            Width           =   3105
            _ExtentX        =   5477
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            MaxLength       =   100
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
         Begin EMS.SmartTextBox txtAssessName_Tab3 
            Height          =   315
            Index           =   1
            Left            =   4650
            TabIndex        =   94
            Top             =   700
            Width           =   3105
            _ExtentX        =   5477
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            MaxLength       =   100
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
         Begin EMS.SmartTextBox txtAssessName_Tab3 
            Height          =   315
            Index           =   0
            Left            =   4650
            TabIndex        =   92
            Top             =   300
            Width           =   3105
            _ExtentX        =   5477
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            MaxLength       =   100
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
         Begin EMS.ComboSelect cboAssessName_Tab3 
            Height          =   315
            Index           =   2
            Left            =   450
            TabIndex        =   95
            Top             =   1110
            Width           =   3285
            _ExtentX        =   5794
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
         End
         Begin EMS.ComboSelect cboAssessName_Tab3 
            Height          =   315
            Index           =   1
            Left            =   450
            TabIndex        =   93
            Top             =   700
            Width           =   3285
            _ExtentX        =   5794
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
         End
         Begin EMS.ComboSelect cboAssessName_Tab3 
            Height          =   315
            Index           =   0
            Left            =   450
            TabIndex        =   91
            Top             =   300
            Width           =   3285
            _ExtentX        =   5794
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
         End
         Begin VB.Label lblAssessName_Tab3_3 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ความรับผิดชอบ กรรมการ"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   1
            Left            =   7860
            TabIndex        =   212
            Top             =   720
            Width           =   2385
         End
         Begin VB.Label lblAssessName_Tab3_3 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ความรับผิดชอบ กรรมการ"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   2
            Left            =   7860
            TabIndex        =   211
            Top             =   1110
            Width           =   2400
         End
         Begin VB.Label lblAssessName_Tab3_3 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ความรับผิดชอบ ประธานกรรมการ"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   0
            Left            =   7860
            TabIndex        =   210
            Top             =   300
            Width           =   2850
         End
         Begin VB.Label lblAssessName_Tab3_2 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   2
            Left            =   3990
            TabIndex        =   209
            Top             =   1110
            Width           =   615
         End
         Begin VB.Label lblAssessName_Tab3_2 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   1
            Left            =   3990
            TabIndex        =   208
            Top             =   705
            Width           =   615
         End
         Begin VB.Label lblAssessName_Tab3_2 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   0
            Left            =   3990
            TabIndex        =   207
            Top             =   300
            Width           =   615
         End
         Begin VB.Label lblAssessName_Tab3_1 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "3"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   2
            Left            =   240
            TabIndex        =   206
            Top             =   1110
            Width           =   135
         End
         Begin VB.Label lblAssessName_Tab3_1 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "2"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   1
            Left            =   240
            TabIndex        =   205
            Top             =   700
            Width           =   135
         End
         Begin VB.Label lblAssessName_Tab3_1 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "1"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   0
            Left            =   240
            TabIndex        =   204
            Top             =   300
            Width           =   135
         End
      End
      Begin VB.Frame fraTab3_Examine 
         BackColor       =   &H00E8EFE0&
         Caption         =   "คณะกรรมการตรวจรับ"
         Height          =   2325
         Left            =   150
         TabIndex        =   193
         Top             =   180
         Width           =   11145
         Begin EMS.ComboSelect cboExamine_Tab3 
            Height          =   315
            Index           =   3
            Left            =   9015
            TabIndex        =   87
            Top             =   1380
            Width           =   1785
            _ExtentX        =   3149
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
         End
         Begin EMS.SmartTextBox txtExamineName_Tab3 
            Height          =   315
            Index           =   4
            Left            =   4590
            TabIndex        =   89
            Top             =   1740
            Width           =   3100
            _ExtentX        =   5477
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            MaxLength       =   100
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
            DisableBorderColor=   12632256
         End
         Begin EMS.SmartTextBox txtExamineName_Tab3 
            Height          =   315
            Index           =   3
            Left            =   4590
            TabIndex        =   86
            Top             =   1380
            Width           =   3100
            _ExtentX        =   5477
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            MaxLength       =   100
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
            DisableBorderColor=   12632256
         End
         Begin EMS.SmartTextBox txtExamineName_Tab3 
            Height          =   315
            Index           =   2
            Left            =   4590
            TabIndex        =   83
            Top             =   1020
            Width           =   3105
            _ExtentX        =   5477
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            MaxLength       =   100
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
            DisableBorderColor=   12632256
         End
         Begin EMS.SmartTextBox txtExamineName_Tab3 
            Height          =   315
            Index           =   1
            Left            =   4590
            TabIndex        =   80
            Top             =   660
            Width           =   3105
            _ExtentX        =   5477
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            MaxLength       =   100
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
            DisableBorderColor=   12632256
         End
         Begin EMS.SmartTextBox txtExamineName_Tab3 
            Height          =   315
            Index           =   0
            Left            =   4590
            TabIndex        =   77
            Top             =   300
            Width           =   3105
            _ExtentX        =   5477
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            MaxLength       =   100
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
            DisableBorderColor=   12632256
         End
         Begin EMS.ComboSelect cboExamineName_Tab3 
            Height          =   315
            Index           =   2
            Left            =   420
            TabIndex        =   82
            Top             =   1020
            Width           =   3285
            _ExtentX        =   5794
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
         End
         Begin EMS.ComboSelect cboExamineName_Tab3 
            Height          =   315
            Index           =   1
            Left            =   420
            TabIndex        =   79
            Top             =   660
            Width           =   3285
            _ExtentX        =   5794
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
         End
         Begin EMS.ComboSelect cboExamineName_Tab3 
            Height          =   315
            Index           =   0
            Left            =   420
            TabIndex        =   76
            Top             =   300
            Width           =   3285
            _ExtentX        =   5794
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
         End
         Begin EMS.ComboSelect cboExamine_Tab3 
            Height          =   315
            Index           =   0
            Left            =   9015
            TabIndex        =   78
            Top             =   300
            Width           =   1800
            _ExtentX        =   3175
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
         End
         Begin EMS.ComboSelect cboExamine_Tab3 
            Height          =   315
            Index           =   1
            Left            =   9015
            TabIndex        =   81
            Top             =   660
            Width           =   1800
            _ExtentX        =   3175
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
         End
         Begin EMS.ComboSelect cboExamine_Tab3 
            Height          =   315
            Index           =   2
            Left            =   9015
            TabIndex        =   84
            Top             =   1020
            Width           =   1800
            _ExtentX        =   3175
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
         End
         Begin EMS.ComboSelect cboExamineName_Tab3 
            Height          =   315
            Index           =   4
            Left            =   420
            TabIndex        =   88
            Top             =   1740
            Width           =   3285
            _ExtentX        =   5794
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
         End
         Begin EMS.ComboSelect cboExamineName_Tab3 
            Height          =   315
            Index           =   3
            Left            =   420
            TabIndex        =   85
            Top             =   1380
            Width           =   3285
            _ExtentX        =   5794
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
         End
         Begin EMS.ComboSelect cboExamine_Tab3 
            Height          =   315
            Index           =   4
            Left            =   9015
            TabIndex        =   90
            Top             =   1740
            Width           =   1785
            _ExtentX        =   3149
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
         End
         Begin VB.Label lblExamineName_Tab3_3 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ความรับผิดชอบ"
            ForeColor       =   &H00000000&
            Height          =   255
            Index           =   4
            Left            =   7875
            TabIndex        =   261
            Top             =   1740
            Width           =   1125
         End
         Begin VB.Label lblExamineName_Tab3_2 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00000000&
            Height          =   255
            Index           =   4
            Left            =   3930
            TabIndex        =   260
            Top             =   1740
            Width           =   615
         End
         Begin VB.Label lblExamineName_Tab3_1 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "5"
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   4
            Left            =   240
            TabIndex        =   259
            Top             =   1740
            Width           =   135
         End
         Begin VB.Label lblExamineName_Tab3_1 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "4"
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   3
            Left            =   240
            TabIndex        =   258
            Top             =   1380
            Width           =   135
         End
         Begin VB.Label lblExamineName_Tab3_2 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00000000&
            Height          =   255
            Index           =   3
            Left            =   3930
            TabIndex        =   257
            Top             =   1380
            Width           =   615
         End
         Begin VB.Label lblExamineName_Tab3_3 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ความรับผิดชอบ"
            ForeColor       =   &H00000000&
            Height          =   255
            Index           =   3
            Left            =   7875
            TabIndex        =   256
            Top             =   1380
            Width           =   1125
         End
         Begin VB.Label lblExamineName_Tab3_1 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "1"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Index           =   0
            Left            =   240
            TabIndex        =   202
            Top             =   300
            Width           =   135
         End
         Begin VB.Label lblExamineName_Tab3_1 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "2"
            ForeColor       =   &H00FF0000&
            Height          =   375
            Index           =   1
            Left            =   240
            TabIndex        =   201
            Top             =   660
            Width           =   135
         End
         Begin VB.Label lblExamineName_Tab3_1 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "3"
            ForeColor       =   &H00FF0000&
            Height          =   375
            Index           =   2
            Left            =   240
            TabIndex        =   200
            Top             =   1020
            Width           =   135
         End
         Begin VB.Label lblExamineName_Tab3_2 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Index           =   0
            Left            =   3930
            TabIndex        =   199
            Top             =   300
            Width           =   615
         End
         Begin VB.Label lblExamineName_Tab3_2 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Index           =   1
            Left            =   3930
            TabIndex        =   198
            Top             =   660
            Width           =   615
         End
         Begin VB.Label lblExamineName_Tab3_2 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Index           =   2
            Left            =   3930
            TabIndex        =   197
            Top             =   1020
            Width           =   615
         End
         Begin VB.Label lblExamineName_Tab3_3 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ความรับผิดชอบ"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Index           =   0
            Left            =   7875
            TabIndex        =   196
            Top             =   300
            Width           =   1095
         End
         Begin VB.Label lblExamineName_Tab3_3 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ความรับผิดชอบ"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Index           =   1
            Left            =   7875
            TabIndex        =   195
            Top             =   660
            Width           =   1095
         End
         Begin VB.Label lblExamineName_Tab3_3 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ความรับผิดชอบ"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Index           =   2
            Left            =   7875
            TabIndex        =   194
            Top             =   1020
            Width           =   1125
         End
      End
   End
   Begin VB.CommandButton btnF20 
      Caption         =   "ใบเบิก"
      Height          =   371
      Left            =   8190
      TabIndex        =   126
      Top             =   6690
      Width           =   1245
   End
   Begin EMS_Control.SmartTab tabMenu 
      Height          =   315
      Left            =   150
      TabIndex        =   9
      Top             =   1200
      Width           =   2835
      _ExtentX        =   5001
      _ExtentY        =   556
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
   Begin VB.Frame fraTab1_Procure 
      BackColor       =   &H00FFF0E1&
      Height          =   960
      Left            =   150
      TabIndex        =   155
      Top             =   1530
      Width           =   11415
      Begin VB.CheckBox chkReqBgStep 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ขอสอบราคาก่อนกันเงินงบประมาณ"
         Height          =   255
         Left            =   4695
         TabIndex        =   283
         Top             =   600
         Width           =   2715
      End
      Begin EMS.ComboSelect cboDay 
         Height          =   315
         Left            =   9660
         TabIndex        =   14
         Top             =   545
         Width           =   1215
         _ExtentX        =   2143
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
      End
      Begin EMS.ComboSelect cboProcure 
         Height          =   315
         Left            =   1020
         TabIndex        =   10
         Top             =   180
         Width           =   3540
         _ExtentX        =   6244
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
      End
      Begin EMS.SmartTextBox txtFinishDate 
         Height          =   315
         Left            =   9000
         TabIndex        =   13
         Top             =   540
         Width           =   600
         _ExtentX        =   1058
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   16777215
         DisableForeColor=   0
         InputStyle      =   1
         MaxValue        =   0
         MaxLength       =   3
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
         DisableBorderColor=   12632256
      End
      Begin EMS.SmartTextBox txtExpectPrice 
         Height          =   315
         Left            =   9000
         TabIndex        =   11
         Top             =   180
         Width           =   1845
         _ExtentX        =   3254
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   16777215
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
         DisableBorderColor=   192
      End
      Begin EMS.SmartTextBox txtProcureReason 
         Height          =   315
         Left            =   1020
         TabIndex        =   12
         Top             =   555
         Width           =   3510
         _ExtentX        =   6191
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   16777215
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
         DisableBorderColor=   12632256
      End
      Begin EMS.SmartTextBox txtRefF20 
         Height          =   315
         Left            =   5415
         TabIndex        =   156
         TabStop         =   0   'False
         Top             =   195
         Width           =   1995
         _ExtentX        =   3519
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
      Begin VB.Label lblFinishDate 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ให้แล้วเสร็จภายใน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   7560
         TabIndex        =   161
         Top             =   555
         Width           =   1365
      End
      Begin VB.Label lblExpectPrice 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วงเงินที่จะซื้อ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   7740
         TabIndex        =   160
         Top             =   180
         Width           =   1200
      End
      Begin VB.Label lblProcureReason 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "เนื่องจาก"
         Height          =   195
         Left            =   300
         TabIndex        =   159
         Top             =   550
         Width           =   630
      End
      Begin VB.Label lblProcure 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "โดยวิธี"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   195
         TabIndex        =   158
         Top             =   180
         Width           =   735
      End
      Begin VB.Label lblRefF20 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "อ้างถึง"
         Height          =   195
         Left            =   4695
         TabIndex        =   157
         Top             =   195
         Width           =   450
      End
      Begin VB.Label lblExpectPrice_2 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "บาท"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   10950
         TabIndex        =   173
         Top             =   180
         Width           =   315
      End
   End
   Begin VB.CommandButton btnPrint_2 
      Caption         =   "พิมพ์ใบแนบ"
      Height          =   371
      Left            =   7140
      TabIndex        =   125
      Top             =   6690
      Width           =   1335
   End
   Begin VB.CommandButton btnReqReserved 
      Caption         =   "ส่งกันงบฯ"
      Height          =   371
      Left            =   5730
      TabIndex        =   123
      Top             =   6690
      Width           =   1350
   End
   Begin VB.CommandButton btnSearch 
      Caption         =   "ค้นหา"
      Height          =   371
      Left            =   3450
      TabIndex        =   121
      Top             =   6690
      Width           =   1100
   End
   Begin VB.CommandButton btnSave 
      Caption         =   "บันทึก"
      Height          =   371
      Left            =   9450
      TabIndex        =   127
      Top             =   6690
      Width           =   1100
   End
   Begin VB.CommandButton btnDelete 
      Caption         =   "ลบ"
      Height          =   371
      Left            =   2310
      TabIndex        =   120
      Top             =   6690
      Width           =   1100
   End
   Begin VB.CommandButton btnEdit 
      Caption         =   "แก้ไข"
      Height          =   371
      Left            =   1170
      TabIndex        =   119
      Top             =   6690
      Width           =   1100
   End
   Begin VB.CommandButton btnAdd 
      Caption         =   "เพิ่ม"
      Height          =   371
      Left            =   30
      TabIndex        =   118
      Top             =   6690
      Width           =   1100
   End
   Begin VB.CommandButton btnExit 
      Caption         =   "ออก"
      Height          =   371
      Left            =   10590
      TabIndex        =   128
      Top             =   6690
      Width           =   1100
   End
   Begin VB.CommandButton btnCancel 
      Caption         =   "ยกเลิก"
      Height          =   371
      Left            =   10590
      TabIndex        =   129
      Top             =   6690
      Width           =   1100
   End
   Begin VB.CommandButton btnPrint 
      Caption         =   "พิมพ์"
      Height          =   371
      Left            =   4590
      TabIndex        =   122
      Top             =   6690
      Visible         =   0   'False
      Width           =   1100
   End
   Begin VB.CommandButton btnCancelReqReserved 
      Caption         =   "ยกเลิกส่งกันงบฯ"
      Height          =   371
      Left            =   5730
      TabIndex        =   124
      Top             =   6690
      Width           =   1350
   End
   Begin VB.Frame fraTab2 
      BackColor       =   &H00E8EFE0&
      Height          =   4608
      Left            =   150
      TabIndex        =   162
      Top             =   7080
      Width           =   11415
      Begin VB.Frame fraTab2_Name 
         BackColor       =   &H00E8EFE0&
         Caption         =   "ผู้ลงนาม"
         Height          =   1785
         Left            =   180
         TabIndex        =   217
         Top             =   180
         Width           =   11145
         Begin VB.CommandButton btnDate_Tab2 
            Height          =   315
            Index           =   3
            Left            =   10500
            Style           =   1  'Graphical
            TabIndex        =   60
            Top             =   1335
            Width           =   375
         End
         Begin VB.CommandButton btnDate_Tab2 
            Height          =   315
            Index           =   2
            Left            =   10500
            Style           =   1  'Graphical
            TabIndex        =   56
            Top             =   990
            Width           =   375
         End
         Begin VB.CommandButton btnDate_Tab2 
            Height          =   315
            Index           =   1
            Left            =   10500
            Style           =   1  'Graphical
            TabIndex        =   52
            Top             =   650
            Width           =   375
         End
         Begin VB.CommandButton btnDate_Tab2 
            Height          =   315
            Index           =   0
            Left            =   10500
            Style           =   1  'Graphical
            TabIndex        =   48
            Top             =   300
            Width           =   375
         End
         Begin EMS.ComboSelect cboName_Tab2 
            Height          =   315
            Index           =   1
            Left            =   450
            TabIndex        =   49
            Top             =   645
            Width           =   3285
            _ExtentX        =   5794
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
         End
         Begin EMS.ComboSelect cboName_Tab2 
            Height          =   315
            Index           =   2
            Left            =   450
            TabIndex        =   53
            Top             =   990
            Width           =   3285
            _ExtentX        =   5794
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
         End
         Begin EMS.ComboSelect cboName_Tab2 
            Height          =   315
            Index           =   0
            Left            =   450
            TabIndex        =   45
            Top             =   300
            Width           =   3285
            _ExtentX        =   5794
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
         End
         Begin EMS.ComboSelect cboName_Tab2 
            Height          =   315
            Index           =   3
            Left            =   450
            TabIndex        =   57
            Top             =   1335
            Width           =   3285
            _ExtentX        =   5794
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
         End
         Begin EMS.SmartTextBox txtName_Tab2 
            Height          =   315
            Index           =   2
            Left            =   4620
            TabIndex        =   54
            Top             =   990
            Width           =   3105
            _ExtentX        =   5477
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            MaxLength       =   100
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
            DisableBorderColor=   12632256
         End
         Begin EMS.SmartTextBox txtName_Tab2 
            Height          =   315
            Index           =   3
            Left            =   4620
            TabIndex        =   58
            Top             =   1335
            Width           =   3105
            _ExtentX        =   5477
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            MaxLength       =   100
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
            DisableBorderColor=   12632256
         End
         Begin MSMask.MaskEdBox mskDate_Tab2 
            Height          =   315
            Index           =   0
            Left            =   9360
            TabIndex        =   47
            Top             =   300
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtName_Tab2 
            Height          =   315
            Index           =   1
            Left            =   4620
            TabIndex        =   50
            Top             =   640
            Width           =   3105
            _ExtentX        =   5477
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            MaxLength       =   100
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
            DisableBorderColor=   12632256
         End
         Begin MSMask.MaskEdBox mskDate_Tab2 
            Height          =   315
            Index           =   1
            Left            =   9360
            TabIndex        =   51
            Top             =   645
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate_Tab2 
            Height          =   315
            Index           =   2
            Left            =   9360
            TabIndex        =   55
            Top             =   990
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate_Tab2 
            Height          =   315
            Index           =   3
            Left            =   9360
            TabIndex        =   59
            Top             =   1335
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtName_Tab2 
            Height          =   315
            Index           =   0
            Left            =   4620
            TabIndex        =   46
            Top             =   300
            Width           =   3105
            _ExtentX        =   5477
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            MaxLength       =   100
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
            DisableBorderColor=   12632256
         End
         Begin VB.Label lblName_Tab2_3 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้อนุมัติ"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   3
            Left            =   7815
            TabIndex        =   218
            Top             =   1335
            Width           =   1125
         End
         Begin VB.Label lblName_Tab2_3 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ตรวจสอบ"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   2
            Left            =   7815
            TabIndex        =   219
            Top             =   990
            Width           =   1035
         End
         Begin VB.Label lblName_Tab2_3 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ควบคุมงบประมาณ"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   1
            Left            =   7815
            TabIndex        =   220
            Top             =   645
            Width           =   1395
         End
         Begin VB.Label lblName_Tab2_3 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ขออนุมัติ"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   0
            Left            =   7815
            TabIndex        =   221
            Top             =   300
            Width           =   1005
         End
         Begin VB.Label lblName_Tab2_1 
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "4"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   3
            Left            =   240
            TabIndex        =   222
            Top             =   1335
            Width           =   135
         End
         Begin VB.Label lblName_Tab2_1 
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "3"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   2
            Left            =   255
            TabIndex        =   223
            Top             =   990
            Width           =   135
         End
         Begin VB.Label lblName_Tab2_1 
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "2"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   1
            Left            =   255
            TabIndex        =   224
            Top             =   645
            Width           =   135
         End
         Begin VB.Label lblName_Tab2_1 
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "1"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   0
            Left            =   255
            TabIndex        =   229
            Top             =   300
            Width           =   135
         End
         Begin VB.Label lblName_Tab2_2 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   3
            Left            =   3915
            TabIndex        =   228
            Top             =   1335
            Width           =   615
         End
         Begin VB.Label lblName_Tab2_2 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   2
            Left            =   3915
            TabIndex        =   227
            Top             =   990
            Width           =   615
         End
         Begin VB.Label lblName_Tab2_2 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   1
            Left            =   3915
            TabIndex        =   226
            Top             =   645
            Width           =   615
         End
         Begin VB.Label lblName_Tab2_2 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   0
            Left            =   3915
            TabIndex        =   225
            Top             =   300
            Width           =   615
         End
      End
      Begin VB.Frame fraTab2_Remark 
         BackColor       =   &H00E8EFE0&
         Caption         =   "หมายเหตุ"
         Height          =   2385
         Left            =   180
         TabIndex        =   174
         Top             =   1980
         Width           =   11145
         Begin EMS.SmartTextBox txtRemark_Tab2 
            Height          =   315
            Index           =   3
            Left            =   450
            TabIndex        =   64
            Top             =   1380
            Width           =   10500
            _ExtentX        =   18521
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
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
            DisableBorderColor=   12632256
         End
         Begin EMS.SmartTextBox txtRemark_Tab2 
            Height          =   315
            Index           =   2
            Left            =   450
            TabIndex        =   63
            Top             =   1020
            Width           =   10500
            _ExtentX        =   18521
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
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
            DisableBorderColor=   12632256
         End
         Begin EMS.SmartTextBox txtRemark_Tab2 
            Height          =   315
            Index           =   1
            Left            =   450
            TabIndex        =   62
            Top             =   660
            Width           =   10500
            _ExtentX        =   18521
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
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
            DisableBorderColor=   12632256
         End
         Begin EMS.SmartTextBox txtRemark_Tab2 
            Height          =   315
            Index           =   0
            Left            =   450
            TabIndex        =   61
            Top             =   300
            Width           =   10500
            _ExtentX        =   18521
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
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
            DisableBorderColor=   12632256
         End
         Begin EMS.SmartTextBox txtRemark_Tab2 
            Height          =   315
            Index           =   4
            Left            =   450
            TabIndex        =   65
            Top             =   1740
            Width           =   10500
            _ExtentX        =   18521
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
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
            DisableBorderColor=   12632256
         End
         Begin VB.Label lblRemark_Tab2 
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "5"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   4
            Left            =   240
            TabIndex        =   233
            Top             =   1740
            Width           =   135
         End
         Begin VB.Label lblRemark_Tab2 
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "4"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   3
            Left            =   240
            TabIndex        =   232
            Top             =   1380
            Width           =   135
         End
         Begin VB.Label lblRemark_Tab2 
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "3"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   2
            Left            =   240
            TabIndex        =   231
            Top             =   1020
            Width           =   135
         End
         Begin VB.Label lblRemark_Tab2 
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "2"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   1
            Left            =   240
            TabIndex        =   230
            Top             =   660
            Width           =   135
         End
         Begin VB.Label lblRemark_Tab2 
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "1"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   0
            Left            =   240
            TabIndex        =   175
            Top             =   360
            Width           =   135
         End
      End
   End
   Begin VB.Frame fraMain 
      BackColor       =   &H00FFFFFF&
      Height          =   6735
      Left            =   30
      TabIndex        =   130
      Top             =   -60
      Width           =   11655
      Begin VB.CommandButton btnDate_header 
         Height          =   315
         Left            =   6360
         Style           =   1  'Graphical
         TabIndex        =   3
         Top             =   200
         Width           =   375
      End
      Begin VB.CommandButton btnF101_No 
         Caption         =   "..."
         Height          =   315
         Left            =   4290
         TabIndex        =   1
         Top             =   200
         Width           =   375
      End
      Begin EMS.ComboSelect cboVAT 
         Height          =   315
         Left            =   1710
         TabIndex        =   7
         Top             =   930
         Width           =   2805
         _ExtentX        =   4948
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
      End
      Begin MSMask.MaskEdBox mskDate_header 
         Height          =   315
         Left            =   5220
         TabIndex        =   2
         Top             =   200
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtReason 
         Height          =   315
         Left            =   8595
         TabIndex        =   6
         Top             =   570
         Width           =   2940
         _ExtentX        =   5186
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   16777215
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
         DisableBorderColor=   12632256
      End
      Begin EMS.SmartTextBox txtInform 
         Height          =   315
         Left            =   7260
         TabIndex        =   4
         Top             =   200
         Width           =   4275
         _ExtentX        =   7541
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   16777215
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
         DisableBorderColor=   12632256
      End
      Begin EMS.SmartTextBox txtSubject 
         Height          =   315
         Left            =   1710
         TabIndex        =   5
         Top             =   570
         Width           =   5000
         _ExtentX        =   8811
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   16777215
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
         DisableBorderColor=   12632256
      End
      Begin EMS.SmartTextBox txtF101_No 
         Height          =   315
         Left            =   1710
         TabIndex        =   0
         Top             =   200
         Width           =   2535
         _ExtentX        =   4471
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   16777215
         DisableForeColor=   0
         MaxValue        =   0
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
         DisableBorderColor=   12632256
      End
      Begin EMS.SmartTextBox txtUpdateDateTime 
         Height          =   315
         Left            =   9270
         TabIndex        =   135
         TabStop         =   0   'False
         Top             =   6300
         Width           =   2220
         _ExtentX        =   3916
         _ExtentY        =   556
         BackColor       =   14936298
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
      Begin EMS.SmartTextBox txtUpdateUser 
         Height          =   315
         Left            =   6225
         TabIndex        =   136
         TabStop         =   0   'False
         Top             =   6300
         Width           =   2040
         _ExtentX        =   3598
         _ExtentY        =   556
         BackColor       =   14936298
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
      Begin EMS.SmartTextBox txtCreateDateTime 
         Height          =   315
         Left            =   3255
         TabIndex        =   137
         TabStop         =   0   'False
         Top             =   6300
         Width           =   2220
         _ExtentX        =   3916
         _ExtentY        =   556
         BackColor       =   14936298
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
      Begin EMS.SmartTextBox txtCreateUser 
         Height          =   315
         Left            =   585
         TabIndex        =   138
         TabStop         =   0   'False
         Top             =   6300
         Width           =   1905
         _ExtentX        =   3360
         _ExtentY        =   556
         BackColor       =   14936298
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
      Begin EMS.SmartTextBox txtVAT 
         Height          =   315
         Left            =   4560
         TabIndex        =   8
         Top             =   930
         Width           =   330
         _ExtentX        =   582
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   16777215
         DisableForeColor=   0
         InputStyle      =   1
         MaxValue        =   0
         MaxLength       =   2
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
      Begin VB.Frame fraTab1_Grd 
         BackColor       =   &H00BCF9FE&
         Caption         =   "รายการสิ่งของ"
         Height          =   3640
         Left            =   120
         TabIndex        =   143
         Top             =   2550
         Width           =   11415
         Begin VB.CommandButton btnEditDetail 
            Caption         =   "แก้ไขรายการ"
            Height          =   315
            Left            =   9870
            TabIndex        =   17
            Top             =   3195
            Width           =   1440
         End
         Begin GridEX20.GridEX grdData 
            Height          =   2085
            Left            =   30
            TabIndex        =   15
            Top             =   255
            Width           =   11295
            _ExtentX        =   19923
            _ExtentY        =   3678
            Version         =   "2.0"
            BoundColumnIndex=   ""
            ReplaceColumnIndex=   ""
            EmptyRows       =   -1  'True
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
            FormatStylesCount=   7
            FormatStyle(1)  =   "frmEMSSB03.frx":0728
            FormatStyle(2)  =   "frmEMSSB03.frx":0884
            FormatStyle(3)  =   "frmEMSSB03.frx":0934
            FormatStyle(4)  =   "frmEMSSB03.frx":09E8
            FormatStyle(5)  =   "frmEMSSB03.frx":0AC0
            FormatStyle(6)  =   "frmEMSSB03.frx":0B78
            FormatStyle(7)  =   "frmEMSSB03.frx":0C58
            ImageCount      =   0
            PrinterProperties=   "frmEMSSB03.frx":0C78
         End
         Begin EMS.SmartTextBox txtTotQuotationPrice 
            Height          =   315
            Left            =   9870
            TabIndex        =   144
            TabStop         =   0   'False
            Top             =   2445
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            InputStyle      =   3
            MaxValue        =   9999999
            MaxLength       =   30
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
         Begin EMS.SmartTextBox txtAssEqName 
            Height          =   315
            Left            =   2160
            TabIndex        =   147
            TabStop         =   0   'False
            Top             =   2820
            Width           =   2805
            _ExtentX        =   4948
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
         Begin EMS.SmartTextBox txtAssEqCode 
            Height          =   315
            Left            =   1560
            TabIndex        =   148
            TabStop         =   0   'False
            Top             =   2820
            Width           =   570
            _ExtentX        =   1005
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
            MaxValue        =   9999999
            MaxLength       =   12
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
         Begin EMS.SmartTextBox txtTotAmtNoVat 
            Height          =   315
            Left            =   6780
            TabIndex        =   153
            TabStop         =   0   'False
            Top             =   2445
            Width           =   1500
            _ExtentX        =   2646
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            InputStyle      =   3
            MaxValue        =   9999999
            MaxLength       =   30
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
         Begin EMS.SmartTextBox txtQutPrice 
            Height          =   315
            Left            =   6780
            TabIndex        =   16
            Top             =   3195
            Width           =   1500
            _ExtentX        =   2646
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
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
            DisableBorderColor=   12632256
         End
         Begin EMS.SmartTextBox txtSumQutPrice 
            Height          =   315
            Left            =   8325
            TabIndex        =   166
            TabStop         =   0   'False
            Top             =   3195
            Width           =   1500
            _ExtentX        =   2646
            _ExtentY        =   556
            Alignment       =   1
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            InputStyle      =   3
            MaxValue        =   9999999
            MaxLength       =   30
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
         Begin EMS.SmartTextBox txtQuantity 
            Height          =   315
            Left            =   6780
            TabIndex        =   167
            TabStop         =   0   'False
            Top             =   2820
            Width           =   1500
            _ExtentX        =   2646
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
            InputStyle      =   1
            MaxValue        =   999999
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
         Begin EMS.SmartTextBox txtOrderDetail 
            Height          =   315
            Left            =   1560
            TabIndex        =   170
            TabStop         =   0   'False
            Top             =   2445
            Width           =   3405
            _ExtentX        =   6006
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
         Begin EMS.SmartTextBox txtUnit_name 
            Height          =   315
            Left            =   8805
            TabIndex        =   171
            TabStop         =   0   'False
            Top             =   2820
            Width           =   1020
            _ExtentX        =   1799
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
            InputStyle      =   1
            MaxValue        =   999999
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
         Begin EMS.SmartTextBox txtAssetTypeName 
            Height          =   315
            Left            =   2160
            TabIndex        =   213
            TabStop         =   0   'False
            Top             =   3195
            Width           =   2805
            _ExtentX        =   4948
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
         Begin EMS.SmartTextBox txtAssetTypeCode 
            Height          =   315
            Left            =   1560
            TabIndex        =   214
            TabStop         =   0   'False
            Top             =   3195
            Width           =   570
            _ExtentX        =   1005
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
            MaxValue        =   9999999
            MaxLength       =   12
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
         Begin VB.Label lblAsset 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสครุภัณฑ์สำนักงาน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   30
            TabIndex        =   216
            Top             =   2820
            Width           =   1500
         End
         Begin VB.Label lblAssetType 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสประเภทครุภัณฑ์"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   0
            TabIndex        =   215
            Top             =   3195
            Width           =   1500
         End
         Begin VB.Label lblUnit_name 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "หน่วย"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   8265
            TabIndex        =   172
            Top             =   2820
            Width           =   495
         End
         Begin VB.Label lblOrderDetail 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00000000&
            BackStyle       =   0  'Transparent
            Caption         =   "รายการสิ่งของ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   240
            TabIndex        =   169
            Top             =   2445
            Width           =   1260
         End
         Begin VB.Label lblQuantity 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6105
            TabIndex        =   168
            Top             =   2820
            Width           =   615
         End
         Begin VB.Label lblQutPrice 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ราคาที่สืบทราบ หน่วยละ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   4800
            TabIndex        =   165
            Top             =   3195
            Width           =   1935
         End
         Begin VB.Label lblTotalAmtNoVat 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ราคาสินค้า"
            Height          =   195
            Left            =   5685
            TabIndex        =   154
            Top             =   2445
            Width           =   1035
         End
         Begin VB.Label lblEq 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสเครื่องจักรกล"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   315
            TabIndex        =   149
            Top             =   2820
            Width           =   1215
         End
         Begin VB.Label lblTotQuotationPrice 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รวมเป็นเงิน"
            Height          =   195
            Left            =   8850
            TabIndex        =   145
            Top             =   2445
            Width           =   945
         End
      End
      Begin VB.Label lblVat_2 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "%"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   4965
         TabIndex        =   152
         Top             =   1020
         Width           =   165
      End
      Begin VB.Label lblVat 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ภาษี"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1290
         TabIndex        =   151
         Top             =   930
         Width           =   345
      End
      Begin VB.Label lblReqStatus 
         BackColor       =   &H00FFFFFF&
         Caption         =   "สถานะ - "
         ForeColor       =   &H000000FF&
         Height          =   375
         Left            =   8595
         TabIndex        =   150
         Top             =   1000
         Width           =   2895
      End
      Begin VB.Label lblDate_header 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "วันที่"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   4740
         TabIndex        =   146
         Top             =   195
         Width           =   435
      End
      Begin VB.Label lblCreateUser 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้สร้าง"
         Height          =   375
         Left            =   120
         TabIndex        =   142
         Top             =   6300
         Width           =   855
      End
      Begin VB.Label lblCreateDateTime 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่สร้าง"
         Height          =   375
         Left            =   2535
         TabIndex        =   141
         Top             =   6300
         Width           =   735
      End
      Begin VB.Label lblUpdateDateTime 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ปรับปรุง"
         Height          =   375
         Left            =   8340
         TabIndex        =   140
         Top             =   6300
         Width           =   1095
      End
      Begin VB.Label lblUpdateUser 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้ปรับปรุง"
         Height          =   375
         Left            =   5520
         TabIndex        =   139
         Top             =   6300
         Width           =   855
      End
      Begin VB.Label lblReason 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "เหตุผลที่ขออนุมัติซื้อ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   6735
         TabIndex        =   134
         Top             =   570
         Width           =   1815
      End
      Begin VB.Label lblInform 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "เรียน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   6840
         TabIndex        =   133
         Top             =   200
         Width           =   375
      End
      Begin VB.Label lblSubject 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "เรื่อง ขออนุมัติซื้อ"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   150
         TabIndex        =   132
         Top             =   570
         Width           =   1515
      End
      Begin VB.Label lblF101 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ใบขอซื้อ (พ.1-01) เลขที่"
         ForeColor       =   &H000000FF&
         Height          =   255
         Left            =   60
         TabIndex        =   131
         Top             =   200
         Width           =   1605
      End
   End
End
Attribute VB_Name = "frmEMSSB03"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public Event UnloadForm()

Private Const MODULE_NAME = "frmEMSSB03"
Private Const FORM_TITLE = "จัดทำใบจัดซื้อภายในศูนย์เครื่องจักรกล (พ.1-01)"
Private Const Form_TITLE_S = "จัดทำใบจัดจ้างภายในศูนย์เครื่องจักรกล (พ.1-01)"
Private Const SCREEN_ID = "EMSSB03"
Private mSCREEN_NO As String
Private mLock As clsLockUI

Private Const TAB_1_MAIN As String = "รายการสิ่งของ"
Private Const TAB_2_NAME_REMARK As String = "ผู้ลงนาม/หมายเหตุ"
Private Const TAB_3_EXAM_ASSESS As String = "คณะกรรมการ"
Private Const TAB_4_RECIEVE_COMMIT As String = "จนท. รับซองฯ/กรรมการเปิดซองฯ"
Private Const TAB_5_TENDERS As String = "คณะกรรมการประกวดราคา"

Private Const REQ_STATUS_LABEL As String = "สถานะ - "

Private f101_service As clsF101_DAO
Private f101_data As clsF101_DTO

Private mCArray As CgrdArray
Private mCArray_F20 As CgrdArray
Private mCGridEx As CGridEX

Private mCArrayFL As CgrdArray
Private mCArrayFR As CgrdArray

Private FormMode As Enum_ScrMode
Private FormModeDetailS As Enum_ScrMode

Private currTopPos As Double
Private currLeftPos As Double
Private blnVisFrame() As Boolean

Private mFinishDateLeft As Double

Private Enum TABFORM
   MAIN_TAB = 0
   NAME_REMARK
   EXAM_ASSESS
   RECIEVE_COMMIT
   TENDERS
   COUNT_TAB
End Enum

Private Enum TAB2_N
   PROPOSE = 0
   BUDGET_CONTROL
   AUDITPOS
   APPROVES
   COUNT_TAB2N
End Enum

Private Enum TAB2_R
   REMARK_1 = 0
   REMARK_2
   REMARK_3
   REMARK_4
   REMARK_5
   COUNT_TAB2R
End Enum

Private Enum TAB3_A
   ASSESS_HEAD = 0
   ASSESS1
   ASSESS2
   COUNT_TAB3A
End Enum

Private Enum TAB3_E
   EXAMINE1 = 0
   EXAMINE2
   EXAMINE3
   EXAMINE4
   EXAMINE5
   COUNT_TAB3E
End Enum

Private Enum TAB4_C
   COMMIT_HEAD = 0
   COMMITTEE1
   COMMITTEE2
   COUNT_TAB4C
End Enum

Private Enum TAB4_R
   RECIEVE_CASE1 = 0
   RECIEVE_CASE2
   COUNT_TAB4R
End Enum

Private Enum TAB5
   TENDER1 = 0
   TENDER2
   TENDER3
   TENDER4
   TENDER5
   TENDER6
   TENDER7
   COUNT_TAB5
End Enum

Private Enum GRID_DATA
   COL_NO = 0
   COL_QUANTITY
   COL_UNIT_NAME
   COL_GRID_ORDER_DETAIL
   COL_LAST_PRICE_DATE
   COL_LAST_PRICE_GRID
   COL_QUOTATION_PRICE
   COL_TOT_QUOTATION_PRICE
   COL_F101_ORDER_NO
   COL_ORDER_DETAIL
   COL_UNIT_ID
   COL_UNIT_CODE
   COL_LAST_PRICE
   COL_LAST_PRICE_NOVAT
   COL_COUNT
End Enum

Private Enum GRID_DATA_S
   COL_NO = 0
   COL_QUANTITY
   COL_UNIT
   COL_OFF_EQ_NO
   COL_SERVICE_DESC
   COL_LAST_PRICE_DATE
   COL_LAST_PRICE_GRID
   COL_QUOTATION_PRICE
   COL_TOT_QUOTATION_PRICE
   COL_REMARK
   'hide
   COL_F101_S_ID
   COL_F101_ORDER_NO
   COL_LAST_PRICE
   COL_LAST_PRICE_NOVAT
   COL_F409_ID
   COL_F409_NO
   COL_F409_D_ID
   COL_OFF_EQ_ID
   COL_COUNT
End Enum

Private Enum GRID_DATA_E
   COL_F101_D_ID = GRID_DATA.COL_COUNT
   COL_EQ_TYPE_CODE
   COL_EQ_TYPE_NAME
   COL_COUNT
End Enum

Private Enum GRID_DATA_P
   COL_F101_P_ID = GRID_DATA.COL_COUNT
   COL_OFF_EQ_TYPE_CODE
   COL_OFF_EQ_TYPE_NAME
   COL_ASSET_OFF_EQ_ID
   COL_ASSET_OFF_EQ_CODE
   COL_ASSET_OFF_EQ_NAME
   COL_COUNT
End Enum

Private Enum RESERVE_SERVICE_OPTION
   REQ_RESERVE = 1
   CANCEL_RESERVE
End Enum

Private Enum SERVICE_TYPE_S
   SERVICE_TYPE_S_R = 0
   SERVICE_TYPE_S_O
End Enum

Private Sub CalculateWithVatType()
   On Error GoTo errHandle
  
   Dim i As Long
   Dim quantity As Long
   
   Dim totPriceAmtNoVat As Double
   Dim totPriceAmt As Double
   Dim totVatAmt As Double
   
   Dim priceAmtNoVat As Double
   Dim priceAmt As Double
   
   Dim vatRate As Double
   
   Dim HaveData As Boolean
   
   vatRate = val(txtVat.Text)
   
   Select Case gCurrAppPartType
      Case gAppType.App_Part_Type_E, gAppType.App_Part_Type_P
         For i = 1 To mCArray.ItemCount
            If mCArray.data(i, GRID_DATA.COL_TOT_QUOTATION_PRICE) <> "" Then HaveData = True
            
            quantity = val(UnFormat_Number(mCArray.data(i, GRID_DATA.COL_QUANTITY)))
            priceAmt = val(UnFormat_Number(mCArray.data(i, GRID_DATA.COL_QUOTATION_PRICE)))
            priceAmtNoVat = priceAmt
            
            Select Case cboVAT.ValueStr
               Case gVatType.IncVat
                  priceAmtNoVat = Round(((priceAmt * 100) / (100 + vatRate)), 2)

               Case gVatType.ExcVat
                  priceAmt = Round((priceAmt * (100 + vatRate)) / 100, 2)
            End Select
            
            totPriceAmtNoVat = totPriceAmtNoVat + (priceAmtNoVat * quantity)
            totPriceAmt = totPriceAmt + (priceAmt * quantity)
            totVatAmt = totVatAmt + (priceAmt - priceAmtNoVat) * quantity
         Next

         f101_data.SET_VAT_AMT = Round(totVatAmt, 2)
         
         txtTotAmtNoVat.Text = IIf(HaveData, Format_Number(totPriceAmtNoVat), "")
         txtTotQuotationPrice.Text = IIf(HaveData, Format_Number(totPriceAmt), "")
      
      Case gAppType.App_Part_Type_S
         For i = 1 To mCArray.ItemCount
            If mCArray.data(i, GRID_DATA_S.COL_TOT_QUOTATION_PRICE) <> "" Then HaveData = True
            
            quantity = val(UnFormat_Number(mCArray.data(i, GRID_DATA_S.COL_QUANTITY)))
            priceAmt = val(UnFormat_Number(mCArray.data(i, GRID_DATA_S.COL_QUOTATION_PRICE)))
            priceAmtNoVat = priceAmt
            
            Select Case cboVAT.ValueStr
               Case gVatType.IncVat
                  priceAmtNoVat = Round(((priceAmt * 100) / (100 + vatRate)), 2)

               Case gVatType.ExcVat
                  priceAmt = Round((priceAmt * (100 + vatRate)) / 100, 2)
            End Select
            
            totPriceAmtNoVat = totPriceAmtNoVat + (priceAmtNoVat * quantity)
            totPriceAmt = totPriceAmt + (priceAmt * quantity)
            totVatAmt = totVatAmt + (priceAmt - priceAmtNoVat) * quantity
         Next

         f101_data.SET_VAT_AMT = Round(totVatAmt, 2)
         
         txtTotAmtNoVatS.Text = IIf(HaveData, Format_Number(totPriceAmtNoVat), "")
         txtTotQuotationPriceS.Text = IIf(HaveData, Format_Number(totPriceAmt), "")
   End Select

BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CalculateWithVatType")
   Err.Raise gErrhandler.LastErrNo, "CalculateWithVatType", gErrhandler.LastErrMsg
End Sub

Private Sub ProcureMethod_OnChange()
On Error GoTo errHandle
   
   chkReqBgStep.value = vbUnchecked
   Select Case cboProcure.listindex
      Case 1
         chkReqBgStep.Visible = True
      Case Else
         chkReqBgStep.Visible = False
   End Select
   
BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ProcureMethod_OnChange")
   Err.Raise gErrhandler.LastErrNo, "ProcureMethod_OnChange", gErrhandler.LastErrMsg
End Sub

Private Sub btnPrint_Click()
   On Error GoTo errHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim frmPrev As frmPreview
   Dim clsRpt As clsRepEMSFB02
   
   Set frmPrev = New frmPreview
   Set clsRpt = New clsRepEMSFB02
   
   Call Load(frmPrev)
   
   clsRpt.SET_VSP = frmPrev.mSVSP
   clsRpt.SET_F101_ID = f101_data.GET_F101_ID
   
   If Not clsRpt.Preview Then GoTo BEFORE_EXIT

   Call Openform_Child(frmPrev, frmMain.hWnd, True)
   
BEFORE_EXIT:
   If Not frmPrev Is Nothing Then Set frmPrev = Nothing
   If Not clsRpt Is Nothing Then Set clsRpt = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "btnPrint_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub btnPrint_2_Click()
   On Error GoTo errHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim frmPrev As frmPreview
   Dim clsRpt As clsRepEMSFB03
   
   Set frmPrev = New frmPreview
   Set clsRpt = New clsRepEMSFB03
   
   Call Load(frmPrev)
   
   clsRpt.SET_VSP = frmPrev.mSVSP
   clsRpt.SET_F101_ID = f101_data.GET_F101_ID
         
   If Not clsRpt.ShowData Then GoTo BEFORE_EXIT
   
   Call Openform_Child(frmPrev, frmMain.hWnd, True)

BEFORE_EXIT:
   If Not frmPrev Is Nothing Then Set frmPrev = Nothing
   If Not clsRpt Is Nothing Then Set clsRpt = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "btnPrint_2_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboDayS_Click()
   On Error GoTo errHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call SetDaySEnabled

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboDayS_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboProcureS_Click()
   On Error GoTo errHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call SetTabOption
   Call SetPriorityLabel
   Call SetComboExamineOption

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboProcureS_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAdd_List_Click()
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If optServiceType(SERVICE_TYPE_S.SERVICE_TYPE_S_R).value Then
      If mCArray.ItemCount < 1 Then
         Call GetResMsg(0, GetMsg(Reguire_OptionButton, "ใบบันทึกงานซ่อม ก่อนดำเนินการทำเอกสารการจัดจ้าง"), , vbExclamation, MSG_TITLE_INFORMATION)
         mLock.UnlockUI
         btnF20.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   Call ClearSDetail(optServiceType(SERVICE_TYPE_S.SERVICE_TYPE_S_R).value)
   Call SetFocusControl(txtRepairDesc)
   FormModeDetailS = Add
   Call SetFormModeDetailS(FormModeDetailS)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_List_Detail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancel_List_Click()
   On Error GoTo errHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If mCArray.ItemCount < 1 Then
      Call ClearSDetail
   Else
      Call SetGrdUI(grdDataS.row)
      Call CalculateWithVatType
   End If
   
   FormModeDetailS = Ready
   Call SetFormModeDetailS(FormModeDetailS)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_List_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDel_List_Click()
   On Error GoTo errHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim iRow As Long

   If optServiceType(SERVICE_TYPE_S.SERVICE_TYPE_S_R).value Then
      Dim i As Long
      Dim count As Long
      Dim tmpEqId As String
      tmpEqId = mCArray.data(grdDataS.row, GRID_DATA_S.COL_OFF_EQ_ID)
      count = 0
      For i = 1 To mCArray.ItemCount
         If tmpEqId = mCArray.data(i, GRID_DATA_S.COL_OFF_EQ_ID) Then
            count = count + 1
         End If
      Next
      If count <= 1 Then
         Call GetResMsg(0, GetMsg(Delete_Data_Fail, "ต้องมีรายการข้อมูล อย่างน้อย 1 รายการ "), , vbExclamation, MSG_TITLE_INFORMATION)
         GoTo BEFORE_EXIT
      End If
   End If
   mCArray.Remove grdDataS.rowIndex(grdDataS.row)
   
   If mCArray.ItemCount > 0 Then
      iRow = grdDataS.row
      Call SetOrderSeqGrid_PTypeS
      mCGridEx.Rebind
      grdDataS.row = iRow
      Call SetGrdUI(grdDataS.row)
      Call CalculateWithVatType
   Else
      mCGridEx.Rebind
   End If
   
   If mCArray.ItemCount < 1 Then Call ClearSDetail(optServiceType(0).value)
   
   FormModeDetailS = Ready
   Call SetFormModeDetailS(FormModeDetailS)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDel_List_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetOrderSeqGrid_PTypeS()
   On Error GoTo errHandle
   Dim i As Long

   For i = 1 To mCArray.ItemCount
      mCArray.data(i, GRID_DATA_S.COL_NO) = i
   Next
   
BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetOrderSeqGrid_PTypeS")
   Err.Raise gErrhandler.LastErrNo, "ListOrderSeq", gErrhandler.LastErrMsg
End Sub

Private Sub cmdEdit_List_Click()
   On Error GoTo errHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not ValidateDetailS Then GoTo BEFORE_EXIT
   
   Call ModifyGridData
   Call CalculateWithVatType
   
   FormModeDetailS = Ready
   Call SetFormModeDetailS(FormModeDetailS)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_List_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdFinishDateS_Fr_Click()
   On Error GoTo errHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClickCalendar(mskFinishDateS_Fr)
   Call SetFocusControl(mskFinishDateS_Fr)
   Call CalculateDate
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFinishDateS_Fr_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdFinishDateS_To_Click()
   On Error GoTo errHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClickCalendar(mskFinishDateS_To)
   Call SetFocusControl(mskFinishDateS_To)
   Call CalculateDate
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFinishDateS_To_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdRefSDay_Click()
   On Error GoTo errHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClickCalendar(mskRefSDay)
   Call SetFocusControl(mskRefSDay)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdRefSDay_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSave_List_Click()
   On Error GoTo errHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not ValidateDetailS Then GoTo BEFORE_EXIT
   If Not ModifyGridData(grdData.row) Then GoTo BEFORE_EXIT
   Call CalculateWithVatType
   Call ClearSDetail(optServiceType(SERVICE_TYPE_S.SERVICE_TYPE_S_R).value)
   
   FormModeDetailS = Add
   Call SetFormModeDetailS(FormModeDetailS)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSave_List_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Activate()
   On Error GoTo errHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
    
   frmMain.cStatusBar1.FormNo = mSCREEN_NO
   Select Case gCurrAppPartType
    
      Case gAppType.App_Part_Type_S
         frmMain.lblScreenName.Caption = Form_TITLE_S
      Case Else
         frmMain.lblScreenName.Caption = FORM_TITLE
   End Select
    
   Call Refresh_Tab_Control(Me)
    
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
   On Error GoTo errHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
    
   mSCREEN_NO = Format_ScreenNo(SCREEN_ID, gCurrAppPartType)
   Me.tag = mSCREEN_NO
    
   Call SetServiceCode
    
   Call InitForm_Style(Me, True, True, True)
    
   Call LoadControl
    
   Select Case gCurrAppPartType
      Case gAppType.App_Part_Type_E, gAppType.App_Part_Type_P
         Call InitGrid
         
      Case gAppType.App_Part_Type_S
         Call initGridS
         Call SetDaySEnabled
         Call SetServiceTypeEnabled(SERVICE_TYPE_S.SERVICE_TYPE_S_R)
   End Select
    
   FormMode = initial
   Call SetFormMode(FormMode)
    
   If gCurrAppPartType = gAppType.App_Part_Type_S Then
      FormModeDetailS = initial
      Call SetFormModeDetailS(FormModeDetailS)
   End If
    
   Call SetFrameSelect(TABFORM.MAIN_TAB)
   Call SetPriorityLabel
    
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub HaveData()
   On Error GoTo errHandle

   Dim blnHaveData As Boolean
   
   If mCArray.ItemCount > 0 Then blnHaveData = True
   
   grdData.Enabled = blnHaveData
   
   Select Case gCurrAppPartType
      Case gAppType.App_Part_Type_S
         cmdAdd_List.Enabled = True
         cmdEdit_List.Enabled = blnHaveData
         cmdDel_List.Enabled = blnHaveData

         txtRepairDesc.Locked = Not blnHaveData
         txtRemarkD.Locked = Not blnHaveData
         txtQuantityS.Locked = Not blnHaveData
         txtQutPriceS.Locked = Not blnHaveData
         txtUnit_nameS.Locked = Not blnHaveData
      
      Case gAppType.App_Part_Type_E, gAppType.App_Part_Type_P
         txtQutPrice.Locked = Not blnHaveData
         btnEditDetail.Enabled = blnHaveData
   End Select
   
BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "HaveData")
   Err.Raise gErrhandler.LastErrNo, "HaveData", gErrhandler.LastErrMsg
End Sub

Private Sub Clear(Optional ByVal notClearTxtF101 As Boolean = False)
   On Error GoTo errHandle

   Dim i As Integer
   
   mCArray.Clear
   mCArray_F20.Clear
   mCGridEx.DataClear
   mCGridEx.Rebind
   
   mCArrayFL.Clear
   mCArrayFR.Clear
   
   f101_data.SET_F101_ID = ""
   
   lblReqStatus.Caption = ""
   
   If Not notClearTxtF101 Then txtF101_No.Text = ""
   mskDate_header = gConstMskDate
   txtInForm.Text = ""
   txtSubject.Text = ""
   cboVAT.TextClear
   txtVat.Text = ""
   txtReason.Text = ""
   txtRefF20.Text = ""
   
   cboProcure.TextClear
   txtExpectPrice.Text = ""
   txtProcureReason.Text = ""
   txtFinishDate.Text = ""
   cboDay.TextClear
   cboDayS.TextClear
    
   txtOrderDetail.Text = ""
   txtAssEqCode.Text = ""
   txtAssEqName.Text = ""
   txtAssetTypeCode.Text = ""
   txtAssetTypeName.Text = ""
   txtTotAmtNoVat.Text = ""
   txtTotQuotationPrice.Text = ""
   txtQuantity.Text = ""
   txtUnit_name.Text = ""
   txtQutPrice.Text = ""
   txtSumQutPrice.Text = ""
   
   txtCreateUser.Text = ""
   txtCreateDatetime.Text = ""
   txtUpdateUser.Text = ""
   txtUpdateDatetime.Text = ""
   
   For i = 0 To TAB2_N.COUNT_TAB2N - 1
      cboName_Tab2.Item(i).TextClear
      txtName_Tab2.Item(i).Text = ""
      mskDate_Tab2.Item(i) = gConstMskDate
   Next
   For i = 0 To TAB2_R.COUNT_TAB2R - 1
      txtRemark_Tab2.Item(i).Text = ""
   Next
   
   For i = 0 To TAB3_A.COUNT_TAB3A - 1
      cboAssessName_Tab3.Item(i).TextClear
      txtAssessName_Tab3.Item(i).Text = ""
   Next
   For i = 0 To TAB3_E.COUNT_TAB3E - 1
      cboExamineName_Tab3.Item(i).TextClear
      txtExamineName_Tab3.Item(i).Text = ""
      cboExamine_Tab3.Item(i).TextClear
   Next
   
   For i = 0 To TAB4_C.COUNT_TAB4C - 1
      cboCommitName_Tab4.Item(i).TextClear
      txtCommitName_Tab4.Item(i).Text = ""
   Next
   For i = 0 To TAB4_R.COUNT_TAB4R - 1
      cboRecieveName_Tab4.Item(i).TextClear
      txtRecieveName_Tab4.Item(i).Text = ""
   Next
   
   For i = 0 To TAB5.COUNT_TAB5 - 1
      cboTenderName_Tab5.Item(i).TextClear
      txtTenderName_Tab5.Item(i).Text = ""
      cboTender_Tab5.Item(i).TextClear
   Next
   
   Call ProcureMethod_OnChange
    
BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Clear")
   Err.Raise gErrhandler.LastErrNo, "Clear", gErrhandler.LastErrMsg
End Sub

Private Sub ClearS()
   On Error GoTo errHandle
   mCArray.Clear
   mCGridEx.DataClear
   mCGridEx.Rebind
   
   txtRefS.Text = ""
   mskRefSDay.Text = gConstMskDate
   
   cboProcureS.TextClear
   txtExpectPriceS.Text = ""
   txtFinishDateS.Text = ""
   txtProcureReasonS.Text = ""
   cboDayS.TextClear
   Call SetDaySEnabled
   
   mskFinishDateS_Fr.Text = gConstMskDate
   mskFinishDateS_To.Text = gConstMskDate
   txtQuantityS.Text = ""
   txtUnit_nameS.Text = ""
   txtRepairDesc.Text = ""
   txtRepairDesc.tag = ""
   txtQutPriceS.Text = ""
   txtRemarkD.Text = ""
   txtOffEqNo.Text = ""
   txtOffEqNo.tag = ""
   txtTotAmtNoVatS.Text = ""
   txtTotQuotationPriceS.Text = ""
   txtSumQutPriceS.Text = ""
   
BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearS")
   Err.Raise gErrhandler.LastErrNo, "Clear", gErrhandler.LastErrMsg
End Sub

Private Sub ClearSDetail(Optional ByVal typeR As Boolean = False)
   On Error GoTo errHandle
   If Not typeR Then
      txtOffEqNo.Text = ""
      txtOffEqNo.tag = ""
      txtRepairDesc.tag = ""
   End If
   txtQuantityS.Text = ""
   txtUnit_nameS.Text = ""
   txtRepairDesc.Text = ""
   txtQutPriceS.Text = ""
   txtRemarkD.Text = ""
   txtSumQutPriceS.Text = ""
   If mCArray.ItemCount < 1 Then
      txtTotAmtNoVatS.Text = ""
      txtTotQuotationPriceS.Text = ""
   End If

BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearSDetail")
   Err.Raise gErrhandler.LastErrNo, "Clear", gErrhandler.LastErrMsg
End Sub

Private Sub SetFrameSelect(ByVal selectIndex As Integer)
   On Error GoTo errHandle
    
   Dim i As Integer
   For i = 0 To TABFORM.COUNT_TAB - 1
      blnVisFrame(i) = False
   Next
   blnVisFrame(selectIndex) = True
   If gCurrAppPartType = gAppType.App_Part_Type_S Then
      fraTab1_SGrd.Visible = blnVisFrame(TABFORM.MAIN_TAB)
      fraTab1_S.Visible = blnVisFrame(TABFORM.MAIN_TAB)
   Else
      fraTab1_Grd.Visible = blnVisFrame(TABFORM.MAIN_TAB)
      fraTab1_Procure.Visible = blnVisFrame(TABFORM.MAIN_TAB)
   End If
   fraTab2.Visible = blnVisFrame(TABFORM.NAME_REMARK)
   fraTab3.Visible = blnVisFrame(TABFORM.EXAM_ASSESS)
   fraTab4.Visible = blnVisFrame(TABFORM.RECIEVE_COMMIT)
   fraTab5.Visible = blnVisFrame(TABFORM.TENDERS)
    
   tabMenu.Selected(selectIndex) = True
    
BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetFrameSelect")
   Err.Raise gErrhandler.LastErrNo, "SetFrameSelect", gErrhandler.LastErrMsg
End Sub

Private Sub LoadControl()
   On Error GoTo errHandle

   Dim i As Integer
   
   lblReqStatus.Caption = ""
   
   currTopPos = fraTab1_Procure.Top
   currLeftPos = fraTab1_Procure.left
   fraTab2.Top = currTopPos
   fraTab2.left = currLeftPos
   fraTab3.Top = currTopPos
   fraTab3.left = currLeftPos
   fraTab4.Top = currTopPos
   fraTab4.left = currLeftPos
   fraTab5.Top = currTopPos
   fraTab5.left = currLeftPos
   fraTab1_S.Top = currTopPos
   fraTab1_S.left = currLeftPos
   fraTab1_SGrd.Top = currTopPos + fraTab1_S.Height
   fraTab1_SGrd.left = currLeftPos
   
   ReDim blnVisFrame(COUNT_TAB) As Boolean
   
   Set mCArray = New CgrdArray
   Set mCArray_F20 = New CgrdArray
   Set mCArrayFL = New CgrdArray
   Set mCArrayFR = New CgrdArray
   Set mCGridEx = New CGridEX
   
   Set f101_service = New clsF101_DAO
   Set f101_data = New clsF101_DTO
   
   f101_data.SET_BUDGET_EQUIP_TTYPE = gCurrBudgetEquipType
   f101_data.SET_PART_TYPE = gCurrAppPartType
   
   If gCurrAppPartType = gAppType.App_Part_Type_E Then
      lblAsset.Visible = False
      lblAssetType.Visible = False
      txtAssetTypeCode.Visible = False
      txtAssetTypeName.Visible = False
       
      fraTab1_Grd.Visible = True
      fraTab1_Procure.Visible = True
      fraTab1_S.Visible = False
      fraTab1_SGrd.Visible = False
   ElseIf gCurrAppPartType = gAppType.App_Part_Type_P Then
      lblEq.Visible = False
       
      fraTab1_Grd.Visible = True
      fraTab1_Procure.Visible = True
      fraTab1_S.Visible = False
      fraTab1_SGrd.Visible = False
   ElseIf gCurrAppPartType = gAppType.App_Part_Type_S Then
   
      lblF101.Caption = "ใบขอจ้าง (พ.1-01) เลขที่"
      lblSubject.Caption = "เรื่อง ขออนุมัติจ้าง"
      lblReason.Caption = "เหตุผลที่ขออนุมัติจ้าง"
         
      fraTab1_Grd.Visible = False
      fraTab1_Procure.Visible = False
      fraTab1_S.Visible = True
      fraTab1_SGrd.Visible = True
      btnF20.Caption = "ใบเบิกซ่อม"
      optServiceType(SERVICE_TYPE_S.SERVICE_TYPE_S_R).value = True
       
      mFinishDateLeft = cboDayS.left
   End If
   
   tabMenu.FixWidth = False
   Call tabMenu.AddMenu(TAB_1_MAIN)
   Call tabMenu.AddMenu(TAB_2_NAME_REMARK)
   Call tabMenu.AddMenu(TAB_3_EXAM_ASSESS)
   Call tabMenu.AddMenu(TAB_4_RECIEVE_COMMIT)
   Call tabMenu.AddMenu(TAB_5_TENDERS)
   Call tabMenu.ShowMenu
   
   fraTab1_Grd.BackColor = COLOR_TAB_PANEL
   fraTab1_Procure.BackColor = COLOR_TAB_PANEL
   chkReqBgStep.BackColor = COLOR_TAB_PANEL
   fraTab2.BackColor = COLOR_TAB_PANEL
   fraTab2_Name.BackColor = COLOR_TAB_PANEL
   fraTab2_Remark.BackColor = COLOR_TAB_PANEL
   fraTab3.BackColor = COLOR_TAB_PANEL
   fraTab3_Assess.BackColor = COLOR_TAB_PANEL
   fraTab3_Examine.BackColor = COLOR_TAB_PANEL
   fraTab4.BackColor = COLOR_TAB_PANEL
   fraTab4_Commit.BackColor = COLOR_TAB_PANEL
   fraTab4_Receive.BackColor = COLOR_TAB_PANEL
   fraTab5.BackColor = COLOR_TAB_PANEL
   fraTab1_S.BackColor = COLOR_TAB_PANEL
   fraTab1_SGrd.BackColor = COLOR_TAB_PANEL
   
   Call cboDay.AddItemData(gExpectDate.WorkingName, , gExpectDate.Working)
   Call cboDay.AddItemData(gExpectDate.NonWorkingName, , gExpectDate.NonWorking)
   
   Call cboDayS.AddItemData(gExpectDate.WorkingName, , gExpectDate.Working)
   Call cboDayS.AddItemData(gExpectDate.NonWorkingName, , gExpectDate.NonWorking)
   Call cboDayS.AddItemData(gExpectDate.DateName, , gExpectDate.Date)
   
   Call cboVAT.AddItemData(gVatType.IncVatName, , gVatType.IncVat)
   Call cboVAT.AddItemData(gVatType.ExcVatName, , gVatType.ExcVat)
   Call cboVAT.AddItemData(gVatType.NoVatName, , gVatType.NoVat)
   
   Call cboProcure.AddItemData(gProcureMethod.DealName, , gProcureMethod.Deal)
   Call cboProcure.AddItemData(gProcureMethod.QuotationName, , gProcureMethod.Quotation)
   Call cboProcure.AddItemData(gProcureMethod.TenderName, , gProcureMethod.Tender)
   Call cboProcure.AddItemData(gProcureMethod.SpecialName, , gProcureMethod.Special)
   
   Call cboProcureS.AddItemData(gProcureMethod.DealName, , gProcureMethod.Deal)
   Call cboProcureS.AddItemData(gProcureMethod.QuotationName, , gProcureMethod.Quotation)
   Call cboProcureS.AddItemData(gProcureMethod.TenderName, , gProcureMethod.Tender)
   Call cboProcureS.AddItemData(gProcureMethod.SpecialName, , gProcureMethod.Special)
   
   btnDate_header.Picture = LoadResPicture("CALENDAR", 0)
   cboDay.TextClear
   cboDayS.TextClear
   cboVAT.TextClear
   cboProcure.TextClear
   cboProcureS.TextClear
   
   cmdRefSDay.Picture = LoadResPicture("CALENDAR", 0)
   cmdFinishDateS_Fr.Picture = LoadResPicture("CALENDAR", 0)
   cmdFinishDateS_To.Picture = LoadResPicture("CALENDAR", 0)
   
   If gCboOfficer Is Nothing Then GoTo BEFORE_EXIT
   
   For i = 0 To cboName_Tab2.count - 1
      cboName_Tab2.Item(i).Clone = gCboOfficer
      cboName_Tab2.Item(i).LockLevel = cbsOffice
      cboName_Tab2.Item(i).roleName = fraTab2_Name.Caption
      btnDate_Tab2.Item(i).Picture = LoadResPicture("CALENDAR", 0)
   Next
   
   For i = 0 To cboExamineName_Tab3.count - 1
      cboExamineName_Tab3.Item(i).Clone = gCboOfficer
      cboExamineName_Tab3.Item(i).LockLevel = cbsOffice
      cboExamineName_Tab3.Item(i).roleName = fraTab3_Examine.Caption
   Next
   
   For i = 0 To cboAssessName_Tab3.count - 1
      cboAssessName_Tab3.Item(i).Clone = gCboOfficer
      cboAssessName_Tab3.Item(i).LockLevel = cbsOffice
      cboAssessName_Tab3.Item(i).roleName = fraTab3_Assess.Caption
   Next
   
   For i = 0 To cboRecieveName_Tab4.count - 1
      cboRecieveName_Tab4.Item(i).Clone = gCboOfficer
      cboRecieveName_Tab4.Item(i).LockLevel = cbsOffice
      cboRecieveName_Tab4.Item(i).roleName = fraTab4_Receive.Caption
   Next
   
   For i = 0 To cboCommitName_Tab4.count - 1
      cboCommitName_Tab4.Item(i).Clone = gCboOfficer
      cboCommitName_Tab4.Item(i).LockLevel = cbsOffice
      cboCommitName_Tab4.Item(i).roleName = fraTab4_Commit.Caption
   Next
   
   For i = 0 To cboTenderName_Tab5.count - 1
      cboTenderName_Tab5.Item(i).Clone = gCboOfficer
      cboTenderName_Tab5.Item(i).LockLevel = cbsOffice
      cboTenderName_Tab5.Item(i).roleName = TAB_5_TENDERS
   Next
   
   For i = 0 To cboExamine_Tab3.count - 1
      If i = 0 Then
         Call cboExamine_Tab3.Item(i).AddItemData(gExamine.HeadName, , gExamine.Head)
         Call cboExamine_Tab3.Item(i).AddItemData(gExamine.OperaterName, , gExamine.Operater)
      Else
         Call cboExamine_Tab3.Item(i).AddItemData(gExamine.CommitteeName, , gExamine.Committee)
      End If
      
      cboExamine_Tab3.Item(i).TextClear
   Next i
   
   For i = 0 To cboTender_Tab5.count - 1
      Call cboTender_Tab5.Item(i).AddItemData(gTender.HeadName, , gTender.Head)
      Call cboTender_Tab5.Item(i).AddItemData(gTender.CommitteeName, , gTender.Committee)
      Call cboTender_Tab5.Item(i).AddItemData(gTender.CommitteeOuterName, , gTender.CommitteeOuter)
      Call cboTender_Tab5.Item(i).AddItemData(gTender.CommitteeAndSecretaryName, , gTender.CommitteeAndSecretary)
      Call cboTender_Tab5.Item(i).AddItemData(gTender.SecretaryName, , gTender.Secretary)
      Call cboTender_Tab5.Item(i).AddItemData(gTender.SecretaryHelperName, , gTender.SecretaryHelper)
      cboTender_Tab5.Item(i).TextClear
   Next
   
   Dim frmUI As control
   For Each frmUI In Me.Controls
      If Not (TypeOf frmUI Is Frame) And Not (TypeOf frmUI Is Form) And _
         Not (TypeOf frmUI Is Image) And Not (TypeOf frmUI Is Label) Then
         frmUI.TabStop = True
      End If
   Next
   
BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadControl")
   Err.Raise gErrhandler.LastErrNo, "LoadControl", gErrhandler.LastErrMsg
End Sub

Private Sub SetServiceCode()
   On Error GoTo errHandle

   btnAdd.tag = SERVICE_CODE_ADD
   btnEdit.tag = SERVICE_CODE_EDIT
   btnDelete.tag = SERVICE_CODE_DELETE
   btnSearch.tag = SERVICE_CODE_SEARCH
   btnPrint.tag = SERVICE_CODE_PRINT
   btnPrint_2.tag = "PRINT_DETAIL"
   btnReqReserved.tag = "SEND"
   btnCancelReqReserved.tag = "CANCEL_SEND"
   
BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetServiceCode")
   Err.Raise gErrhandler.LastErrNo, "SetServiceCode", gErrhandler.LastErrMsg
End Sub

Private Sub SetEnableServiceCode()
   On Error GoTo errHandle
   
   If Not mLock Is Nothing Then mLock.UnlockUI
   
   btnAdd.Enabled = IIf(btnAdd.Enabled, cBoolTag(btnAdd.tag), False)
   btnEdit.Enabled = IIf(btnEdit.Enabled, cBoolTag(btnEdit.tag), False)
   btnDelete.Enabled = IIf(btnDelete.Enabled, cBoolTag(btnDelete.tag), False)
   btnSearch.Enabled = IIf(btnSearch.Enabled, cBoolTag(btnSearch.tag), False)
   btnPrint.Enabled = IIf(btnPrint.Enabled, cBoolTag(btnPrint.tag), False)
   btnPrint_2.Enabled = IIf(btnPrint_2.Enabled, cBoolTag(btnPrint_2.tag), False)
   
   btnF101_No.Enabled = IIf(btnF101_No.Enabled, cBoolTag(btnSearch.tag), False)
   
   If Not mLock Is Nothing Then mLock.LockUI
   
BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetEnableServiceCode")
   Err.Raise gErrhandler.LastErrNo, "SetEnableServiceCode", gErrhandler.LastErrMsg
End Sub

Private Sub SetPriorityLabel()
   On Error GoTo errHandle
   
   Dim i As Integer
   Dim colorTab4 As Long
   Dim colorTab5 As Long
   
   Select Case gCurrAppPartType
   
      Case gAppType.App_Part_Type_S
      
         If cboProcureS.ValueStr = gProcureMethod.Quotation Then
            colorTab4 = ColorConstants.vbBlue
            colorTab5 = ColorConstants.vbBlack
         ElseIf cboProcureS.ValueStr = gProcureMethod.Tender Then
            colorTab4 = ColorConstants.vbBlack
            colorTab5 = ColorConstants.vbBlue
         Else
            colorTab4 = ColorConstants.vbBlack
            colorTab5 = ColorConstants.vbBlack
         End If
      
      Case Else
      
         If cboProcure.ValueStr = gProcureMethod.Quotation Then
            colorTab4 = ColorConstants.vbBlue
            colorTab5 = ColorConstants.vbBlack
         ElseIf cboProcure.ValueStr = gProcureMethod.Tender Then
            colorTab4 = ColorConstants.vbBlack
            colorTab5 = ColorConstants.vbBlue
         Else
            colorTab4 = ColorConstants.vbBlack
            colorTab5 = ColorConstants.vbBlack
         End If
   
   End Select
   
   For i = TAB3_E.EXAMINE2 To TAB3_E.COUNT_TAB3E - 1
      'lblExamineName_Tab4_1.Item(i).ForeColor = colorTab4
      'lblExamineName_Tab4_2.Item(i).ForeColor = colorTab4
      'lblExamineName_Tab4_3.Item(i).ForeColor = colorTab4
   Next
   
   For i = 0 To TAB5.TENDER4 - 1
      lblTenderName_Tab5_1.Item(i).ForeColor = colorTab5
      lblTenderName_Tab5_2.Item(i).ForeColor = colorTab5
      lblTenderName_Tab5_3.Item(i).ForeColor = colorTab5
   Next
   
BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetPriorityLabel")
   Err.Raise gErrhandler.LastErrNo, "SetPriorityLabel", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrid()
   On Error GoTo errHandle
   
   Dim m_GXColumns() As GXColumn
   Dim m_ColCount As Long
   Dim m_TotWidth As Long
   
   Call Grid_Init_Default(grdData, True, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวน", 1, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วย", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายการสิ่งของ", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ซื้อครั้งหลังสุด", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาครั้งหลังสุด", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาที่สืบทราบ", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาที่สืบทราบ (รวม)", 3, jgexAlignRight)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
    
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   
   If gCurrAppPartType = gAppType.App_Part_Type_P Then
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   End If
   
   m_TotWidth = 20
   
   Call CrateGrid(grdData, m_GXColumns, m_TotWidth, 300)
   
   If gCurrAppPartType = gAppType.App_Part_Type_E Then
      Call mCArray.init(GRID_DATA_E.COL_COUNT)
   ElseIf gCurrAppPartType = gAppType.App_Part_Type_P Then
      Call mCArray.init(GRID_DATA_P.COL_COUNT)
   End If
   
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   
   mCArray.Clear
   mCGridEx.Rebind
   
BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub initGridS()
   On Error GoTo errHandle
   
   Dim m_GXColumns() As GXColumn
   Dim m_ColCount As Long
   Dim m_TotWidth As Long
   
   Call Grid_Init_Default(grdDataS, False, True, True)
   m_TotWidth = 27
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวน", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วย", 2, jgexAlignLeft)
   If optServiceType(SERVICE_TYPE_S.SERVICE_TYPE_S_R).value = True Then
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขครุภัณฑ์", 5, jgexAlignCenter)
      m_TotWidth = 32
   Else
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   End If
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายละเอียด", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จ้างครั้งหลังสุด", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาครั้งหลังสุด", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาที่สืบทราบ", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาที่สืบทราบ (รวม)", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเหตุ", 4, jgexAlignLeft)
   
   Call CrateGrid(grdDataS, m_GXColumns, m_TotWidth, 310)

   Call mCArray.init(GRID_DATA_S.COL_COUNT)
   Call mCGridEx.InitObject(grdDataS, mCArray, , False)
   
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   
   mCArray.Clear
   mCGridEx.Rebind
   
BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetFormMode(Mode As Enum_ScrMode)
   On Error GoTo errHandle
    
   Dim i As Integer
   Dim blnAdd As Boolean
   Dim blnEdit As Boolean
   Dim blnReady As Boolean
   Dim blnInit As Boolean
   
   Dim eSendReqResv As Boolean
   
   Select Case Mode
      Case Enum_ScrMode.initial
         blnInit = True
      Case Enum_ScrMode.Ready
         blnReady = True
      Case Enum_ScrMode.Add
         blnAdd = True
      Case Enum_ScrMode.edit
         blnEdit = True
   End Select
   
   txtF101_No.Locked = False
   btnF101_No.Enabled = blnInit Or blnReady
   mskDate_header.Enabled = blnAdd Or blnEdit
   btnDate_header.Enabled = blnAdd Or blnEdit
   txtInForm.Locked = blnInit Or blnReady
   txtSubject.Locked = blnInit Or blnReady
   cboVAT.Enabled = blnAdd Or blnEdit
   txtVat.Locked = Not blnEdit
   txtReason.Locked = blnInit Or blnReady
   
   cboProcure.Enabled = blnAdd Or blnEdit
   txtExpectPrice.Locked = blnInit Or blnReady
   txtProcureReason.Locked = blnInit Or blnReady
   txtFinishDate.Locked = blnInit Or blnReady
   cboDay.Enabled = blnAdd Or blnEdit
   grdData.Enabled = Not blnInit
   txtQutPrice.Locked = blnInit Or blnReady
   btnEditDetail.Enabled = blnAdd Or blnEdit
   
   Call SetChkReqBGStep_VisibleEnable(blnAdd Or blnEdit)
   
   '***************  จัดจ้าง ******************
   If gCurrAppPartType = gAppType.App_Part_Type_S Then
   
      For i = 0 To optServiceType.count - 1
         optServiceType(i).Enabled = blnAdd
      Next
      txtRefS.Locked = Not ((blnAdd Or blnEdit) And optServiceType(SERVICE_TYPE_S.SERVICE_TYPE_S_O).value)
      mskRefSDay.Enabled = (blnAdd Or blnEdit) And mskRefSDay.Visible
      cmdRefSDay.Enabled = (blnAdd Or blnEdit) And cmdRefSDay.Visible
      cboProcureS.Enabled = blnAdd Or blnEdit
      txtExpectPriceS.Locked = blnInit Or blnReady
      txtFinishDateS.Locked = blnInit Or blnReady
      cboDayS.Enabled = (blnAdd Or blnEdit)
      mskFinishDateS_Fr.Enabled = (blnAdd Or blnEdit) And mskFinishDateS_Fr.Visible
      cmdFinishDateS_Fr.Enabled = (blnAdd Or blnEdit) And cmdFinishDateS_Fr.Visible
      mskFinishDateS_To.Enabled = (blnAdd Or blnEdit) And mskFinishDateS_To.Visible
      cmdFinishDateS_To.Enabled = (blnAdd Or blnEdit) And cmdFinishDateS_Fr.Visible
      txtQuantityS.Locked = blnInit Or blnReady
      txtUnit_nameS.Locked = blnInit Or blnReady
      txtRepairDesc.Locked = blnInit Or blnReady
      txtQutPriceS.Locked = blnInit Or blnReady
      txtRemarkD.Locked = blnInit Or blnReady
      txtProcureReasonS.Locked = blnInit Or blnReady
      
      cmdAdd_List.Enabled = blnAdd Or blnEdit
      cmdEdit_List.Enabled = blnAdd Or blnEdit
      cmdDel_List.Enabled = blnAdd Or blnEdit
   End If
   '********************************************
      
   For i = 0 To TAB2_N.COUNT_TAB2N - 1
      cboName_Tab2.Item(i).Enabled = blnAdd Or blnEdit
      txtName_Tab2.Item(i).Locked = blnInit Or blnReady
      mskDate_Tab2.Item(i).Enabled = blnAdd Or blnEdit
      btnDate_Tab2.Item(i).Enabled = blnAdd Or blnEdit
   Next
   For i = 0 To TAB2_R.COUNT_TAB2R - 1
      txtRemark_Tab2.Item(i).Locked = blnInit Or blnReady
   Next
   
   For i = 0 To TAB3_A.COUNT_TAB3A - 1
      cboAssessName_Tab3.Item(i).Enabled = blnAdd Or blnEdit
      txtAssessName_Tab3.Item(i).Locked = blnInit Or blnReady
   Next
   For i = 0 To TAB3_E.COUNT_TAB3E - 1
      cboExamineName_Tab3.Item(i).Enabled = blnAdd Or blnEdit
      txtExamineName_Tab3.Item(i).Locked = blnInit Or blnReady
      cboExamine_Tab3.Item(i).Enabled = blnAdd Or blnEdit
   Next
   
   For i = 0 To TAB4_C.COUNT_TAB4C - 1
      cboCommitName_Tab4.Item(i).Enabled = blnAdd Or blnEdit
      txtCommitName_Tab4.Item(i).Locked = blnInit Or blnReady
   Next
   For i = 0 To TAB4_R.COUNT_TAB4R - 1
      cboRecieveName_Tab4.Item(i).Enabled = blnAdd Or blnEdit
      txtRecieveName_Tab4.Item(i).Locked = blnInit Or blnReady
   Next

   For i = 0 To TAB5.COUNT_TAB5 - 1
      cboTenderName_Tab5.Item(i).Enabled = blnAdd Or blnEdit
      txtTenderName_Tab5.Item(i).Locked = blnInit Or blnReady
      cboTender_Tab5.Item(i).Enabled = blnAdd Or blnEdit
   Next
   
   btnAdd.Enabled = blnInit Or blnReady
   btnEdit.Enabled = blnReady
   btnDelete.Enabled = blnReady
   btnSearch.Enabled = blnInit Or blnReady
   btnPrint.Enabled = blnReady
   btnReqReserved.Enabled = False And blnReady
   btnCancelReqReserved.Enabled = False And blnReady
   btnPrint_2.Enabled = blnReady
   btnF20.Enabled = blnAdd
   btnSave.Enabled = blnAdd Or blnEdit
   btnCancel.Enabled = blnAdd Or blnEdit
   btnExit.Enabled = blnInit Or blnReady
   
   btnAdd.Visible = Not blnEdit
   btnEdit.Visible = blnEdit Or blnReady
   btnDelete.Visible = blnReady
   btnSearch.Visible = blnInit Or blnReady
   btnPrint.Visible = blnReady
   btnReqReserved.Visible = blnReady
   btnCancelReqReserved.Visible = blnReady
   btnPrint_2.Visible = blnReady
   btnF20.Visible = blnAdd
   btnSave.Visible = blnAdd Or blnEdit
   btnCancel.Visible = blnAdd Or blnEdit
   btnExit.Visible = blnInit Or blnReady
   
   Call SetDocByReqStatus
   Call SetEnableServiceCode
   
BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetFormMode")
   Err.Raise gErrhandler.LastErrNo, "SetFormMode", gErrhandler.LastErrMsg
End Sub

Private Sub SetFormModeS(Mode As Enum_ScrMode)
   On Error GoTo errHandle
    
   Dim i As Integer
   Dim blnAdd As Boolean
   Dim blnEdit As Boolean
   Dim blnReady As Boolean
   Dim blnInit As Boolean
   
   Select Case Mode
      Case Enum_ScrMode.initial
         blnInit = True
      Case Enum_ScrMode.Ready
         blnReady = True
      Case Enum_ScrMode.Add
         blnAdd = True
      Case Enum_ScrMode.edit
         blnEdit = True
   End Select
   
   '***************  จัดจ้าง ******************
   
   For i = 0 To optServiceType.count - 1
      optServiceType(i).Enabled = blnAdd Or blnEdit
   Next
   txtRefS.Locked = Not ((blnAdd Or blnEdit) And optServiceType(SERVICE_TYPE_S.SERVICE_TYPE_S_O).value)
   mskRefSDay.Enabled = (blnAdd Or blnEdit) And mskRefSDay.Visible
   cmdRefSDay.Enabled = (blnAdd Or blnEdit) And cmdRefSDay.Visible
   cboProcureS.Enabled = blnAdd Or blnEdit
   txtExpectPriceS.Locked = blnInit Or blnReady
   txtFinishDateS.Locked = blnInit Or blnReady
   cboDayS.Enabled = (blnAdd Or blnEdit)
   mskFinishDateS_Fr.Enabled = (blnAdd Or blnEdit) And mskFinishDateS_Fr.Visible
   cmdFinishDateS_Fr.Enabled = (blnAdd Or blnEdit) And cmdFinishDateS_Fr.Visible
   mskFinishDateS_To.Enabled = (blnAdd Or blnEdit) And mskFinishDateS_To.Visible
   cmdFinishDateS_To.Enabled = (blnAdd Or blnEdit) And cmdFinishDateS_Fr.Visible
   txtQuantityS.Locked = blnInit Or blnReady
   txtUnit_nameS.Locked = blnInit Or blnReady
   txtRepairDesc.Locked = blnInit Or blnReady
   txtQutPriceS.Locked = blnInit Or blnReady
   txtRemarkD.Locked = blnInit Or blnReady
   optServiceType(0).Enabled = blnAdd
   optServiceType(1).Enabled = blnAdd
      
BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetFormModeS")
   Err.Raise gErrhandler.LastErrNo, "SetFormMode", gErrhandler.LastErrMsg
End Sub

Private Sub SetFormModeDetailS(Mode As Enum_ScrMode)
   On Error GoTo errHandle
    
   Dim i As Integer
   Dim blnAdd As Boolean
   Dim blnEdit As Boolean
   Dim blnReady As Boolean
   Dim blnInit As Boolean
   
   Dim blnHaveData As Boolean
   Dim blnServiceR As Boolean
   
   Select Case Mode
      Case Enum_ScrMode.initial
         blnInit = True
         
      Case Enum_ScrMode.Ready
         blnReady = True
         
      Case Enum_ScrMode.Add
         blnAdd = True
          
      Case Enum_ScrMode.edit
         blnEdit = True
   End Select
   
   If mCArray.ItemCount > 0 Then blnHaveData = True
   
   If optServiceType(0).value Then blnServiceR = True
   
   '***************  จัดจ้าง ******************
   
   txtQuantityS.Locked = Not (blnAdd Or (blnReady And blnHaveData))
   txtUnit_nameS.Locked = Not (blnAdd Or (blnReady And blnHaveData))
   txtRepairDesc.Locked = Not (blnAdd Or (blnReady And blnHaveData))
   txtQutPriceS.Locked = Not (blnAdd Or (blnReady And blnHaveData))
   txtRemarkD.Locked = Not (blnAdd Or (blnReady And blnHaveData))
   grdDataS.Enabled = Not blnAdd
   
   cmdAdd_List.Enabled = blnReady
   cmdAdd_List.Visible = blnReady Or blnInit
   cmdSave_List.Visible = blnAdd
   cmdSave_List.Enabled = blnAdd
   cmdCancel_List.Visible = blnAdd
   cmdCancel_List.Enabled = blnAdd
   cmdEdit_List.Visible = blnInit Or blnReady
   cmdEdit_List.Enabled = blnReady And blnHaveData
   cmdDel_List.Visible = blnInit Or blnReady
   cmdDel_List.Enabled = blnReady And blnHaveData
   
   If FormMode = Add Then
      btnF20.Visible = optServiceType(SERVICE_TYPE_S.SERVICE_TYPE_S_R).value
   Else
      btnF20.Visible = False
   End If
   
BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetFormModeDetailS")
   Err.Raise gErrhandler.LastErrNo, "SetFormMode", gErrhandler.LastErrMsg
End Sub

Private Sub SetChkReqBGStep_VisibleEnable(pEnable As Boolean)
On Error GoTo errHandle

   chkReqBgStep.Enabled = True And pEnable
   Select Case cboProcure.listindex
      Case 1
         chkReqBgStep.Visible = True
      Case Else
         chkReqBgStep.Visible = False
   End Select

BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetREQ_BG_STEP_Cbx")
   Err.Raise gErrhandler.LastErrNo, "SetREQ_BG_STEP_Cbx", gErrhandler.LastErrMsg
End Sub

Private Sub RefreshLastPrice()
   On Error GoTo errHandle
   
   Dim i As Integer
   Dim tmpLastPrice As Double
   
   Select Case gCurrAppPartType
      Case gAppType.App_Part_Type_E, gAppType.App_Part_Type_P
         For i = 1 To mCArray.ItemCount
            Select Case cboVAT.ValueStr
               Case gVatType.IncVat
                  tmpLastPrice = val(UnFormat_Number(mCArray.data(i, GRID_DATA.COL_LAST_PRICE_NOVAT)))
               
                  mCArray.data(i, GRID_DATA.COL_LAST_PRICE_GRID) = _
                     Format_Number(Round(tmpLastPrice + (tmpLastPrice * _
                     (CInt(txtVat.Text) / 100)), 2), , , True)
                  
               Case gVatType.ExcVat, gVatType.NoVat
                  mCArray.data(i, GRID_DATA.COL_LAST_PRICE_GRID) = _
                     mCArray.data(i, GRID_DATA.COL_LAST_PRICE_NOVAT)
            End Select

         Next
      
      Case gAppType.App_Part_Type_S
         For i = 1 To mCArray.ItemCount
            Select Case cboVAT.ValueStr
               Case gVatType.IncVat
                  tmpLastPrice = val(UnFormat_Number(mCArray.data(i, GRID_DATA_S.COL_LAST_PRICE_NOVAT)))
                  If Len(txtVat.Text) = 0 Then GoTo BEFORE_EXIT
                  mCArray.data(i, GRID_DATA_S.COL_LAST_PRICE_GRID) = _
                     Format_Number(Round(tmpLastPrice + (tmpLastPrice * _
                     (CInt(txtVat.Text) / 100)), 2), , , True)
                  
               Case gVatType.ExcVat, gVatType.NoVat
                  mCArray.data(i, GRID_DATA_S.COL_LAST_PRICE_GRID) = _
                     mCArray.data(i, GRID_DATA_S.COL_LAST_PRICE_NOVAT)
            End Select

         Next
   End Select
         
   mCGridEx.Rebind
   
BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RefreshLastPrice")
   Err.Raise gErrhandler.LastErrNo, "RefreshLastPrice", gErrhandler.LastErrMsg
End Sub

Private Function EditRowData(ByVal rowIndex As Integer) As Boolean
   On Error GoTo errHandle

   EditRowData = False
   
   txtSumQutPrice.Text = Format_Number(val(UnFormat_Number(txtQutPrice.Text)) * val(UnFormat_Number(txtQuantity.Text)))
   
   mCArray.data(rowIndex, GRID_DATA.COL_QUOTATION_PRICE) = txtQutPrice.Text
   mCArray.data(rowIndex, GRID_DATA.COL_TOT_QUOTATION_PRICE) = txtSumQutPrice.Text
   
   Call mCGridEx.RefreshRowIndex(rowIndex)
   
   EditRowData = True

BEFORE_EXIT:
   Exit Function
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EditRowData")
   Err.Raise gErrhandler.LastErrNo, "EditRowData", gErrhandler.LastErrMsg
End Function

Private Function ModifyGridData(Optional ByVal rowIndex As Integer) As Boolean
   On Error GoTo errHandle

   ModifyGridData = False
   Dim rowSelect As Long
   Select Case FormModeDetailS
      Case Enum_ScrMode.Add
         Dim count As Long
         Dim row As Long
         Dim i As Long
         Dim pData(GRID_DATA_S.COL_COUNT) As String
         If optServiceType(SERVICE_TYPE_S.SERVICE_TYPE_S_R).value Then
            count = mCArray.ItemCount
            pData(GRID_DATA_S.COL_OFF_EQ_NO) = txtOffEqNo.Text
            pData(GRID_DATA_S.COL_OFF_EQ_ID) = txtOffEqNo.tag
            pData(GRID_DATA_S.COL_F409_D_ID) = txtRepairDesc.tag
         Else
            pData(GRID_DATA_S.COL_NO) = FormatNumber(mCArray.ItemCount + 1, 0)
            pData(GRID_DATA_S.COL_F409_D_ID) = ""
         End If

         pData(GRID_DATA_S.COL_QUANTITY) = FormatNumber(txtQuantityS.Text, 0)
         pData(GRID_DATA_S.COL_F101_ORDER_NO) = FormatNumber(mCArray.ItemCount + 1, 0)
         pData(GRID_DATA_S.COL_SERVICE_DESC) = txtRepairDesc.Text
         pData(GRID_DATA_S.COL_REMARK) = txtRemarkD.Text
         pData(GRID_DATA_S.COL_UNIT) = txtUnit_nameS.Text
         
         txtSumQutPriceS.Text = Format_Number(val(UnFormat_Number(txtQutPriceS.Text)) * val(UnFormat_Number(txtQuantityS.Text)))
         pData(GRID_DATA_S.COL_QUOTATION_PRICE) = txtQutPriceS.Text
         pData(GRID_DATA_S.COL_TOT_QUOTATION_PRICE) = txtSumQutPriceS.Text
         
         If Not mCArray.Add(pData) Then GoTo BEFORE_EXIT
         
         rowSelect = mCArray.ItemCount
         
         If optServiceType(SERVICE_TYPE_S.SERVICE_TYPE_S_R).value Then
            Dim tmprow As Long
            tmprow = mCArray.FindItem(GRID_DATA_S.COL_OFF_EQ_ID, pData(GRID_DATA_S.COL_OFF_EQ_ID))
            For i = tmprow To mCArray.ItemCount - 1
               If pData(GRID_DATA_S.COL_OFF_EQ_ID) <> mCArray(i + 1, GRID_DATA_S.COL_OFF_EQ_ID) Then
                  Call mCArray.MoveRow(i + 1, mCArray.ItemCount)
                  rowSelect = i + 1
                  Exit For
               End If
            Next
            Call SetOrderSeqGrid_PTypeS
         End If
      
      Case Else
         If grdDataS.row = 0 Or mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT

         rowSelect = grdDataS.row

         txtSumQutPrice.Text = Format_Number(val(UnFormat_Number(txtQutPrice.Text)) * val(UnFormat_Number(txtQuantity.Text)))

         mCArray(grdDataS.row, GRID_DATA_S.COL_QUANTITY) = Format_Number(txtQuantityS.Text, 0, True)
         mCArray(grdDataS.row, GRID_DATA_S.COL_SERVICE_DESC) = txtRepairDesc.Text
         mCArray(grdDataS.row, GRID_DATA_S.COL_REMARK) = txtRemarkD.Text
         mCArray(grdDataS.row, GRID_DATA_S.COL_UNIT) = txtUnit_nameS.Text
         mCArray(grdDataS.row, GRID_DATA_S.COL_QUOTATION_PRICE) = txtQutPriceS.Text
         mCArray(grdDataS.row, GRID_DATA_S.COL_TOT_QUOTATION_PRICE) = txtSumQutPriceS.Text

         mCGridEx.RefreshRowIndex (grdDataS.row)
   End Select

   mCGridEx.Rebind
   grdDataS.row = rowSelect
   
   ModifyGridData = True

BEFORE_EXIT:
   Exit Function
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ModifyGridData")
   Err.Raise gErrhandler.LastErrNo, "EditRowData", gErrhandler.LastErrMsg
End Function

Private Function LstF20() As Boolean
   On Error GoTo errHandle

   LstF20 = False
   
   Dim frmF20 As frmEMSSB03p
   Set frmF20 = New frmEMSSB03p
   
   Dim i As Integer
   
   If mCArrayFL.ItemCount = 0 And mCArrayFR.ItemCount = 0 Then
      If Not f101_service.LstF20(f101_data) Then GoTo BEFORE_EXIT
      mCArrayFL.Clear
      mCArrayFR.Clear
      Set mCArrayFL = f101_data.GET_CARRAY_F20
   End If
   
   If mCArrayFL.ItemCount > 0 Then
      frmF20.SET_LEFT = True
      frmF20.SET_CARRAYF020_LEFT = mCArrayFL
   End If
   
   If mCArrayFR.ItemCount > 0 Then
      frmF20.SET_RIGHT = True
      frmF20.SET_CARRAYF020_RIGHT = mCArrayFR
   End If
   
   Call Load(frmF20)
   Call frmF20.Show(vbModal)
   
   If Not frmF20.GET_COMFIRM Then GoTo BEFORE_EXIT
   f101_data.SET_CARRAY_F20 = frmF20.GET_CARRAYF020_RIGHT
   Set mCArrayFL = frmF20.GET_CARRAYF020_LEFT
   Set mCArrayFR = frmF20.GET_CARRAYF020_RIGHT
   
   For i = 1 To mCArrayFL.ItemCount
      mCArrayFL.data(i, LST_F20.COL_F20_DATE) = DateDMY2YMD(mCArrayFL.data(i, LST_F20.COL_F20_DATE))
   Next
   
   For i = 1 To mCArrayFR.ItemCount
      mCArrayFR.data(i, LST_F20.COL_F20_DATE) = DateDMY2YMD(mCArrayFR.data(i, LST_F20.COL_F20_DATE))
   Next
   
   LstF20 = True

BEFORE_EXIT:
   Call Unload(frmF20)
   Set frmF20 = Nothing
   Exit Function
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LstF20")
   Err.Raise gErrhandler.LastErrNo, "LstF20", gErrhandler.LastErrMsg
End Function

Private Function LstF409() As Boolean
   On Error GoTo errHandle
   
   LstF409 = False
   
   Dim frmSrh As frmEMSSB29s
   Set frmSrh = New frmEMSSB29s
   
   frmSrh.SET_DOC_STATUS_APP = "A"
   
   Call Load(frmSrh)
   Call frmSrh.Show(vbModal)
   
   If Not frmSrh.GET_CONFIRM Then GoTo BEFORE_EXIT
   
   f101_data.SET_S_F409_NO = frmSrh.GET_F409_NO
   
   Set frmSrh = Nothing
   
   LstF409 = True

BEFORE_EXIT:
   Exit Function
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LstTender")
   Err.Raise gErrhandler.LastErrNo, "LstTender", gErrhandler.LastErrMsg
End Function

Private Function GetRefF20() As Boolean
   On Error GoTo errHandle
   
   GetRefF20 = False
   
   Dim i As Integer
   Dim f20_id As String
   Dim f20_no As String
   Dim f20_PartType As String
   Dim f101_date  As String
   
   If f101_data.GET_CARRAY_F20.ItemCount = 0 Then GoTo BEFORE_EXIT
   
   For i = 1 To f101_data.GET_CARRAY_F20.ItemCount
      f20_id = f20_id & f101_data.GET_CARRAY_F20.data(i, LST_F20.COL_F20_ID) & "|"
      f20_no = f20_no & f101_data.GET_CARRAY_F20.data(i, LST_F20.COL_F20_NO) & "|"
      f20_PartType = f20_PartType & gCurrAppPartType & "|"
   Next
   
   f101_data.SET_F_REC_COUNT = f101_data.GET_CARRAY_F20.ItemCount
   f101_data.SET_F20_ID = f20_id
   f101_data.SET_F20_NO = f20_no
   f101_data.SET_F20_PART_TYPE = f20_PartType
   If mskDate_header.Text = gConstMskDate Then
      f101_date = DateDMY2YMD(left$(GetServerUserDate(), 10))
   Else
      f101_date = DateDMY2YMD(mskDate_header.Text)
   End If

   f101_data.SET_F101_DATE = f101_date
   If Not f101_service.GetRefF20(f101_data) Then GoTo BEFORE_EXIT
   
   GetRefF20 = True

BEFORE_EXIT:
   Exit Function
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetRefF20")
   Err.Raise gErrhandler.LastErrNo, "GetRefF20", gErrhandler.LastErrMsg
End Function

Private Function GetRefF409() As Boolean
   On Error GoTo errHandle
   
   GetRefF409 = False
   
   Dim i As Integer
   Dim f20_id As String
   Dim f20_no As String
   Dim f20_PartType As String
   Dim f101_date  As String
   
   If mskDate_header.Text = gConstMskDate Then
      f101_date = DateDMY2YMD(left$(GetServerUserDate(), 10))
   Else
      f101_date = DateDMY2YMD(mskDate_header.Text)
   End If
   
   f101_data.SET_F101_DATE = f101_date
   If Not f101_service.GetRefF409(f101_data, f101_data.GET_S_F409_NO) Then GoTo BEFORE_EXIT
   
   GetRefF409 = True

BEFORE_EXIT:
   Exit Function
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetRefF20")
   Err.Raise gErrhandler.LastErrNo, "GetRefF20", gErrhandler.LastErrMsg
End Function

Private Function GetVat() As Boolean
   On Error GoTo errHandle
   
   GetVat = False
   
   Dim vatDate As String
   vatDate = DateDMY2YMD(mskDate_header.Text)
   
   If Not f101_service.GetVat(vatDate, f101_data) Then GoTo BEFORE_EXIT
   
   GetVat = True

BEFORE_EXIT:
   Exit Function
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetVat")
   Err.Raise gErrhandler.LastErrNo, "GetVat", gErrhandler.LastErrMsg
End Function

Private Function LstData() As Boolean
   On Error GoTo errHandle
   
   LstData = False
   
   Dim frmSrh As frmEMSSB04
   Set frmSrh = New frmEMSSB04
   
   Call Load(frmSrh)
   frmSrh.SET_BLN_F101 = True
   Call frmSrh.Show(vbModal)
   
   If Not frmSrh.GET_CONFIRM Then GoTo BEFORE_EXIT
   f101_data.SET_F101_NO = frmSrh.GET_F101_NO
   
   LstData = True

BEFORE_EXIT:
   Exit Function
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LstData")
   Err.Raise gErrhandler.LastErrNo, "LstData", gErrhandler.LastErrMsg
End Function

Private Function DeleteData() As Boolean
   On Error GoTo errHandle
    
   DeleteData = False
    
   If Not f101_service.DelF101(f101_data) Then GoTo BEFORE_EXIT

   DeleteData = True
    
BEFORE_EXIT:
   Exit Function
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   Err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function

Private Function GetData(ByVal f101_no As String) As Boolean
   On Error GoTo errHandle
    
   GetData = False
        
   f101_data.SET_F101_NO = f101_no
        
   If Not f101_service.GetF101(f101_data) Then GoTo BEFORE_EXIT
   
   GetData = True
    
BEFORE_EXIT:
   Exit Function
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function

Private Function SaveData() As Boolean
   On Error GoTo errHandle
    
   SaveData = False
        
   Select Case FormMode
            
      Case Enum_ScrMode.Add
         If Not f101_service.InsF101(f101_data) Then GoTo BEFORE_EXIT
            
      Case Enum_ScrMode.edit
         If Not f101_service.UpdF101(f101_data) Then GoTo BEFORE_EXIT
        
   End Select

   SaveData = True
    
BEFORE_EXIT:
   Exit Function
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SaveData")
   Err.Raise gErrhandler.LastErrNo, "SaveData", gErrhandler.LastErrMsg
End Function

Private Function SendData(ByVal serviceOption As Integer) As Boolean
   On Error GoTo errHandle
    
   SendData = False
   
   If Not f101_service.SendF101(f101_data, serviceOption) Then GoTo BEFORE_EXIT

   SendData = True
    
BEFORE_EXIT:
   Exit Function
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SendData")
   Err.Raise gErrhandler.LastErrNo, "SendData", gErrhandler.LastErrMsg
End Function

Private Sub SetTabOption()
   On Error GoTo errHandle
    
   Dim i As Integer
   Dim blnTab4 As Boolean
   Dim blnTab5 As Boolean
    
   Select Case gCurrAppPartType
    
      Case gAppType.App_Part_Type_S
         If cboProcureS.ValueStr = gProcureMethod.Quotation Then
            blnTab4 = True
            blnTab5 = False
         ElseIf cboProcureS.ValueStr = gProcureMethod.Tender Then
            blnTab4 = False
            blnTab5 = True
         Else
            blnTab4 = False
            blnTab5 = False
         End If
      Case Else
      
         If cboProcure.ValueStr = gProcureMethod.Quotation Then
            blnTab4 = True
            blnTab5 = False
         ElseIf cboProcure.ValueStr = gProcureMethod.Tender Then
            blnTab4 = False
            blnTab5 = True
         Else
            blnTab4 = False
            blnTab5 = False
         End If
    
   End Select

   For i = 0 To TAB4_C.COUNT_TAB4C - 1
      cboCommitName_Tab4.Item(i).Enabled = blnTab4
      txtCommitName_Tab4.Item(i).Locked = Not blnTab4
        
      If Not blnTab4 Then
         Call cboCommitName_Tab4.Item(i).TextClear
         txtCommitName_Tab4.Item(i).Text = ""
      End If
   Next
    
   For i = 0 To TAB4_R.COUNT_TAB4R - 1
      cboRecieveName_Tab4.Item(i).Enabled = blnTab4
      txtRecieveName_Tab4.Item(i).Locked = Not blnTab4
        
      If Not blnTab4 Then
         Call cboRecieveName_Tab4.Item(i).TextClear
         txtRecieveName_Tab4.Item(i).Text = ""
      End If
   Next
    
   For i = 0 To TAB5.COUNT_TAB5 - 1
      cboTenderName_Tab5.Item(i).Enabled = blnTab5
      txtTenderName_Tab5.Item(i).Locked = Not blnTab5
      cboTender_Tab5.Item(i).Enabled = blnTab5
        
      If Not blnTab5 Then
         Call cboTenderName_Tab5.Item(i).TextClear
         txtTenderName_Tab5.Item(i).Text = ""
         Call cboTender_Tab5.Item(i).TextClear
      End If
   Next
    
   If blnTab5 Then
      cboTender_Tab5.Item(TAB5.TENDER1).Text = gTender.HeadName
      cboTender_Tab5.Item(TAB5.TENDER2).Text = gTender.CommitteeName
      cboTender_Tab5.Item(TAB5.TENDER3).Text = gTender.CommitteeName
   End If
    
BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabOption")
   Err.Raise gErrhandler.LastErrNo, "SetTabOption", gErrhandler.LastErrMsg
End Sub

Private Sub SetComboExamineOption()
   On Error GoTo errHandle
    
   Dim i As Integer
   Dim blnTab3E As Boolean
   Dim color As Long
    
   If cboExamine_Tab3.Item(TAB3_E.EXAMINE1).ValueStr = gExamine.Head Then
      blnTab3E = True
      color = ColorConstants.vbBlue
   Else
      blnTab3E = False
      color = ColorConstants.vbBlack
   End If
    
   If Not blnTab3E Then
      For i = TAB3_E.EXAMINE2 To TAB3_E.COUNT_TAB3E - 1
         Call cboExamineName_Tab3.Item(i).TextClear
         txtExamineName_Tab3.Item(i).Text = ""
         Call cboExamine_Tab3.Item(i).TextClear
      Next
   Else
      For i = TAB3_E.EXAMINE2 To TAB3_E.EXAMINE3
         cboExamine_Tab3.Item(i).listindex = 0
      Next
   End If
    
   For i = TAB3_E.EXAMINE2 To TAB3_E.COUNT_TAB3E - 1
      cboExamineName_Tab3.Item(i).Enabled = blnTab3E
      txtExamineName_Tab3.Item(i).Locked = Not blnTab3E
      cboExamine_Tab3.Item(i).Enabled = blnTab3E
        
      If i < TAB3_E.EXAMINE4 Then
         lblExamineName_Tab3_1.Item(i).ForeColor = color
         lblExamineName_Tab3_2.Item(i).ForeColor = color
         lblExamineName_Tab3_3.Item(i).ForeColor = color
      End If
   Next

BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetComboExamineOption")
   Err.Raise gErrhandler.LastErrNo, "SetComboExamineOption", gErrhandler.LastErrMsg
End Sub

Private Sub SetDaySEnabled()
   On Error GoTo errHandle
   
   Dim blnDay As Boolean
   
   Select Case cboDayS.ValueStr
      Case gExpectDate.Date
         blnDay = True
      Case Else
         mskFinishDateS_Fr = gConstMskDate
         mskFinishDateS_To = gConstMskDate
   End Select
   
   lblFinishDateS_Fr.Visible = blnDay
   mskFinishDateS_Fr.Visible = blnDay
   cmdFinishDateS_Fr.Visible = blnDay
   lblFinishDateS_To.Visible = blnDay
   mskFinishDateS_To.Visible = blnDay
   cmdFinishDateS_To.Visible = blnDay
   txtFinishDateS.Visible = Not blnDay
   
   cboDayS.left = IIf(blnDay, txtFinishDateS.left, mFinishDateLeft)
   
   Call SetFormModeS(FormMode)
   Call HaveData

BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetRefDocOption")
   Err.Raise gErrhandler.LastErrNo, "SetRefDocOption", gErrhandler.LastErrMsg
End Sub

Private Sub SetDocByReqStatus()
   On Error GoTo errHandle
   
   Dim blnDocReqStatusOpen As Boolean
   Dim blnReady As Boolean

   If f101_data.GET_REQ_STATUS = gReqStatusF101.Open Then
      blnDocReqStatusOpen = True
   End If
   
   If FormMode = Ready Then blnReady = True
   
   btnEdit.Enabled = blnDocReqStatusOpen And blnReady
   btnDelete.Enabled = blnDocReqStatusOpen And blnReady
   
BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetDocStatus")
   Err.Raise gErrhandler.LastErrNo, "SetDocStatus", gErrhandler.LastErrMsg
End Sub

Private Sub SetServiceTypeEnabled(Index As Integer)
   On Error GoTo errHandle
   
   Dim blnSR As Boolean
   Dim blnSO As Boolean
   
   Call ClearS
   Select Case Index
      Case SERVICE_TYPE_S.SERVICE_TYPE_S_R
         blnSR = True
      Case SERVICE_TYPE_S.SERVICE_TYPE_S_O
         blnSO = True
   End Select
   
   txtRefS.Locked = blnSR
   lblRefSDay.Visible = blnSO
   mskRefSDay.Visible = blnSO
   cmdRefSDay.Visible = blnSO
   lblOffEqNo.Visible = blnSR
   txtOffEqNo.Visible = blnSR

   Call initGridS
   Call SetFormModeS(FormMode)
   If FormModeDetailS <> initial Then FormModeDetailS = Ready
   Call SetFormModeDetailS(FormModeDetailS)
   If FormModeDetailS = Ready Then Call HaveData

BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetRefDocOption")
   Err.Raise gErrhandler.LastErrNo, "SetRefDocOption", gErrhandler.LastErrMsg
End Sub

Private Sub SetReserveStatus()
On Error GoTo errHandle
   
   Dim blnReqBgStep As Boolean
   Dim blnDocStatus As Boolean
   
   blnReqBgStep = f101_data.GET_REQ_BG_STEP = "Y"
   blnDocStatus = f101_data.GET_DOC_STATUS = "Y"
   
   Select Case f101_data.GET_REQ_STATUS
      Case "A" '= รอดำเนินการ
         btnReqReserved.Visible = True
         btnReqReserved.Enabled = Not (blnReqBgStep Or blnDocStatus) And cBoolTag(btnReqReserved.tag)
         btnCancelReqReserved.Visible = False
         btnCancelReqReserved.Enabled = False
      Case "B" '= เปรียบเทียบราคา
         btnReqReserved.Visible = True
         btnReqReserved.Enabled = blnReqBgStep And cBoolTag(btnReqReserved.tag)
         btnCancelReqReserved.Visible = True
         btnCancelReqReserved.Enabled = False
      Case "D" '= ขอกันงบประมาณ
         btnReqReserved.Visible = False
         btnReqReserved.Enabled = False
         btnCancelReqReserved.Visible = True
         btnCancelReqReserved.Enabled = cBoolTag(btnCancelReqReserved.tag)
      Case Else
         btnReqReserved.Visible = False
         btnReqReserved.Enabled = False
         btnCancelReqReserved.Visible = True
         btnCancelReqReserved.Enabled = False
   End Select
   
BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetReserveStatus")
   Err.Raise gErrhandler.LastErrNo, "SetReserveStatus", gErrhandler.LastErrMsg
End Sub

Private Sub SetReqStatus()
   On Error GoTo errHandle
   
   Dim blnShowReqStatus As Boolean
   Dim reqStatus As String
   
   If f101_data.GET_REQ_STATUS <> "" And _
      f101_data.GET_F101_ID <> "" Then
      blnShowReqStatus = True
   End If
   
   reqStatus = f101_data.GET_REQ_STATUS
   
   Select Case reqStatus
      Case gReqStatusF101.Open
         reqStatus = gReqStatusF101.OpenName
         btnEdit.Enabled = cBoolTag(btnEdit.tag)
         btnDelete.Enabled = cBoolTag(btnDelete.tag)
         
      Case gReqStatusF101.Quotation
         reqStatus = gReqStatusF101.QuotationName
      Case gReqStatusF101.Tender
         reqStatus = gReqStatusF101.TenderName
      Case gReqStatusF101.ReserveReq
         reqStatus = gReqStatusF101.ReserveReqName
      Case gReqStatusF101.ReserveClose
         reqStatus = gReqStatusF101.ReserveCloseName
      Case gReqStatusF101.Contract
         reqStatus = gReqStatusF101.ContractName
      Case gReqStatusF101.CHECKED
         reqStatus = gReqStatusF101.CheckedName
      Case gReqStatusF101.DebitReq
         reqStatus = gReqStatusF101.DebitReqName
      Case gReqStatusF101.DebitClose
         reqStatus = gReqStatusF101.DebitCloseName
   End Select
   
   lblReqStatus.Caption = REQ_STATUS_LABEL & reqStatus

   lblReqStatus.Visible = blnShowReqStatus
   
BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetReqStatus")
   Err.Raise gErrhandler.LastErrNo, "SetReqStatus", gErrhandler.LastErrMsg
End Sub

Private Sub SetUIByF20()
   On Error GoTo errHandle
   
   Dim i As Integer
   Dim refF20No As String
   Dim pData() As String
   Dim detailData() As String
   
   Dim tmpCarray As CgrdArray
   Dim tmpData() As String
   Set tmpCarray = New CgrdArray
   
   If gCurrAppPartType = gAppType.App_Part_Type_E Then
      ReDim pData(GRID_DATA_E.COL_COUNT) As String
      ReDim tmpData(REF_F20_E.COL_COUNT) As String
      Call tmpCarray.init(REF_F20_E.COL_COUNT)
   ElseIf gCurrAppPartType = gAppType.App_Part_Type_P Then
      ReDim pData(GRID_DATA_P.COL_COUNT) As String
      ReDim tmpData(REF_F20_P.COL_COUNT) As String
      Call tmpCarray.init(REF_F20_P.COL_COUNT)
   End If
   
   mCArray.Clear
   tmpCarray.Clear
   For i = 1 To f101_data.GET_CARRAY_F20.ItemCount
      If Not f101_data.GetRowDataDetailF20(detailData, i) Then Exit For
      tmpData = detailData
      pData(GRID_DATA.COL_NO) = Format_Number(i, 0)
      pData(GRID_DATA.COL_QUANTITY) = Format_Number(detailData(REF_F20.COL_QUANTITY), 0, , True)
      pData(GRID_DATA.COL_UNIT_NAME) = detailData(REF_F20.COL_UNIT_NAME)
      pData(GRID_DATA.COL_LAST_PRICE_DATE) = ThaiDate(detailData(REF_F20.COL_LAST_PRICE_DATE))
      pData(GRID_DATA.COL_LAST_PRICE_GRID) = ""
      pData(GRID_DATA.COL_QUOTATION_PRICE) = Format_Number(detailData(REF_F20.COL_QUOTATION_PRICE), , , True)
      pData(GRID_DATA.COL_TOT_QUOTATION_PRICE) = Format_Number(detailData(REF_F20.COL_TOT_QUOTATION_PRICE), , , True)
      pData(GRID_DATA.COL_F101_ORDER_NO) = Format_Number(i, 0)
      pData(GRID_DATA.COL_ORDER_DETAIL) = detailData(REF_F20.COL_ORDER_DETAIL)
      pData(GRID_DATA.COL_UNIT_ID) = detailData(REF_F20.COL_UNIT_ID)
      pData(GRID_DATA.COL_UNIT_CODE) = ""
      pData(GRID_DATA.COL_LAST_PRICE) = Format_Number(detailData(REF_F20.COL_LAST_PRICE_NOVAT), , , True)
      pData(GRID_DATA.COL_LAST_PRICE_NOVAT) = Format_Number(detailData(REF_F20.COL_LAST_PRICE_NOVAT), , , True)
      
      Select Case gCurrAppPartType
         Case gAppType.App_Part_Type_E
            pData(GRID_DATA.COL_GRID_ORDER_DETAIL) = IIf(detailData(REF_F20.COL_ORDER_DETAIL) <> "", detailData(REF_F20.COL_ORDER_DETAIL), detailData(REF_F20_E.COL_EQ_TYPE_NAME))
            pData(GRID_DATA_E.COL_F101_D_ID) = ""
            pData(GRID_DATA_E.COL_EQ_TYPE_CODE) = detailData(REF_F20_E.COL_EQ_TYPE_CODE)
            pData(GRID_DATA_E.COL_EQ_TYPE_NAME) = detailData(REF_F20_E.COL_EQ_TYPE_NAME)
         
         Case gAppType.App_Part_Type_P
            pData(GRID_DATA.COL_GRID_ORDER_DETAIL) = IIf(detailData(REF_F20.COL_ORDER_DETAIL) <> "", detailData(REF_F20.COL_ORDER_DETAIL), detailData(REF_F20_P.COL_ASSET_OFF_EQ_NAME))
            pData(GRID_DATA_P.COL_F101_P_ID) = ""
            pData(GRID_DATA_P.COL_OFF_EQ_TYPE_CODE) = detailData(REF_F20_P.COL_OFF_EQ_TYPE_CODE)
            pData(GRID_DATA_P.COL_OFF_EQ_TYPE_NAME) = detailData(REF_F20_P.COL_OFF_EQ_TYPE_NAME)
            pData(GRID_DATA_P.COL_ASSET_OFF_EQ_ID) = detailData(REF_F20_P.COL_ASSET_OFF_EQ_ID)
            pData(GRID_DATA_P.COL_ASSET_OFF_EQ_CODE) = detailData(REF_F20_P.COL_ASSET_OFF_EQ_CODE)
            pData(GRID_DATA_P.COL_ASSET_OFF_EQ_NAME) = detailData(REF_F20_P.COL_ASSET_OFF_EQ_NAME)
      End Select
      
      If Not mCArray.Add(pData) Then
         GoTo BEFORE_EXIT
      End If
      
      If Not tmpCarray.Add(tmpData) Then
         GoTo BEFORE_EXIT
      End If
   Next
   
   mCArray_F20.Clear
   f101_data.SET_CARRAY = tmpCarray
   Set mCArray_F20 = tmpCarray
   mCGridEx.Rebind
   
   ReDim pData(f101_data.GET_F_REC_COUNT) As String
   
   pData = Split(f101_data.GET_F20_NO, "|")
   
   For i = 0 To UBound(pData) - 1
      refF20No = refF20No & pData(i)
      If i < UBound(pData) - 1 Then
         refF20No = refF20No & ", "
      End If
   Next
   
   txtRefF20.Text = refF20No
   
BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetUIByF20")
   Err.Raise gErrhandler.LastErrNo, "SetUIByF20", gErrhandler.LastErrMsg
End Sub

Private Sub SetUIByF409()
   On Error GoTo errHandle
   
   Dim i As Integer
   Dim refF409No As String
   Dim pData() As String
   Dim detailData() As String
   
   Dim tmpCarray As CgrdArray
   Dim tmpData() As String
   
   mCArray.Clear

   For i = 1 To f101_data.GET_CARRAY.ItemCount
      If Not f101_data.GetRowDataDetail(detailData, i) Then Exit For
      ReDim pData(GRID_DATA_S.COL_COUNT) As String
      pData(GRID_DATA_S.COL_NO) = Format_Number(i, 0)
      pData(GRID_DATA_S.COL_QUANTITY) = detailData(GET_F101_S.COL_QUANTITY)
      pData(GRID_DATA_S.COL_UNIT) = detailData(GET_F101_S.COL_UNIT)
      pData(GRID_DATA_S.COL_OFF_EQ_NO) = detailData(GET_F101_S.COL_OFF_EQ_NO)
      pData(GRID_DATA_S.COL_SERVICE_DESC) = detailData(GET_F101_S.COL_SERVICE_DESC)
      pData(GRID_DATA_S.COL_LAST_PRICE_DATE) = ThaiDate(detailData(GET_F101_S.COL_LAST_PRICE_DATE))
      pData(GRID_DATA_S.COL_LAST_PRICE_GRID) = ""
      pData(GRID_DATA_S.COL_QUOTATION_PRICE) = Format_Number(detailData(GET_F101_S.COL_QUOTATION_PRICE), , , True)
      pData(GRID_DATA_S.COL_TOT_QUOTATION_PRICE) = Format_Number(detailData(GET_F101_S.COL_TOT_QUOTATION_PRICE), , , True)
         
      pData(GRID_DATA_S.COL_F101_S_ID) = detailData(GET_F101_S.COL_F101_S_ID)
      pData(GRID_DATA_S.COL_F101_ORDER_NO) = detailData(GET_F101_S.COL_F101_ORDER_NO)
      pData(GRID_DATA_S.COL_LAST_PRICE) = Format_Number(detailData(GET_F101_S.COL_LAST_PRICE), , , True)
      pData(GRID_DATA_S.COL_LAST_PRICE_NOVAT) = Format_Number(detailData(GET_F101_S.COL_LAST_PRICE_NOVAT), , , True)
      pData(GRID_DATA_S.COL_F409_ID) = detailData(GET_F101_S.COL_F409_ID)
      pData(GRID_DATA_S.COL_F409_NO) = detailData(GET_F101_S.COL_F409_NO)
      pData(GRID_DATA_S.COL_F409_D_ID) = detailData(GET_F101_S.COL_F409_D_ID)
      pData(GRID_DATA_S.COL_OFF_EQ_ID) = detailData(GET_F101_S.COL_OFF_EQ_ID)
      pData(GRID_DATA_S.COL_REMARK) = detailData(GET_F101_S.COL_REMARK)
      
      If Not mCArray.Add(pData) Then
         GoTo BEFORE_EXIT
      End If
      
   Next
   
   mCGridEx.Rebind
   
   refF409No = f101_data.GET_F409_NO
   
   txtRefS.Text = refF409No
   txtRefS.tag = f101_data.GET_F409_ID
   
BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetUIByF409")
   Err.Raise gErrhandler.LastErrNo, "SetUIByF20", gErrhandler.LastErrMsg
End Sub

Private Sub SetUI()
   On Error GoTo errHandle
    
   If f101_data.GET_PART_TYPE <> gCurrAppPartType Then
      Call MsgBox("ERROR PART TYPE", vbCritical)
      GoTo BEFORE_EXIT
   End If
   
   Dim i As Long
   Dim j As Long
   Dim pData() As String
   Dim refF20No As String
   Dim detailData() As String
   
   txtF101_No.Text = f101_data.GET_F101_NO
   mskDate_header.Text = ThaiDate(f101_data.GET_F101_DATE, , True)
   txtInForm.Text = f101_data.GET_INFORM
   txtSubject.Text = f101_data.GET_SUBJECT

   cboVAT.Text = f101_data.GetVatTypeDesc(f101_data.GET_VAT_TYPE)
   
   txtVat.Text = IIf(f101_data.GET_VAT_TYPE <> gVatType.NoVat, f101_data.GET_VAT_RATE, "")
   txtReason.Text = f101_data.GET_REASON
   
   Select Case gCurrAppPartType
      Case gAppType.App_Part_Type_E, gAppType.App_Part_Type_P
         cboProcure.Text = f101_data.GetProcureMethodDesc(f101_data.GET_PROCURE_METHOD)
         Call ProcureMethod_OnChange
      
         txtExpectPrice.Text = Format_Number(f101_data.GET_EXPECT_PRICE, 0, , True)
         txtProcureReason.Text = f101_data.GET_PROCURE_REASON
         txtFinishDate.Text = Format_Number(f101_data.GET_EXPECT_DATE, 0, , True)
         
         cboDay.Text = f101_data.GetExpectDateTypeDesc(f101_data.GET_EXPECT_DATE_TYPE)
         txtTotAmtNoVat.Text = Format_Number(f101_data.GET_TOT_AMT_NOVAT, , , True)
         txtTotQuotationPrice.Text = Format_Number(f101_data.GET_TOT_AMOUNT, , , True)
      
      Case gAppType.App_Part_Type_S
         If f101_data.GET_SERVICE_TYPE = "R" Then
            optServiceType(SERVICE_TYPE_S_R).value = True
            Call SetServiceTypeEnabled(SERVICE_TYPE_S_R)
            txtRefS.Text = f101_data.GET_F409_NO
            txtRefS.tag = f101_data.GET_F409_ID
         ElseIf f101_data.GET_SERVICE_TYPE = "O" Then
            optServiceType(SERVICE_TYPE_S_O).value = True
            Call SetServiceTypeEnabled(SERVICE_TYPE_S_O)
            txtRefS.Text = f101_data.GET_REF_DOC_NO
            mskRefSDay.Text = ThaiDate(f101_data.GET_REF_DOC_DATE, , True)
         End If
         cboDayS.Text = f101_data.GetExpectDateTypeDesc(f101_data.GET_EXPECT_DATE_TYPE)
         Call SetDaySEnabled
         If cboDayS.ValueStr = "D" Then
            mskFinishDateS_Fr.Text = ThaiDate(f101_data.GET_EXPECT_DATE_FR, , True)
            mskFinishDateS_To.Text = ThaiDate(f101_data.GET_EXPECT_DATE_TO, , True)
         End If
         
         cboProcureS.Text = f101_data.GetProcureMethodDesc(f101_data.GET_PROCURE_METHOD)
      
         txtExpectPriceS.Text = Format_Number(f101_data.GET_EXPECT_PRICE, 0, , True)
         txtProcureReasonS.Text = f101_data.GET_PROCURE_REASON
         txtFinishDateS.Text = Format_Number(f101_data.GET_EXPECT_DATE, 0, , True)
         txtTotAmtNoVatS.Text = Format_Number(f101_data.GET_TOT_AMT_NOVAT, , , True)
         txtTotQuotationPriceS.Text = Format_Number(f101_data.GET_TOT_AMOUNT, , , True)
   End Select
   
   txtCreateUser.Text = f101_data.GET_CREATE_USER
   txtCreateDatetime.Text = ThaiDate(f101_data.GET_CREATE_DATETIME, , True)
   txtUpdateUser.Text = f101_data.GET_UPDATE_USER
   txtUpdateDatetime.Text = ThaiDate(f101_data.GET_UPDATE_DATETIME, , True)
   
   cboName_Tab2.Item(TAB2_N.PROPOSE).Text = f101_data.GET_PROPOSE_NAME
   cboName_Tab2.Item(TAB2_N.BUDGET_CONTROL).Text = f101_data.GET_CONTROL_BUDGET_NAME
   cboName_Tab2.Item(TAB2_N.AUDITPOS).Text = f101_data.GET_AUDIT_NAME
   cboName_Tab2.Item(TAB2_N.APPROVES).Text = f101_data.GET_APPROVE_NAME
   
   txtName_Tab2.Item(TAB2_N.PROPOSE).Text = f101_data.GET_PROPOSE_POS
   txtName_Tab2.Item(TAB2_N.BUDGET_CONTROL).Text = f101_data.GET_CONTROL_BUDGET_POS
   txtName_Tab2.Item(TAB2_N.AUDITPOS).Text = f101_data.GET_AUDIT_POS
   txtName_Tab2.Item(TAB2_N.APPROVES).Text = f101_data.GET_APPROVE_POS
   
   mskDate_Tab2.Item(TAB2_N.PROPOSE).Text = ThaiDate(f101_data.GET_PROPOSE_DATE, , True)
   mskDate_Tab2.Item(TAB2_N.BUDGET_CONTROL).Text = ThaiDate(f101_data.GET_CONTROL_BUDGET_DATE, , True)
   mskDate_Tab2.Item(TAB2_N.AUDITPOS).Text = ThaiDate(f101_data.GET_AUDIT_DATE, , True)
   mskDate_Tab2.Item(TAB2_N.APPROVES).Text = ThaiDate(f101_data.GET_APPROVE_DATE, , True)

   txtRemark_Tab2.Item(TAB2_R.REMARK_1).Text = f101_data.GET_REMARK1
   txtRemark_Tab2.Item(TAB2_R.REMARK_2).Text = f101_data.GET_REMARK2
   txtRemark_Tab2.Item(TAB2_R.REMARK_3).Text = f101_data.GET_REMARK3
   txtRemark_Tab2.Item(TAB2_R.REMARK_4).Text = f101_data.GET_REMARK4
   txtRemark_Tab2.Item(TAB2_R.REMARK_5).Text = f101_data.GET_REMARK5

   cboAssessName_Tab3.Item(TAB3_A.ASSESS_HEAD).Text = f101_data.GET_ASSESS1_NAME
   cboAssessName_Tab3.Item(TAB3_A.ASSESS1).Text = f101_data.GET_ASSESS2_NAME
   cboAssessName_Tab3.Item(TAB3_A.ASSESS2).Text = f101_data.GET_ASSESS3_NAME
   
   txtAssessName_Tab3.Item(TAB3_A.ASSESS_HEAD).Text = f101_data.GET_ASSESS1_POS
   txtAssessName_Tab3.Item(TAB3_A.ASSESS1).Text = f101_data.GET_ASSESS2_POS
   txtAssessName_Tab3.Item(TAB3_A.ASSESS2).Text = f101_data.GET_ASSESS3_POS
       
   cboExamineName_Tab3.Item(TAB3_E.EXAMINE1).Text = f101_data.GET_EXAMINE1_NAME
   cboExamineName_Tab3.Item(TAB3_E.EXAMINE2).Text = f101_data.GET_EXAMINE2_NAME
   cboExamineName_Tab3.Item(TAB3_E.EXAMINE3).Text = f101_data.GET_EXAMINE3_NAME
   cboExamineName_Tab3.Item(TAB3_E.EXAMINE4).Text = f101_data.GET_EXAMINE4_NAME
   cboExamineName_Tab3.Item(TAB3_E.EXAMINE5).Text = f101_data.GET_EXAMINE5_NAME
   
   txtExamineName_Tab3.Item(TAB3_E.EXAMINE1).Text = f101_data.GET_EXAMINE1_POS
   txtExamineName_Tab3.Item(TAB3_E.EXAMINE2).Text = f101_data.GET_EXAMINE2_POS
   txtExamineName_Tab3.Item(TAB3_E.EXAMINE3).Text = f101_data.GET_EXAMINE3_POS
   txtExamineName_Tab3.Item(TAB3_E.EXAMINE4).Text = f101_data.GET_EXAMINE4_POS
   txtExamineName_Tab3.Item(TAB3_E.EXAMINE5).Text = f101_data.GET_EXAMINE5_POS
   
   ReDim pData(cboExamine_Tab3.count) As String
   ReDim detailData(cboExamine_Tab3.count) As String
   
   pData(TAB3_E.EXAMINE1) = f101_data.GET_EXAMINE1_RES
   pData(TAB3_E.EXAMINE2) = f101_data.GET_EXAMINE2_RES
   pData(TAB3_E.EXAMINE3) = f101_data.GET_EXAMINE3_RES
   pData(TAB3_E.EXAMINE4) = f101_data.GET_EXAMINE4_RES
   pData(TAB3_E.EXAMINE5) = f101_data.GET_EXAMINE5_RES
   
   For i = 0 To cboExamine_Tab3.count - 1
      Select Case pData(i)
         Case gExamine.Head
            detailData(i) = gExamine.HeadName
         Case gExamine.Committee
            detailData(i) = gExamine.CommitteeName
         Case gExamine.Operater
            detailData(i) = gExamine.OperaterName
      End Select
       
      cboExamine_Tab3.Item(i).Text = detailData(i)
   Next
   
   cboCommitName_Tab4.Item(TAB4_C.COMMIT_HEAD).Text = f101_data.GET_COMMITTEE1_NAME
   cboCommitName_Tab4.Item(TAB4_C.COMMITTEE1).Text = f101_data.GET_COMMITTEE2_NAME
   cboCommitName_Tab4.Item(TAB4_C.COMMITTEE2).Text = f101_data.GET_COMMITTEE3_NAME
   
   txtCommitName_Tab4.Item(TAB4_C.COMMIT_HEAD).Text = f101_data.GET_COMMITTEE1_POS
   txtCommitName_Tab4.Item(TAB4_C.COMMITTEE1).Text = f101_data.GET_COMMITTEE2_POS
   txtCommitName_Tab4.Item(TAB4_C.COMMITTEE2).Text = f101_data.GET_COMMITTEE3_POS
   
   cboRecieveName_Tab4.Item(TAB4_R.RECIEVE_CASE1).Text = f101_data.GET_RECEIVE_CASE1_NAME
   cboRecieveName_Tab4.Item(TAB4_R.RECIEVE_CASE2).Text = f101_data.GET_RECEIVE_CASE2_NAME
   
   txtRecieveName_Tab4.Item(TAB4_R.RECIEVE_CASE1).Text = f101_data.GET_RECEIVE_CASE1_POS
   txtRecieveName_Tab4.Item(TAB4_R.RECIEVE_CASE2).Text = f101_data.GET_RECEIVE_CASE2_POS
   
   cboTenderName_Tab5.Item(TAB5.TENDER1).Text = f101_data.GET_TENDER1_NAME
   cboTenderName_Tab5.Item(TAB5.TENDER2).Text = f101_data.GET_TENDER2_NAME
   cboTenderName_Tab5.Item(TAB5.TENDER3).Text = f101_data.GET_TENDER3_NAME
   cboTenderName_Tab5.Item(TAB5.TENDER4).Text = f101_data.GET_TENDER4_NAME
   cboTenderName_Tab5.Item(TAB5.TENDER5).Text = f101_data.GET_TENDER5_NAME
   cboTenderName_Tab5.Item(TAB5.TENDER6).Text = f101_data.GET_TENDER6_NAME
   cboTenderName_Tab5.Item(TAB5.TENDER7).Text = f101_data.GET_TENDER7_NAME
   
   txtTenderName_Tab5.Item(TAB5.TENDER1).Text = f101_data.GET_TENDER1_POS
   txtTenderName_Tab5.Item(TAB5.TENDER2).Text = f101_data.GET_TENDER2_POS
   txtTenderName_Tab5.Item(TAB5.TENDER3).Text = f101_data.GET_TENDER3_POS
   txtTenderName_Tab5.Item(TAB5.TENDER4).Text = f101_data.GET_TENDER4_POS
   txtTenderName_Tab5.Item(TAB5.TENDER5).Text = f101_data.GET_TENDER5_POS
   txtTenderName_Tab5.Item(TAB5.TENDER6).Text = f101_data.GET_TENDER6_POS
   txtTenderName_Tab5.Item(TAB5.TENDER7).Text = f101_data.GET_TENDER7_POS
   
   chkReqBgStep.value = IIf(f101_data.GET_REQ_BG_STEP = "Y", vbChecked, vbUnchecked)
   
   ReDim pData(cboTender_Tab5.count) As String
   ReDim detailData(cboTender_Tab5.count) As String
   
   pData(TAB5.TENDER1) = f101_data.GET_TENDER1_RES
   pData(TAB5.TENDER2) = f101_data.GET_TENDER2_RES
   pData(TAB5.TENDER3) = f101_data.GET_TENDER3_RES
   pData(TAB5.TENDER4) = f101_data.GET_TENDER4_RES
   pData(TAB5.TENDER5) = f101_data.GET_TENDER5_RES
   pData(TAB5.TENDER6) = f101_data.GET_TENDER6_RES
   pData(TAB5.TENDER7) = f101_data.GET_TENDER7_RES
   
   For i = 0 To cboTender_Tab5.count - 1
      Select Case pData(i)
         Case gTender.Head
            detailData(i) = gTender.HeadName
         Case gTender.Committee
            detailData(i) = gTender.CommitteeName
         Case gTender.CommitteeOuter
            detailData(i) = gTender.CommitteeOuterName
         Case gTender.CommitteeAndSecretary
            detailData(i) = gTender.CommitteeAndSecretaryName
         Case gTender.Secretary
            detailData(i) = gTender.SecretaryName
         Case gTender.SecretaryHelper
            detailData(i) = gTender.SecretaryHelperName
      End Select

      cboTender_Tab5.Item(i).Text = detailData(i)
   Next
   
   mCArray.Clear
   
   If gCurrAppPartType = gAppType.App_Part_Type_E Then
      ReDim pData(GRID_DATA_E.COL_COUNT) As String
   ElseIf gCurrAppPartType = gAppType.App_Part_Type_P Then
      ReDim pData(GRID_DATA_P.COL_COUNT) As String
   ElseIf gCurrAppPartType = gAppType.App_Part_Type_S Then
      ReDim pData(GRID_DATA_S.COL_COUNT) As String
   End If
   
   For i = 1 To f101_data.GET_CARRAY.ItemCount
     
      If Not f101_data.GetRowDataDetail(detailData, i) Then Exit For
      If gCurrAppPartType <> gAppType.App_Part_Type_S Then
         pData(GRID_DATA.COL_NO) = Format_Number(i, 0)
         pData(GRID_DATA.COL_QUANTITY) = detailData(GET_F101.COL_QUANTITY)
         pData(GRID_DATA.COL_UNIT_NAME) = detailData(GET_F101.COL_UNIT_NAME)
         pData(GRID_DATA.COL_LAST_PRICE_DATE) = ThaiDate(detailData(GET_F101.COL_LAST_PRICE_DATE))
         pData(GRID_DATA.COL_LAST_PRICE_GRID) = ""
         pData(GRID_DATA.COL_QUOTATION_PRICE) = Format_Number(detailData(GET_F101.COL_QUOTATION_PRICE))
         pData(GRID_DATA.COL_TOT_QUOTATION_PRICE) = Format_Number(detailData(GET_F101.COL_TOT_QUOTATION_PRICE))
         pData(GRID_DATA.COL_F101_ORDER_NO) = detailData(GET_F101.COL_F101_ORDER_NO)
         pData(GRID_DATA.COL_ORDER_DETAIL) = detailData(GET_F101.COL_ORDER_DETAIL)
         pData(GRID_DATA.COL_UNIT_ID) = detailData(GET_F101.COL_UNIT_ID)
         pData(GRID_DATA.COL_UNIT_CODE) = detailData(GET_F101.COL_UNIT_CODE)
         pData(GRID_DATA.COL_LAST_PRICE) = Format_Number(detailData(GET_F101.COL_LAST_PRICE))
         pData(GRID_DATA.COL_LAST_PRICE_NOVAT) = Format_Number(detailData(GET_F101.COL_LAST_PRICE_NOVAT))
         
         If gCurrAppPartType = gAppType.App_Part_Type_E Then
            pData(GRID_DATA.COL_GRID_ORDER_DETAIL) = IIf(detailData(GET_F101.COL_ORDER_DETAIL) <> "", detailData(GET_F101.COL_ORDER_DETAIL), detailData(GET_F101_E.COL_EQ_TYPE_NAME))
            pData(GRID_DATA_E.COL_F101_D_ID) = detailData(GET_F101_E.COL_F101_D_ID)
            pData(GRID_DATA_E.COL_EQ_TYPE_CODE) = detailData(GET_F101_E.COL_EQ_TYPE_CODE)
            pData(GRID_DATA_E.COL_EQ_TYPE_NAME) = detailData(GET_F101_E.COL_EQ_TYPE_NAME)
         ElseIf gCurrAppPartType = gAppType.App_Part_Type_P Then
            pData(GRID_DATA.COL_GRID_ORDER_DETAIL) = IIf(detailData(GET_F101.COL_ORDER_DETAIL) <> "", detailData(GET_F101.COL_ORDER_DETAIL), detailData(GET_F101_P.COL_ASSET_OFF_EQ_NAME))
            pData(GRID_DATA_P.COL_F101_P_ID) = detailData(GET_F101_P.COL_F101_P_ID)
            pData(GRID_DATA_P.COL_OFF_EQ_TYPE_CODE) = detailData(GET_F101_P.COL_OFF_EQ_TYPE_CODE)
            pData(GRID_DATA_P.COL_OFF_EQ_TYPE_NAME) = detailData(GET_F101_P.COL_OFF_EQ_TYPE_NAME)
            pData(GRID_DATA_P.COL_ASSET_OFF_EQ_ID) = detailData(GET_F101_P.COL_ASSET_OFF_EQ_ID)
            pData(GRID_DATA_P.COL_ASSET_OFF_EQ_CODE) = detailData(GET_F101_P.COL_ASSET_OFF_EQ_CODE)
            pData(GRID_DATA_P.COL_ASSET_OFF_EQ_NAME) = detailData(GET_F101_P.COL_ASSET_OFF_EQ_NAME)
         End If
      ElseIf gCurrAppPartType = gAppType.App_Part_Type_S Then
      
         pData(GRID_DATA_S.COL_NO) = Format_Number(i, 0)
         pData(GRID_DATA_S.COL_QUANTITY) = detailData(GET_F101_S.COL_QUANTITY)
         pData(GRID_DATA_S.COL_UNIT) = detailData(GET_F101_S.COL_UNIT)
         pData(GRID_DATA_S.COL_OFF_EQ_NO) = detailData(GET_F101_S.COL_OFF_EQ_NO)
         pData(GRID_DATA_S.COL_SERVICE_DESC) = detailData(GET_F101_S.COL_SERVICE_DESC)
         pData(GRID_DATA_S.COL_LAST_PRICE_DATE) = ThaiDate(detailData(GET_F101_S.COL_LAST_PRICE_DATE))
         pData(GRID_DATA_S.COL_LAST_PRICE_GRID) = ""
         pData(GRID_DATA_S.COL_QUOTATION_PRICE) = Format_Number(detailData(GET_F101_S.COL_QUOTATION_PRICE))
         pData(GRID_DATA_S.COL_TOT_QUOTATION_PRICE) = Format_Number(detailData(GET_F101_S.COL_TOT_QUOTATION_PRICE))
         
         pData(GRID_DATA_S.COL_F101_S_ID) = detailData(GET_F101_S.COL_F101_S_ID)
         pData(GRID_DATA_S.COL_F101_ORDER_NO) = detailData(GET_F101_S.COL_F101_ORDER_NO)
         pData(GRID_DATA_S.COL_LAST_PRICE) = Format_Number(detailData(GET_F101_S.COL_LAST_PRICE))
         pData(GRID_DATA_S.COL_LAST_PRICE_NOVAT) = Format_Number(detailData(GET_F101_S.COL_LAST_PRICE_NOVAT))
         pData(GRID_DATA_S.COL_F409_ID) = detailData(GET_F101_S.COL_F409_ID)
         pData(GRID_DATA_S.COL_F409_NO) = detailData(GET_F101_S.COL_F409_NO)
         pData(GRID_DATA_S.COL_F409_D_ID) = detailData(GET_F101_S.COL_F409_D_ID)
         pData(GRID_DATA_S.COL_OFF_EQ_ID) = detailData(GET_F101_S.COL_OFF_EQ_ID)
         pData(GRID_DATA_S.COL_REMARK) = detailData(GET_F101_S.COL_REMARK)
      
      End If
      If Not mCArray.Add(pData) Then
         GoTo BEFORE_EXIT
      End If
   Next
   
   mCGridEx.Rebind
   mCArray_F20.Clear
   Set mCArray_F20 = f101_data.GET_CARRAY_F20
   
   ReDim pData(f101_data.GET_F_REC_COUNT) As String
   
   pData = Split(f101_data.GET_F20_NO, "|")
   
   For i = 0 To UBound(pData) - 1
      refF20No = refF20No & pData(i)
      If i < UBound(pData) - 1 Then
         refF20No = refF20No & ", "
      End If
   Next
   
   txtRefF20.Text = refF20No
       
BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetUI")
   Err.Raise gErrhandler.LastErrNo, "SetUI", gErrhandler.LastErrMsg
End Sub

Private Sub SetGrdUI(ByVal rowIndex As Integer)
   On Error GoTo errHandle
   
   If rowIndex = 0 And rowIndex > mCArray.ItemCount Then GoTo BEFORE_EXIT
   
   Select Case gCurrAppPartType
      Case gAppType.App_Part_Type_E, gAppType.App_Part_Type_P
         txtOrderDetail.Text = mCArray.data(rowIndex, GRID_DATA.COL_ORDER_DETAIL)
         txtQuantity.Text = Format_Number(mCArray(rowIndex, GRID_DATA.COL_QUANTITY), 0, , True)
         txtUnit_name.Text = mCArray(rowIndex, GRID_DATA.COL_UNIT_NAME)
         txtQutPrice.Text = Format_Number(mCArray(rowIndex, GRID_DATA.COL_QUOTATION_PRICE), , , True)
         
         If gCurrAppPartType = gAppType.App_Part_Type_E Then
            txtAssEqCode.Text = mCArray(rowIndex, GRID_DATA_E.COL_EQ_TYPE_CODE)
            txtAssEqName.Text = mCArray(rowIndex, GRID_DATA_E.COL_EQ_TYPE_NAME)
         ElseIf gCurrAppPartType = gAppType.App_Part_Type_P Then
            txtAssEqCode.Text = mCArray(rowIndex, GRID_DATA_P.COL_ASSET_OFF_EQ_CODE)
            txtAssEqName.Text = mCArray(rowIndex, GRID_DATA_P.COL_ASSET_OFF_EQ_NAME)
            txtAssetTypeCode.Text = mCArray(rowIndex, GRID_DATA_P.COL_OFF_EQ_TYPE_CODE)
            txtAssetTypeName.Text = mCArray(rowIndex, GRID_DATA_P.COL_OFF_EQ_TYPE_NAME)
         End If
         
         txtSumQutPrice.Text = Format_Number(val(UnFormat_Number(txtQutPrice.Text)) * _
            val(UnFormat_Number(txtQuantity.Text)), , , True)
      Case gAppType.App_Part_Type_S
         txtOffEqNo.Text = mCArray.data(rowIndex, GRID_DATA_S.COL_OFF_EQ_NO)
         txtOffEqNo.tag = mCArray.data(rowIndex, GRID_DATA_S.COL_OFF_EQ_ID)
         txtRepairDesc.Text = mCArray.data(rowIndex, GRID_DATA_S.COL_SERVICE_DESC)
         txtRepairDesc.tag = mCArray.data(rowIndex, GRID_DATA_S.COL_F409_D_ID)
         
         If mCArray(rowIndex, GRID_DATA_S.COL_QUANTITY) = "" Then
            txtQuantityS.Text = ""
         Else
            txtQuantityS.Text = Format_Number(mCArray(rowIndex, GRID_DATA_S.COL_QUANTITY), 0)
         End If
         
         txtUnit_nameS.Text = mCArray(rowIndex, GRID_DATA_S.COL_UNIT)
         
         If mCArray(rowIndex, GRID_DATA_S.COL_QUOTATION_PRICE) = "" Then
            txtQutPriceS.Text = ""
         Else
            txtQutPriceS.Text = Format_Number(mCArray(rowIndex, GRID_DATA_S.COL_QUOTATION_PRICE))
         End If
         
         txtRemarkD.Text = mCArray.data(rowIndex, GRID_DATA_S.COL_REMARK)
         
         If mCArray(rowIndex, GRID_DATA_S.COL_QUOTATION_PRICE) = "" Or _
            mCArray(rowIndex, GRID_DATA_S.COL_QUANTITY) = "" Then
            txtSumQutPriceS.Text = ""
         Else
            txtSumQutPriceS.Text = Format_Number(val(UnFormat_Number(txtQutPriceS.Text)) * _
               val(UnFormat_Number(txtQuantityS.Text)))
         End If
   End Select
   
BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetGrdUI")
   Err.Raise gErrhandler.LastErrNo, "SetGrdUI", gErrhandler.LastErrMsg
End Sub

Private Sub GetUI()
   On Error GoTo errHandle
   
   Dim i As Long
   Dim dataDetail() As String
   Dim totList As Long
   
   For i = 1 To mCArray.ItemCount
      totList = totList + val(UnFormat_Number(mCArray.data(i, GRID_DATA.COL_QUANTITY), 0))
   Next
      
   f101_data.SET_F101_NO = txtF101_No.Text
   f101_data.SET_F101_DATE = DateDMY2YMD(mskDate_header.Text)
   f101_data.SET_INFORM = txtInForm.Text
   f101_data.SET_SUBJECT = txtSubject.Text
   f101_data.SET_VAT_TYPE = cboVAT.ValueStr
   f101_data.SET_VAT_RATE = val(txtVat.Text)
   f101_data.SET_REASON = txtReason.Text
   
   f101_data.SET_REQ_BG_STEP = IIf(chkReqBgStep.value = vbChecked, "Y", "N")
   
   Select Case gCurrAppPartType
      Case gAppType.App_Part_Type_S
         f101_data.SET_PROCURE_METHOD = cboProcureS.ValueStr
         f101_data.SET_PROCURE_REASON = txtProcureReasonS.Text
         f101_data.SET_EXPECT_PRICE = UnFormat_Number(txtExpectPriceS.Text)
         f101_data.SET_EXPECT_DATE = UnFormat_Number(txtFinishDateS.Text, 0)
         f101_data.SET_EXPECT_DATE_TYPE = cboDayS.ValueStr
         
         If cboDayS.ValueStr = gExpectDate.Date Then
            f101_data.SET_EXPECT_DATE_FR = DateDMY2YMD(mskFinishDateS_Fr.Text)
            f101_data.SET_EXPECT_DATE_TO = DateDMY2YMD(mskFinishDateS_To.Text)
         End If
         If optServiceType(SERVICE_TYPE_S.SERVICE_TYPE_S_R).value Then
            f101_data.SET_SERVICE_TYPE = "R"
         Else
            f101_data.SET_SERVICE_TYPE = "O"
            f101_data.SET_REF_DOC_NO = txtRefS.Text
            f101_data.SET_REF_DOC_DATE = DateDMY2YMD(mskRefSDay.Text)
         End If
         
         f101_data.SET_TOT_AMT_NOVAT = UnFormat_Number(txtTotAmtNoVatS.Text)
         f101_data.SET_TOT_AMOUNT = UnFormat_Number(txtTotQuotationPriceS.Text)
         f101_data.SET_TOT_LIST = CStr(totList)
      
      Case gAppType.App_Part_Type_E, gAppType.App_Part_Type_P
         f101_data.SET_PROCURE_METHOD = cboProcure.ValueStr
         f101_data.SET_PROCURE_REASON = txtProcureReason.Text
         f101_data.SET_EXPECT_PRICE = UnFormat_Number(txtExpectPrice.Text)
         f101_data.SET_EXPECT_DATE = UnFormat_Number(txtFinishDate.Text, 0)
         f101_data.SET_EXPECT_DATE_TYPE = cboDay.ValueStr
         
         f101_data.SET_TOT_AMT_NOVAT = UnFormat_Number(txtTotAmtNoVat.Text)
         f101_data.SET_TOT_AMOUNT = UnFormat_Number(txtTotQuotationPrice.Text)
         f101_data.SET_TOT_LIST = CStr(totList)
   End Select
   
   f101_data.SET_PROPOSE_NAME = cboName_Tab2.Item(TAB2_N.PROPOSE).Text
   f101_data.SET_CONTROL_BUDGET_NAME = cboName_Tab2.Item(TAB2_N.BUDGET_CONTROL).Text
   f101_data.SET_AUDIT_NAME = cboName_Tab2.Item(TAB2_N.AUDITPOS).Text
   f101_data.SET_APPROVE_NAME = cboName_Tab2.Item(TAB2_N.APPROVES).Text
   
   f101_data.SET_PROPOSE_POS = txtName_Tab2.Item(TAB2_N.PROPOSE).Text
   f101_data.SET_CONTROL_BUDGET_POS = txtName_Tab2.Item(TAB2_N.BUDGET_CONTROL).Text
   f101_data.SET_AUDIT_POS = txtName_Tab2.Item(TAB2_N.AUDITPOS).Text
   f101_data.SET_APPROVE_POS = txtName_Tab2.Item(TAB2_N.APPROVES).Text
   
   f101_data.SET_PROPOSE_DATE = DateDMY2YMD(mskDate_Tab2.Item(TAB2_N.PROPOSE).Text)
   f101_data.SET_CONTROL_BUDGET_DATE = DateDMY2YMD(mskDate_Tab2.Item(TAB2_N.BUDGET_CONTROL).Text)
   f101_data.SET_AUDIT_DATE = DateDMY2YMD(mskDate_Tab2.Item(TAB2_N.AUDITPOS).Text)
   f101_data.SET_APPROVE_DATE = DateDMY2YMD(mskDate_Tab2.Item(TAB2_N.APPROVES).Text)
   
   f101_data.SET_REMARK1 = txtRemark_Tab2.Item(TAB2_R.REMARK_1).Text
   f101_data.SET_REMARK2 = txtRemark_Tab2.Item(TAB2_R.REMARK_2).Text
   f101_data.SET_REMARK3 = txtRemark_Tab2.Item(TAB2_R.REMARK_3).Text
   f101_data.SET_REMARK4 = txtRemark_Tab2.Item(TAB2_R.REMARK_4).Text
   f101_data.SET_REMARK5 = txtRemark_Tab2.Item(TAB2_R.REMARK_5).Text

   f101_data.SET_ASSESS1_NAME = cboAssessName_Tab3.Item(TAB3_A.ASSESS_HEAD).Text
   f101_data.SET_ASSESS2_NAME = cboAssessName_Tab3.Item(TAB3_A.ASSESS1).Text
   f101_data.SET_ASSESS3_NAME = cboAssessName_Tab3.Item(TAB3_A.ASSESS2).Text
   
   f101_data.SET_ASSESS1_POS = txtAssessName_Tab3.Item(TAB3_A.ASSESS_HEAD).Text
   f101_data.SET_ASSESS2_POS = txtAssessName_Tab3.Item(TAB3_A.ASSESS1).Text
   f101_data.SET_ASSESS3_POS = txtAssessName_Tab3.Item(TAB3_A.ASSESS2).Text
       
   f101_data.SET_EXAMINE1_NAME = cboExamineName_Tab3.Item(TAB3_E.EXAMINE1).Text
   f101_data.SET_EXAMINE2_NAME = cboExamineName_Tab3.Item(TAB3_E.EXAMINE2).Text
   f101_data.SET_EXAMINE3_NAME = cboExamineName_Tab3.Item(TAB3_E.EXAMINE3).Text
   f101_data.SET_EXAMINE4_NAME = cboExamineName_Tab3.Item(TAB3_E.EXAMINE4).Text
   f101_data.SET_EXAMINE5_NAME = cboExamineName_Tab3.Item(TAB3_E.EXAMINE5).Text
   
   f101_data.SET_EXAMINE1_POS = txtExamineName_Tab3.Item(TAB3_E.EXAMINE1).Text
   f101_data.SET_EXAMINE2_POS = txtExamineName_Tab3.Item(TAB3_E.EXAMINE2).Text
   f101_data.SET_EXAMINE3_POS = txtExamineName_Tab3.Item(TAB3_E.EXAMINE3).Text
   f101_data.SET_EXAMINE4_POS = txtExamineName_Tab3.Item(TAB3_E.EXAMINE4).Text
   f101_data.SET_EXAMINE5_POS = txtExamineName_Tab3.Item(TAB3_E.EXAMINE5).Text
       
   f101_data.SET_EXAMINE1_RES = cboExamine_Tab3.Item(TAB3_E.EXAMINE1).ValueStr
   f101_data.SET_EXAMINE2_RES = cboExamine_Tab3.Item(TAB3_E.EXAMINE2).ValueStr
   f101_data.SET_EXAMINE3_RES = cboExamine_Tab3.Item(TAB3_E.EXAMINE3).ValueStr
   f101_data.SET_EXAMINE4_RES = cboExamine_Tab3.Item(TAB3_E.EXAMINE4).ValueStr
   f101_data.SET_EXAMINE5_RES = cboExamine_Tab3.Item(TAB3_E.EXAMINE5).ValueStr
   
   f101_data.SET_COMMITTEE1_NAME = cboCommitName_Tab4.Item(TAB4_C.COMMIT_HEAD).Text
   f101_data.SET_COMMITTEE2_NAME = cboCommitName_Tab4.Item(TAB4_C.COMMITTEE1).Text
   f101_data.SET_COMMITTEE3_NAME = cboCommitName_Tab4.Item(TAB4_C.COMMITTEE2).Text

   f101_data.SET_COMMITTEE1_POS = txtCommitName_Tab4.Item(TAB4_C.COMMIT_HEAD).Text
   f101_data.SET_COMMITTEE2_POS = txtCommitName_Tab4.Item(TAB4_C.COMMITTEE1).Text
   f101_data.SET_COMMITTEE3_POS = txtCommitName_Tab4.Item(TAB4_C.COMMITTEE2).Text
   
   f101_data.SET_RECEIVE_CASE1_NAME = cboRecieveName_Tab4.Item(TAB4_R.RECIEVE_CASE1).Text
   f101_data.SET_RECEIVE_CASE2_NAME = cboRecieveName_Tab4.Item(TAB4_R.RECIEVE_CASE2).Text
   
   f101_data.SET_RECEIVE_CASE1_POS = txtRecieveName_Tab4.Item(TAB4_R.RECIEVE_CASE1).Text
   f101_data.SET_RECEIVE_CASE2_POS = txtRecieveName_Tab4.Item(TAB4_R.RECIEVE_CASE2).Text
   
   f101_data.SET_TENDER1_NAME = cboTenderName_Tab5.Item(TAB5.TENDER1).Text
   f101_data.SET_TENDER2_NAME = cboTenderName_Tab5.Item(TAB5.TENDER2).Text
   f101_data.SET_TENDER3_NAME = cboTenderName_Tab5.Item(TAB5.TENDER3).Text
   f101_data.SET_TENDER4_NAME = cboTenderName_Tab5.Item(TAB5.TENDER4).Text
   f101_data.SET_TENDER5_NAME = cboTenderName_Tab5.Item(TAB5.TENDER5).Text
   f101_data.SET_TENDER6_NAME = cboTenderName_Tab5.Item(TAB5.TENDER6).Text
   f101_data.SET_TENDER7_NAME = cboTenderName_Tab5.Item(TAB5.TENDER7).Text
   
   f101_data.SET_TENDER1_POS = txtTenderName_Tab5.Item(TAB5.TENDER1).Text
   f101_data.SET_TENDER2_POS = txtTenderName_Tab5.Item(TAB5.TENDER2).Text
   f101_data.SET_TENDER3_POS = txtTenderName_Tab5.Item(TAB5.TENDER3).Text
   f101_data.SET_TENDER4_POS = txtTenderName_Tab5.Item(TAB5.TENDER4).Text
   f101_data.SET_TENDER5_POS = txtTenderName_Tab5.Item(TAB5.TENDER5).Text
   f101_data.SET_TENDER6_POS = txtTenderName_Tab5.Item(TAB5.TENDER6).Text
   f101_data.SET_TENDER7_POS = txtTenderName_Tab5.Item(TAB5.TENDER7).Text
   
   f101_data.SET_TENDER1_RES = cboTender_Tab5.Item(TAB5.TENDER1).ValueStr
   f101_data.SET_TENDER2_RES = cboTender_Tab5.Item(TAB5.TENDER2).ValueStr
   f101_data.SET_TENDER3_RES = cboTender_Tab5.Item(TAB5.TENDER3).ValueStr
   f101_data.SET_TENDER4_RES = cboTender_Tab5.Item(TAB5.TENDER4).ValueStr
   f101_data.SET_TENDER5_RES = cboTender_Tab5.Item(TAB5.TENDER5).ValueStr
   f101_data.SET_TENDER6_RES = cboTender_Tab5.Item(TAB5.TENDER6).ValueStr
   f101_data.SET_TENDER7_RES = cboTender_Tab5.Item(TAB5.TENDER7).ValueStr
   
   If gCurrAppPartType = gAppType.App_Part_Type_E Then
      ReDim dataDetail(GRID_DATA_E.COL_COUNT) As String
   ElseIf gCurrAppPartType = gAppType.App_Part_Type_P Then
      ReDim dataDetail(GRID_DATA_P.COL_COUNT) As String
   ElseIf gCurrAppPartType = gAppType.App_Part_Type_S Then
      ReDim dataDetail(GRID_DATA_S.COL_COUNT) As String
   End If
   
   For i = 1 To mCArray.ItemCount
      If gCurrAppPartType = gAppType.App_Part_Type_S Then

         dataDetail(GRID_DATA_S.COL_QUANTITY) = dataDetail(GRID_DATA_S.COL_QUANTITY) & UnFormat_Number(mCArray.data(i, GRID_DATA_S.COL_QUANTITY), 0) & "|"
         dataDetail(GRID_DATA_S.COL_UNIT) = dataDetail(GRID_DATA_S.COL_UNIT) & mCArray.data(i, GRID_DATA_S.COL_UNIT) & "|"

         dataDetail(GRID_DATA_S.COL_SERVICE_DESC) = dataDetail(GRID_DATA_S.COL_SERVICE_DESC) & mCArray.data(i, GRID_DATA_S.COL_SERVICE_DESC) & "|"
         dataDetail(GRID_DATA_S.COL_LAST_PRICE_DATE) = dataDetail(GRID_DATA_S.COL_LAST_PRICE_DATE) & DateDMY2YMD(mCArray.data(i, GRID_DATA_S.COL_LAST_PRICE_DATE)) & "|"
         dataDetail(GRID_DATA_S.COL_QUOTATION_PRICE) = dataDetail(GRID_DATA_S.COL_QUOTATION_PRICE) & UnFormat_Number(mCArray.data(i, GRID_DATA_S.COL_QUOTATION_PRICE)) & "|"
         dataDetail(GRID_DATA_S.COL_TOT_QUOTATION_PRICE) = dataDetail(GRID_DATA_S.COL_TOT_QUOTATION_PRICE) & UnFormat_Number(mCArray.data(i, GRID_DATA_S.COL_TOT_QUOTATION_PRICE)) & "|"
         dataDetail(GRID_DATA_S.COL_F101_S_ID) = dataDetail(GRID_DATA_S.COL_F101_S_ID) & mCArray.data(i, GRID_DATA_S.COL_F101_S_ID) & "|"
         dataDetail(GRID_DATA_S.COL_F101_ORDER_NO) = dataDetail(GRID_DATA_S.COL_F101_ORDER_NO) & i & "|"
         dataDetail(GRID_DATA_S.COL_LAST_PRICE) = dataDetail(GRID_DATA_S.COL_LAST_PRICE) & UnFormat_Number(mCArray.data(i, GRID_DATA_S.COL_LAST_PRICE_GRID)) & "|"

         dataDetail(GRID_DATA_S.COL_REMARK) = dataDetail(GRID_DATA_S.COL_REMARK) & mCArray.data(i, GRID_DATA_S.COL_REMARK) & "|"
      
      Else
         dataDetail(GRID_DATA.COL_NO) = dataDetail(GRID_DATA.COL_NO) & UnFormat_Number(mCArray.data(i, GRID_DATA.COL_NO), 0) & "|"
         dataDetail(GRID_DATA.COL_ORDER_DETAIL) = dataDetail(GRID_DATA.COL_ORDER_DETAIL) & mCArray.data(i, GRID_DATA.COL_ORDER_DETAIL) & "|"
         dataDetail(GRID_DATA.COL_QUANTITY) = dataDetail(GRID_DATA.COL_QUANTITY) & UnFormat_Number(mCArray.data(i, GRID_DATA.COL_QUANTITY), 0) & "|"
         dataDetail(GRID_DATA.COL_UNIT_NAME) = dataDetail(GRID_DATA.COL_UNIT_NAME) & mCArray.data(i, GRID_DATA.COL_UNIT_NAME) & "|"
         dataDetail(GRID_DATA.COL_LAST_PRICE_DATE) = dataDetail(GRID_DATA.COL_LAST_PRICE_DATE) & DateDMY2YMD(mCArray.data(i, GRID_DATA.COL_LAST_PRICE_DATE)) & "|"
         dataDetail(GRID_DATA.COL_LAST_PRICE) = dataDetail(GRID_DATA.COL_LAST_PRICE) & UnFormat_Number(mCArray.data(i, GRID_DATA.COL_LAST_PRICE_GRID)) & "|"
         dataDetail(GRID_DATA.COL_QUOTATION_PRICE) = dataDetail(GRID_DATA.COL_QUOTATION_PRICE) & UnFormat_Number(mCArray.data(i, GRID_DATA.COL_QUOTATION_PRICE)) & "|"
         dataDetail(GRID_DATA.COL_TOT_QUOTATION_PRICE) = dataDetail(GRID_DATA.COL_TOT_QUOTATION_PRICE) & UnFormat_Number(mCArray.data(i, GRID_DATA.COL_TOT_QUOTATION_PRICE)) & "|"
         dataDetail(GRID_DATA.COL_F101_ORDER_NO) = dataDetail(GRID_DATA.COL_F101_ORDER_NO) & mCArray.data(i, GRID_DATA.COL_F101_ORDER_NO) & "|"
         dataDetail(GRID_DATA.COL_UNIT_ID) = dataDetail(GRID_DATA.COL_UNIT_ID) & mCArray.data(i, GRID_DATA.COL_UNIT_ID) & "|"
         dataDetail(GRID_DATA.COL_UNIT_CODE) = dataDetail(GRID_DATA.COL_UNIT_CODE) & mCArray.data(i, GRID_DATA.COL_UNIT_CODE) & "|"
         
         If gCurrAppPartType = gAppType.App_Part_Type_E Then
            dataDetail(GRID_DATA_E.COL_F101_D_ID) = dataDetail(GRID_DATA_E.COL_F101_D_ID) & mCArray.data(i, GRID_DATA_E.COL_F101_D_ID) & "|"
            dataDetail(GRID_DATA_E.COL_EQ_TYPE_CODE) = dataDetail(GRID_DATA_E.COL_EQ_TYPE_CODE) & mCArray.data(i, GRID_DATA_E.COL_EQ_TYPE_CODE) & "|"
            dataDetail(GRID_DATA_E.COL_EQ_TYPE_NAME) = dataDetail(GRID_DATA_E.COL_EQ_TYPE_NAME) & mCArray.data(i, GRID_DATA_E.COL_EQ_TYPE_NAME) & "|"
         ElseIf gCurrAppPartType = gAppType.App_Part_Type_P Then
            dataDetail(GRID_DATA_P.COL_F101_P_ID) = dataDetail(GRID_DATA_P.COL_F101_P_ID) & mCArray.data(i, GRID_DATA_P.COL_F101_P_ID) & "|"
            dataDetail(GRID_DATA_P.COL_OFF_EQ_TYPE_CODE) = dataDetail(GRID_DATA_P.COL_OFF_EQ_TYPE_CODE) & mCArray.data(i, GRID_DATA_P.COL_OFF_EQ_TYPE_CODE) & "|"
            dataDetail(GRID_DATA_P.COL_OFF_EQ_TYPE_NAME) = dataDetail(GRID_DATA_P.COL_OFF_EQ_TYPE_NAME) & mCArray.data(i, GRID_DATA_P.COL_OFF_EQ_TYPE_NAME) & "|"
            dataDetail(GRID_DATA_P.COL_ASSET_OFF_EQ_ID) = dataDetail(GRID_DATA_P.COL_ASSET_OFF_EQ_ID) & mCArray.data(i, GRID_DATA_P.COL_ASSET_OFF_EQ_ID) & "|"
            dataDetail(GRID_DATA_P.COL_ASSET_OFF_EQ_CODE) = dataDetail(GRID_DATA_P.COL_ASSET_OFF_EQ_CODE) & mCArray.data(i, GRID_DATA_P.COL_ASSET_OFF_EQ_CODE) & "|"
            dataDetail(GRID_DATA_P.COL_ASSET_OFF_EQ_NAME) = dataDetail(GRID_DATA_P.COL_ASSET_OFF_EQ_NAME) & mCArray.data(i, GRID_DATA_P.COL_ASSET_OFF_EQ_NAME) & "|"
         End If
      End If
   Next
   
   If gCurrAppPartType = gAppType.App_Part_Type_E Then
      f101_data.SET_E_REC_COUNT = CStr(mCArray.ItemCount)
      f101_data.SET_E_F101_ORDER_NO = dataDetail(GRID_DATA.COL_F101_ORDER_NO)
      f101_data.SET_E_ORDER_DETAIL = dataDetail(GRID_DATA.COL_ORDER_DETAIL)
      f101_data.SET_E_UNIT_ID = dataDetail(GRID_DATA.COL_UNIT_ID)
      f101_data.SET_E_UNIT_CODE = dataDetail(GRID_DATA.COL_UNIT_CODE)
      f101_data.SET_E_UNIT_NAME = dataDetail(GRID_DATA.COL_UNIT_NAME)
      f101_data.SET_E_QUANTITY = dataDetail(GRID_DATA.COL_QUANTITY)
      f101_data.SET_E_LAST_PRICE_DATE = dataDetail(GRID_DATA.COL_LAST_PRICE_DATE)
      f101_data.SET_E_LAST_PRICE = dataDetail(GRID_DATA.COL_LAST_PRICE)
      f101_data.SET_E_QUOTATION_PRICE = dataDetail(GRID_DATA.COL_QUOTATION_PRICE)
      f101_data.SET_E_TOT_QUOTATION_PRICE = dataDetail(GRID_DATA.COL_TOT_QUOTATION_PRICE)
      f101_data.SET_E_F101_D_ID = dataDetail(GRID_DATA_E.COL_F101_D_ID)
      f101_data.SET_E_EQ_TYPE_CODE = dataDetail(GRID_DATA_E.COL_EQ_TYPE_CODE)
      f101_data.SET_E_EQ_TYPE_NAME = dataDetail(GRID_DATA_E.COL_EQ_TYPE_NAME)
   ElseIf gCurrAppPartType = gAppType.App_Part_Type_P Then
      f101_data.SET_P_REC_COUNT = CStr(mCArray.ItemCount)
      f101_data.SET_P_F101_ORDER_NO = dataDetail(GRID_DATA.COL_F101_ORDER_NO)
      f101_data.SET_P_ORDER_DETAIL = dataDetail(GRID_DATA.COL_ORDER_DETAIL)
      f101_data.SET_P_UNIT_ID = dataDetail(GRID_DATA.COL_UNIT_ID)
      f101_data.SET_P_UNIT_CODE = dataDetail(GRID_DATA.COL_UNIT_CODE)
      f101_data.SET_P_UNIT_NAME = dataDetail(GRID_DATA.COL_UNIT_NAME)
      f101_data.SET_P_QUANTITY = dataDetail(GRID_DATA.COL_QUANTITY)
      f101_data.SET_P_LAST_PRICE_DATE = dataDetail(GRID_DATA.COL_LAST_PRICE_DATE)
      f101_data.SET_P_LAST_PRICE = dataDetail(GRID_DATA.COL_LAST_PRICE)
      f101_data.SET_P_QUOTATION_PRICE = dataDetail(GRID_DATA.COL_QUOTATION_PRICE)
      f101_data.SET_P_TOT_QUOTATION_PRICE = dataDetail(GRID_DATA.COL_TOT_QUOTATION_PRICE)
      f101_data.SET_P_F101_P_ID = dataDetail(GRID_DATA_P.COL_F101_P_ID)
      f101_data.SET_P_ASSET_OFF_EQ_ID = dataDetail(GRID_DATA_P.COL_ASSET_OFF_EQ_ID)
      f101_data.SET_P_ASSET_OFF_EQ_CODE = dataDetail(GRID_DATA_P.COL_ASSET_OFF_EQ_CODE)
      f101_data.SET_P_ASSET_OFF_EQ_NAME = dataDetail(GRID_DATA_P.COL_ASSET_OFF_EQ_NAME)
      f101_data.SET_P_OFF_EQ_TYPE_CODE = dataDetail(GRID_DATA_P.COL_OFF_EQ_TYPE_CODE)
      f101_data.SET_P_OFF_EQ_TYPE_NAME = dataDetail(GRID_DATA_P.COL_OFF_EQ_TYPE_NAME)
   ElseIf gCurrAppPartType = gAppType.App_Part_Type_S Then
      f101_data.SET_S_REC_COUNT = CStr(mCArray.ItemCount)
      If optServiceType(SERVICE_TYPE_S.SERVICE_TYPE_S_R).value Then
         Dim fCount As Long
         Dim TmpDatadetail As String
         Dim tmpstr As String
         fCount = 0

         tmpstr = ""
         For i = 1 To mCArray.ItemCount
            If tmpstr <> mCArray.data(i, GRID_DATA_S.COL_OFF_EQ_ID) Then
               tmpstr = mCArray.data(i, GRID_DATA_S.COL_OFF_EQ_ID)
               dataDetail(GRID_DATA_S.COL_F409_ID) = dataDetail(GRID_DATA_S.COL_F409_ID) & f101_data.GET_F409_ID & "|"
               TmpDatadetail = TmpDatadetail & mCArray.data(i, GRID_DATA_S.COL_F409_D_ID) & "|"
               dataDetail(GRID_DATA_S.COL_OFF_EQ_ID) = dataDetail(GRID_DATA_S.COL_OFF_EQ_ID) & mCArray.data(i, GRID_DATA_S.COL_OFF_EQ_ID) & "|"
               fCount = fCount + 1
            End If
            dataDetail(GRID_DATA_S.COL_F409_D_ID) = dataDetail(GRID_DATA_S.COL_F409_D_ID) & mCArray.data(i, GRID_DATA_S.COL_F409_D_ID) & "|"
         Next
            
         f101_data.SET_S_F409_ID = dataDetail(GRID_DATA_S.COL_F409_ID)
         f101_data.SET_F409_D_ID = TmpDatadetail
         f101_data.SET_S_F409_D_ID = dataDetail(GRID_DATA_S.COL_F409_D_ID)
         f101_data.SET_S_OFF_EQ_ID = dataDetail(GRID_DATA_S.COL_OFF_EQ_ID)
         f101_data.SET_F_REC_COUNT = fCount
      Else
         '            f101_data.SET_F_REC_COUNT = CStr(mCArray.ItemCount)
      End If
         
      f101_data.SET_S_QUANTITY = dataDetail(GRID_DATA_S.COL_QUANTITY)
      f101_data.SET_S_UNIT = dataDetail(GRID_DATA_S.COL_UNIT)

      f101_data.SET_S_SERVICE_DESC = dataDetail(GRID_DATA_S.COL_SERVICE_DESC)
      f101_data.SET_S_LAST_PRICE_DATE = dataDetail(GRID_DATA_S.COL_LAST_PRICE_DATE)
      f101_data.SET_S_QUOTATION_PRICE = dataDetail(GRID_DATA_S.COL_QUOTATION_PRICE)
      f101_data.SET_S_TOT_QUOTATION_PRICE = dataDetail(GRID_DATA_S.COL_TOT_QUOTATION_PRICE)
      f101_data.SET_S_F101_S_ID = dataDetail(GRID_DATA_S.COL_F101_S_ID)
      f101_data.SET_S_F101_ORDER_NO = dataDetail(GRID_DATA_S.COL_F101_ORDER_NO)
      f101_data.SET_S_LAST_PRICE = dataDetail(GRID_DATA_S.COL_LAST_PRICE)

      f101_data.SET_S_REMARK = dataDetail(GRID_DATA_S.COL_REMARK)
   End If
   
BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetUI")
   Err.Raise gErrhandler.LastErrNo, "GetUI", gErrhandler.LastErrMsg
End Sub

Private Function ValidateForm() As Boolean
   On Error GoTo errHandle

   ValidateForm = False
   
   Dim clsValidate As clsValidateCboOfficer
   
   Dim i As Integer
   Dim colPrice As Integer
   
   Dim blnValid As Boolean
   Dim blnHaveData As Boolean
   
   Dim tmpData As String
   Dim tmpTotMoney As String
   
   If Not AccValidate_Lengh(txtF101_No.Text, lblF101.Caption, 1, 20, True, True) Then
      Call SetFocusControl(txtF101_No)
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date(mskDate_header.Text, "วันที่ใบขอซื้อขอจ้าง", True, True) Then
      Call SetFocusControl(mskDate_header)
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtInForm.Text, lblInForm.Caption, 1, 50, True, True) Then
      Call SetFocusControl(txtInForm)
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtSubject.Text, lblSubject.Caption, 1, 250, True, True) Then
      Call SetFocusControl(txtSubject)
      GoTo BEFORE_EXIT
   End If
   
   If cboVAT.ValueStr = "" Then
      Call MsgBox("กรุณาระบุประเภทภาษี", vbExclamation, "ข้อควรระวัง")
      Call SetFocusControl(cboVAT)
      GoTo BEFORE_EXIT
   End If
   
   Select Case cboVAT.ValueStr
      Case gVatType.IncVat, gVatType.ExcVat
         If Not AccValidate_Number(txtVat.Text, "อัตราภาษี", True, True) Then
            Call SetFocusControl(txtVat)
            GoTo BEFORE_EXIT
         End If
   End Select
   
   If Not AccValidate_Lengh(txtReason.Text, lblReason.Caption, 1, 250, True, True) Then
      Call SetFocusControl(txtReason)
      GoTo BEFORE_EXIT
   End If
   
   Select Case gCurrAppPartType
      Case gAppType.App_Part_Type_E, gAppType.App_Part_Type_P
         If cboProcure.ValueStr = "" Then
            Call MsgBox("กรุณาระบุวิธีการจัดซื้อ", vbExclamation, "ข้อควรระวัง")
            If Not tabMenu.Selected(TABFORM.MAIN_TAB) Then
               Call SetFrameSelect(TABFORM.MAIN_TAB)
            End If
            Call SetFocusControl(cboProcure)
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Number(txtExpectPrice.Text, lblExpectPrice.Caption, True, True) Then
            If Not tabMenu.Selected(TABFORM.MAIN_TAB) Then
               Call SetFrameSelect(TABFORM.MAIN_TAB)
            End If
            Call SetFocusControl(txtExpectPrice)
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Lengh(txtProcureReason.Text, lblProcureReason.Caption, 1, 50, False, True) Then
            If Not tabMenu.Selected(TABFORM.MAIN_TAB) Then
               Call SetFrameSelect(TABFORM.MAIN_TAB)
            End If
            Call SetFocusControl(txtProcureReason)
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Number(txtFinishDate.Text, "จำนวนวันที่กำหนดให้แล้วเสร็จ", True, True) Then
            If Not tabMenu.Selected(TABFORM.MAIN_TAB) Then
               Call SetFrameSelect(TABFORM.MAIN_TAB)
            End If
            Call SetFocusControl(txtFinishDate)
            GoTo BEFORE_EXIT
         End If
         
         If cboDay.ValueStr = "" Then
            Call MsgBox("กรุณาระบุประเภทวันที่กำหนดให้แล้วเสร็จ", vbExclamation, "ข้อควรระวัง")
            If Not tabMenu.Selected(TABFORM.MAIN_TAB) Then
               Call SetFrameSelect(TABFORM.MAIN_TAB)
            End If
            Call SetFocusControl(cboDay)
            GoTo BEFORE_EXIT
         End If
         
         If mCArray.ItemCount = 0 And txtRefF20.Text = "" Then
            Call MsgBox("กรุณาเลือกข้อมูลใบเบิก", vbExclamation, "ข้อควรระวัง")
            If Not tabMenu.Selected(TABFORM.MAIN_TAB) Then
               Call SetFrameSelect(TABFORM.MAIN_TAB)
            End If
            Call SetFocusControl(btnF20)
            GoTo BEFORE_EXIT
         End If
         
         For i = 1 To mCArray.ItemCount
            If mCArray.data(i, GRID_DATA.COL_QUOTATION_PRICE) = "" Then
               Call MsgBox("กรุณาระบุราคาที่สืบทราบให้ครบทุกรายการ", vbExclamation, "ข้อควรระวัง")
               If Not tabMenu.Selected(TABFORM.MAIN_TAB) Then
                  Call SetFrameSelect(TABFORM.MAIN_TAB)
               End If
               grdData.row = i
               Call SetGrdUI(grdData.row)
               Call SetFocusControl(txtQutPrice)
               GoTo BEFORE_EXIT
            End If
         Next
   
      Case gAppType.App_Part_Type_S
         If mskRefSDay.Text <> gConstMskDate Then
            If Not AccValidate_Date(mskRefSDay.Text, lblRefSDay.Caption, False, True) Then
               If Not tabMenu.Selected(TABFORM.MAIN_TAB) Then
                  Call SetFrameSelect(TABFORM.MAIN_TAB)
               End If
               Call SetFocusControl(mskRefSDay)
               GoTo BEFORE_EXIT
            Else
               If DateCompare(mskDate_header.Text, mskRefSDay.Text) < 0 Then
                  MsgBox GetMsg(Invalid_Data, lblRefSDay.Caption, " " & lblRefSDay.Caption & "ต้องไม่น้อยกว่า" & lblDate_header), vbExclamation, MSG_TITLE_EXCLAMATION
                  If Not tabMenu.Selected(TABFORM.MAIN_TAB) Then
                     Call SetFrameSelect(TABFORM.MAIN_TAB)
                  End If
                  Call SetFocusControl(mskRefSDay)
                  GoTo BEFORE_EXIT
               End If
            End If
         End If
      
         If cboProcureS.ValueStr = "" Then
            Call MsgBox("กรุณาระบุวิธีการจัดจ้าง", vbExclamation, "ข้อควรระวัง")
            If Not tabMenu.Selected(TABFORM.MAIN_TAB) Then
               Call SetFrameSelect(TABFORM.MAIN_TAB)
            End If
            Call SetFocusControl(cboProcureS)
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Number(txtExpectPriceS.Text, lblExpectPriceS.Caption, True, True) Then
            If Not tabMenu.Selected(TABFORM.MAIN_TAB) Then
               Call SetFrameSelect(TABFORM.MAIN_TAB)
            End If
            Call SetFocusControl(txtExpectPriceS)
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Lengh(txtProcureReasonS.Text, lblProcureReasonS.Caption, 1, 50, False, True) Then
            If Not tabMenu.Selected(TABFORM.MAIN_TAB) Then
               Call SetFrameSelect(TABFORM.MAIN_TAB)
            End If
            Call SetFocusControl(txtProcureReasonS)
            GoTo BEFORE_EXIT
         End If
         
         If cboDayS.ValueStr = "" Then
            Call MsgBox("กรุณาระบุประเภทวันที่กำหนดให้แล้วเสร็จ", vbExclamation, "ข้อควรระวัง")
            If Not tabMenu.Selected(TABFORM.MAIN_TAB) Then
               Call SetFrameSelect(TABFORM.MAIN_TAB)
            End If
            Call SetFocusControl(cboDayS)
            GoTo BEFORE_EXIT
         Else
            If cboDayS.ValueStr = gExpectDate.Date Then
               If Not AccValidate_Date(mskFinishDateS_Fr.Text, "วันที่กำหนดให้แล้วเสร็จจาก", True) Then
                  If Not tabMenu.Selected(TABFORM.MAIN_TAB) Then
                     Call SetFrameSelect(TABFORM.MAIN_TAB)
                  End If
                  Call SetFocusControl(mskFinishDateS_Fr)
                  GoTo BEFORE_EXIT
               End If
               
               If Not AccValidate_Date_Compare(mskFinishDateS_Fr.Text, mskDate_header.Text, "วันที่กำหนดให้แล้วเสร็จจาก", "วันที่ใบขอซื้อ (พ.1-01)", DATECMP_LESSER) Then
                  If Not tabMenu.Selected(TABFORM.MAIN_TAB) Then
                     Call SetFrameSelect(TABFORM.MAIN_TAB)
                  End If
                  Call SetFocusControl(mskFinishDateS_Fr)
                  GoTo BEFORE_EXIT
               End If
               
               If Not AccValidate_Date(mskFinishDateS_To.Text, "วันที่กำหนดให้แล้วเสร็จถึง", True) Then
                  If Not tabMenu.Selected(TABFORM.MAIN_TAB) Then
                     Call SetFrameSelect(TABFORM.MAIN_TAB)
                  End If
                  Call SetFocusControl(mskFinishDateS_To)
                  GoTo BEFORE_EXIT
               End If
               
               If Not AccValidate_Date_Compare(mskFinishDateS_To.Text, mskDate_header.Text, "วันที่กำหนดให้แล้วเสร็จถึง", "วันที่ใบขอซื้อ (พ.1-01)", DATECMP_LESSER) Then
                  If Not tabMenu.Selected(TABFORM.MAIN_TAB) Then
                     Call SetFrameSelect(TABFORM.MAIN_TAB)
                  End If
                  Call SetFocusControl(mskFinishDateS_To)
                  GoTo BEFORE_EXIT
               End If
               
               If Not AccValidate_Date_Compare(mskFinishDateS_To.Text, mskFinishDateS_Fr.Text, "วันที่กำหนดให้แล้วเสร็จถึง", "วันที่กำหนดให้แล้วเสร็จจาก", DATECMP_LESSER) Then
                  If Not tabMenu.Selected(TABFORM.MAIN_TAB) Then
                     Call SetFrameSelect(TABFORM.MAIN_TAB)
                  End If
                  Call SetFocusControl(mskFinishDateS_To)
                  GoTo BEFORE_EXIT
               End If
            Else
               If Not AccValidate_Number(txtFinishDateS.Text, "จำนวนวันที่กำหนดให้แล้วเสร็จ", True, True) Then
                  If Not tabMenu.Selected(TABFORM.MAIN_TAB) Then
                     Call SetFrameSelect(TABFORM.MAIN_TAB)
                  End If
                  Call SetFocusControl(txtFinishDateS)
                  GoTo BEFORE_EXIT
               End If
            End If
         End If
         
         If optServiceType(SERVICE_TYPE_S.SERVICE_TYPE_S_R).value Then
            If mCArray.ItemCount = 0 And txtRefS.Text = "" Then
               Call MsgBox("กรุณาเลือกข้อมูลใบเบิก", vbExclamation, "ข้อควรระวัง")
               If Not tabMenu.Selected(TABFORM.MAIN_TAB) Then
                  Call SetFrameSelect(TABFORM.MAIN_TAB)
               End If
               Call SetFocusControl(txtRefS)
               GoTo BEFORE_EXIT
            End If
         Else
            If mCArray.ItemCount = 0 Then
               Call MsgBox("กรุณาเพิ่มข้อมูลรายละเอียด", vbExclamation, "ข้อควรระวัง")
               If Not tabMenu.Selected(TABFORM.MAIN_TAB) Then
                  Call SetFrameSelect(TABFORM.MAIN_TAB)
               End If
               Call SetFocusControl(txtRepairDesc)
               GoTo BEFORE_EXIT
            End If
         End If
         
         For i = 1 To mCArray.ItemCount
            If mCArray.data(i, GRID_DATA_S.COL_QUOTATION_PRICE) = "" Then
               Call MsgBox("กรุณาระบุราคาที่สืบทราบให้ครบทุกรายการ", vbExclamation, "ข้อควรระวัง")
               If Not tabMenu.Selected(TABFORM.MAIN_TAB) Then
                  Call SetFrameSelect(TABFORM.MAIN_TAB)
               End If
               GoTo BEFORE_EXIT
            End If
         Next
         
         If Not AccValidate_Number(txtTotAmtNoVatS.Text, "ข้อมมูลเงินทั้งหมดไม่รวมภาษี", True, True) Then
            If Not tabMenu.Selected(TABFORM.MAIN_TAB) Then
               Call SetFrameSelect(TABFORM.MAIN_TAB)
            End If
            Call SetFocusControl(txtTotAmtNoVatS)
            GoTo BEFORE_EXIT
         End If
         
         tmpTotMoney = UnFormat_Number(txtTotAmtNoVatS.Text)
         If Len(tmpTotMoney) > 16 Then
            MsgBox GetMsg(Invalid_Data, "เงินทั้งหมดไม่รวมภาษี", " [เกินกว่าที่กำหนด]"), vbExclamation, MSG_TITLE_EXCLAMATION
            If Not tabMenu.Selected(TABFORM.MAIN_TAB) Then
               Call SetFrameSelect(TABFORM.MAIN_TAB)
            End If
            Call SetFocusControl(txtTotAmtNoVatS)
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Number(txtTotQuotationPriceS.Text, "ข้อมมูลรวมเงินทั้งหมด", True, True) Then
            If Not tabMenu.Selected(TABFORM.MAIN_TAB) Then
               Call SetFrameSelect(TABFORM.MAIN_TAB)
            End If
            Call SetFocusControl(txtTotQuotationPriceS)
            GoTo BEFORE_EXIT
         End If
         
         tmpTotMoney = UnFormat_Number(txtTotQuotationPriceS.Text)
         If Len(tmpTotMoney) > 16 Then
            MsgBox GetMsg(Invalid_Data, "รวมเงินทั้งหมด", " [เกินกว่าที่กำหนด]"), vbExclamation, MSG_TITLE_EXCLAMATION
            If Not tabMenu.Selected(TABFORM.MAIN_TAB) Then
               Call SetFrameSelect(TABFORM.MAIN_TAB)
            End If
            Call SetFocusControl(txtTotQuotationPriceS)
            GoTo BEFORE_EXIT
         End If
   End Select
   
   Set clsValidate = New clsValidateCboOfficer
   clsValidate.GroupName = tabMenu.MenuName(TABFORM.NAME_REMARK)
   For i = 0 To TAB2_N.COUNT_TAB2N - 1
      blnHaveData = False
      
      If cboName_Tab2.Item(i).Text <> "" Or _
         txtName_Tab2.Item(i).Text <> "" Then
         blnHaveData = True
      End If
      
      If txtName_Tab2.Item(i).Text <> "" Or mskDate_Tab2.Item(i).Text <> gConstMskDate Then
         If cboName_Tab2.Item(i).Text = "" Then
            Call MsgBox("กรุณาระบุชื่อ" & fraTab2_Name.Caption & "คนที่" & i + 1, vbExclamation, "ข้อควรระวัง")
            If Not tabMenu.Selected(TABFORM.NAME_REMARK) Then
               Call SetFrameSelect(TABFORM.NAME_REMARK)
            End If
            Call SetFocusControl(cboName_Tab2.Item(i))
            GoTo BEFORE_EXIT
         End If
      End If
      
      If cboName_Tab2.Item(i).Text <> "" Or mskDate_Tab2.Item(i).Text <> gConstMskDate Then
         If txtName_Tab2.Item(i).Text = "" Then
            Call MsgBox("กรุณาระบุตำแหน่ง" & fraTab2_Name.Caption & "คนที่" & i + 1, vbExclamation, "ข้อควรระวัง")
            If Not tabMenu.Selected(TABFORM.NAME_REMARK) Then
               Call SetFrameSelect(TABFORM.NAME_REMARK)
            End If
            Call SetFocusControl(txtName_Tab2.Item(i))
            GoTo BEFORE_EXIT
         End If
      End If
      
      If Not clsValidate.AddCombo(cboName_Tab2.Item(i), True) Then
         If Not tabMenu.Selected(TABFORM.NAME_REMARK) Then
            Call SetFrameSelect(TABFORM.NAME_REMARK)
         End If
         Call SetFocusControl(cboName_Tab2.Item(i))
         GoTo BEFORE_EXIT
      End If
      
      If Not AccValidate_Date(mskDate_Tab2.Item(i).Text, "วันที่" & lblName_Tab2_3.Item(i).Caption, blnHaveData, True) Then
         If Not tabMenu.Selected(TABFORM.NAME_REMARK) Then
            Call SetFrameSelect(TABFORM.NAME_REMARK)
         End If
         Call SetFocusControl(mskDate_Tab2.Item(i))
         GoTo BEFORE_EXIT
      End If
      
      If mskDate_Tab2.Item(i).Text <> gConstMskDate Then
         If Not AccValidate_Date_Compare(mskDate_Tab2.Item(i).Text, mskDate_header.Text, "วันที่" & lblName_Tab2_3.Item(i).Caption, "วันที่ใบขอซื้อ (พ.1-01)", DATECMP_LESSER) Then
            If Not tabMenu.Selected(TABFORM.NAME_REMARK) Then
               Call SetFrameSelect(TABFORM.NAME_REMARK)
            End If
            Call SetFocusControl(mskDate_Tab2.Item(i))
            GoTo BEFORE_EXIT
         End If
      End If
   Next
   
   If Not clsValidate.Validate Then
      If Not tabMenu.Selected(TABFORM.NAME_REMARK) Then
         Call SetFrameSelect(TABFORM.NAME_REMARK)
      End If
      GoTo BEFORE_EXIT
   End If
   Set clsValidate = Nothing
   
   Dim tab3count As Integer
   If cboExamine_Tab3.Item(TAB3_E.EXAMINE1).ValueStr = gExamine.Head Then
      tab3count = TAB3_E.EXAMINE4
   Else
      tab3count = 1
   End If
   
   Set clsValidate = New clsValidateCboOfficer
   clsValidate.GroupName = tabMenu.MenuName(TABFORM.EXAM_ASSESS)
   For i = 0 To tab3count - 1
      If cboExamineName_Tab3.Item(i).Text = "" Then
         Call MsgBox("กรุณาระบุชื่อ" & fraTab3_Examine.Caption & "คนที่" & i + 1, vbExclamation, "ข้อควรระวัง")
         If Not tabMenu.Selected(TABFORM.EXAM_ASSESS) Then
            Call SetFrameSelect(TABFORM.EXAM_ASSESS)
         End If
         Call SetFocusControl(cboExamineName_Tab3.Item(i))
         GoTo BEFORE_EXIT
      End If
      If txtExamineName_Tab3.Item(i).Text = "" Then
         Call MsgBox("กรุณาระบุตำแหน่ง" & fraTab3_Examine.Caption & "คนที่" & i + 1, vbExclamation, "ข้อควรระวัง")
         If Not tabMenu.Selected(TABFORM.EXAM_ASSESS) Then
            Call SetFrameSelect(TABFORM.EXAM_ASSESS)
         End If
         Call SetFocusControl(txtExamineName_Tab3.Item(i))
         GoTo BEFORE_EXIT
      End If
      If cboExamine_Tab3.Item(i).Text = "" Then
         Call MsgBox("กรุณาระบุความรับผิดชอบ" & fraTab3_Examine.Caption & "คนที่" & i + 1, vbExclamation, "ข้อควรระวัง")
         If Not tabMenu.Selected(TABFORM.EXAM_ASSESS) Then
            Call SetFrameSelect(TABFORM.EXAM_ASSESS)
         End If
         Call SetFocusControl(cboExamine_Tab3.Item(i))
         GoTo BEFORE_EXIT
      End If
      
      If Not clsValidate.AddCombo(cboExamineName_Tab3.Item(i), True) Then
         If Not tabMenu.Selected(TABFORM.EXAM_ASSESS) Then
            Call SetFrameSelect(TABFORM.EXAM_ASSESS)
         End If
         Call SetFocusControl(cboExamineName_Tab3.Item(i))
         GoTo BEFORE_EXIT
      End If
   Next

   For i = TAB3_E.EXAMINE4 To TAB3_E.COUNT_TAB3E - 1
      blnHaveData = False
      
      If cboExamine_Tab3.Item(i).ValueStr <> "" Or _
         cboExamineName_Tab3.Item(i).Text <> "" Or _
         txtExamineName_Tab3.Item(i).Text <> "" Then
         blnHaveData = True
      End If
               
      If blnHaveData Then
         If cboExamineName_Tab3.Item(i).Text = "" Then
            Call MsgBox("กรุณาระบุชื่อ" & fraTab3_Examine.Caption & "คนที่" & i + 1, vbExclamation, "ข้อควรระวัง")
            If Not tabMenu.Selected(TABFORM.EXAM_ASSESS) Then
               Call SetFrameSelect(TABFORM.EXAM_ASSESS)
            End If
            Call SetFocusControl(cboExamineName_Tab3.Item(i))
            GoTo BEFORE_EXIT
         ElseIf txtExamineName_Tab3.Item(i).Text = "" Then
            Call MsgBox("กรุณาระบุตำแหน่ง" & fraTab3_Examine.Caption & "คนที่" & i + 1, vbExclamation, "ข้อควรระวัง")
            If Not tabMenu.Selected(TABFORM.EXAM_ASSESS) Then
               Call SetFrameSelect(TABFORM.EXAM_ASSESS)
            End If
            Call SetFocusControl(txtExamineName_Tab3.Item(i))
            GoTo BEFORE_EXIT
         ElseIf cboExamine_Tab3.Item(i).Text = "" Then
            Call MsgBox("กรุณาระบุความรับผิดชอบ" & fraTab3_Examine.Caption & "คนที่" & i + 1, vbExclamation, "ข้อควรระวัง")
            If Not tabMenu.Selected(TABFORM.EXAM_ASSESS) Then
               Call SetFrameSelect(TABFORM.EXAM_ASSESS)
            End If
            Call SetFocusControl(cboExamine_Tab3.Item(i))
            GoTo BEFORE_EXIT
         End If
         
         If Not clsValidate.AddCombo(cboExamineName_Tab3.Item(i), True) Then
            If Not tabMenu.Selected(TABFORM.EXAM_ASSESS) Then
               Call SetFrameSelect(TABFORM.EXAM_ASSESS)
            End If
            Call SetFocusControl(cboExamineName_Tab3.Item(i))
            GoTo BEFORE_EXIT
         End If
      End If
   Next
   
   If Not clsValidate.Validate Then
      If Not tabMenu.Selected(TABFORM.EXAM_ASSESS) Then
         Call SetFrameSelect(TABFORM.EXAM_ASSESS)
      End If
      GoTo BEFORE_EXIT
   End If
   Set clsValidate = Nothing
   
   Set clsValidate = New clsValidateCboOfficer
   clsValidate.GroupName = tabMenu.MenuName(TABFORM.EXAM_ASSESS)
   For i = 0 To TAB3_A.COUNT_TAB3A - 1
      If Not clsValidate.AddCombo(cboAssessName_Tab3.Item(i), True) Then
         If Not tabMenu.Selected(TABFORM.EXAM_ASSESS) Then
            Call SetFrameSelect(TABFORM.EXAM_ASSESS)
         End If
         Call SetFocusControl(cboAssessName_Tab3.Item(i))
         GoTo BEFORE_EXIT
      End If
      
      If cboAssessName_Tab3.Item(i).Text <> "" Then
         If txtAssessName_Tab3.Item(i).Text = "" Then
            Call MsgBox("กรุณาระบุตำแหน่ง" & fraTab3_Assess.Caption & "คนที่" & i + 1, vbExclamation, "ข้อควรระวัง")
            If Not tabMenu.Selected(TABFORM.EXAM_ASSESS) Then
               Call SetFrameSelect(TABFORM.EXAM_ASSESS)
            End If
            Call SetFocusControl(txtAssessName_Tab3.Item(i))
            GoTo BEFORE_EXIT
         End If
      Else
         If txtAssessName_Tab3.Item(i).Text <> "" Then
            Call MsgBox("กรุณาระบุชื่อ" & fraTab3_Assess.Caption & "คนที่" & i + 1, vbExclamation, "ข้อควรระวัง")
            If Not tabMenu.Selected(TABFORM.EXAM_ASSESS) Then
               Call SetFrameSelect(TABFORM.EXAM_ASSESS)
            End If
            Call SetFocusControl(cboAssessName_Tab3.Item(i))
            GoTo BEFORE_EXIT
         End If
      End If
   Next
   
   If Not clsValidate.Validate Then
      If Not tabMenu.Selected(TABFORM.EXAM_ASSESS) Then
         Call SetFrameSelect(TABFORM.EXAM_ASSESS)
      End If
      GoTo BEFORE_EXIT
   End If
   Set clsValidate = Nothing
   
   Dim cboValue As String
   
   Select Case gCurrAppPartType
      Case gAppType.App_Part_Type_E, gAppType.App_Part_Type_P
         cboValue = cboProcure.ValueStr
      
      Case gAppType.App_Part_Type_S
         cboValue = cboProcureS.ValueStr
   End Select
   
   If cboValue = gProcureMethod.Quotation Then
      Set clsValidate = New clsValidateCboOfficer
      clsValidate.GroupName = tabMenu.MenuName(TABFORM.RECIEVE_COMMIT)
      For i = 0 To TAB4_R.COUNT_TAB4R - 1
         If Not clsValidate.AddCombo(cboRecieveName_Tab4.Item(i), True) Then
            If Not tabMenu.Selected(TABFORM.RECIEVE_COMMIT) Then
               Call SetFrameSelect(TABFORM.RECIEVE_COMMIT)
            End If
            Call SetFocusControl(cboRecieveName_Tab4.Item(i))
            GoTo BEFORE_EXIT
         End If
         If cboRecieveName_Tab4.Item(i).Text <> "" Then
            If txtRecieveName_Tab4.Item(i).Text = "" Then
               Call MsgBox("กรุณาระบุตำแหน่ง" & fraTab4_Receive.Caption & "คนที่" & i + 1, vbExclamation, "ข้อควรระวัง")
               If Not tabMenu.Selected(TABFORM.RECIEVE_COMMIT) Then
                  Call SetFrameSelect(TABFORM.RECIEVE_COMMIT)
               End If
               Call SetFocusControl(txtRecieveName_Tab4.Item(i))
               GoTo BEFORE_EXIT
            End If
         Else
            If txtRecieveName_Tab4.Item(i).Text <> "" Then
               Call MsgBox("กรุณาระบุชื่อ" & fraTab4_Receive.Caption & "คนที่" & i + 1, vbExclamation, "ข้อควรระวัง")
               If Not tabMenu.Selected(TABFORM.RECIEVE_COMMIT) Then
                  Call SetFrameSelect(TABFORM.RECIEVE_COMMIT)
               End If
               Call SetFocusControl(cboRecieveName_Tab4.Item(i))
               GoTo BEFORE_EXIT
            End If
         End If
      Next
      
      If Not clsValidate.Validate Then
         If Not tabMenu.Selected(TABFORM.RECIEVE_COMMIT) Then
            Call SetFrameSelect(TABFORM.RECIEVE_COMMIT)
         End If
         GoTo BEFORE_EXIT
      End If
      Set clsValidate = Nothing
      
      Set clsValidate = New clsValidateCboOfficer
      clsValidate.GroupName = tabMenu.MenuName(TABFORM.RECIEVE_COMMIT)
      For i = 0 To TAB4_C.COUNT_TAB4C - 1
         If Not clsValidate.AddCombo(cboCommitName_Tab4.Item(i), True) Then
            If Not tabMenu.Selected(TABFORM.RECIEVE_COMMIT) Then
               Call SetFrameSelect(TABFORM.RECIEVE_COMMIT)
            End If
            Call SetFocusControl(cboCommitName_Tab4.Item(i))
            GoTo BEFORE_EXIT
         End If
         If cboCommitName_Tab4.Item(i).Text <> "" Then
            If txtCommitName_Tab4.Item(i).Text = "" Then
               Call MsgBox("กรุณาระบุตำแหน่ง" & fraTab4_Commit.Caption & "คนที่" & i + 1, vbExclamation, "ข้อควรระวัง")
               If Not tabMenu.Selected(TABFORM.RECIEVE_COMMIT) Then
                  Call SetFrameSelect(TABFORM.RECIEVE_COMMIT)
               End If
               Call SetFocusControl(txtCommitName_Tab4.Item(i))
               GoTo BEFORE_EXIT
            End If
         Else
            If txtCommitName_Tab4.Item(i).Text <> "" Then
               Call MsgBox("กรุณาระบุชื่อ" & fraTab4_Commit.Caption & "คนที่" & i + 1, vbExclamation, "ข้อควรระวัง")
               If Not tabMenu.Selected(TABFORM.RECIEVE_COMMIT) Then
                  Call SetFrameSelect(TABFORM.RECIEVE_COMMIT)
               End If
               Call SetFocusControl(cboCommitName_Tab4.Item(i))
               GoTo BEFORE_EXIT
            End If
         End If
      Next
      
      If Not clsValidate.Validate Then
         If Not tabMenu.Selected(TABFORM.RECIEVE_COMMIT) Then
            Call SetFrameSelect(TABFORM.RECIEVE_COMMIT)
         End If
         GoTo BEFORE_EXIT
      End If
      Set clsValidate = Nothing

   ElseIf cboValue = gProcureMethod.Tender Then
      Set clsValidate = New clsValidateCboOfficer
      clsValidate.GroupName = tabMenu.MenuName(TABFORM.TENDERS)
      For i = 0 To TAB5.COUNT_TAB5 - 1
         If i < TAB5.TENDER4 Then
            If cboTenderName_Tab5.Item(i).Text = "" Then
               Call MsgBox("กรุณาระบุชื่อ" & TAB_5_TENDERS & "คนที่" & i + 1, vbExclamation, "ข้อควรระวัง")
               If Not tabMenu.Selected(TABFORM.TENDERS) Then
                  Call SetFrameSelect(TABFORM.TENDERS)
               End If
               Call SetFocusControl(cboTenderName_Tab5.Item(i))
               GoTo BEFORE_EXIT
            End If
            
            If txtTenderName_Tab5.Item(i).Text = "" Then
               Call MsgBox("กรุณาระบุตำแหน่ง" & TAB_5_TENDERS & "คนที่" & i + 1, vbExclamation, "ข้อควรระวัง")
               If Not tabMenu.Selected(TABFORM.TENDERS) Then
                  Call SetFrameSelect(TABFORM.TENDERS)
               End If
               Call SetFocusControl(txtTenderName_Tab5.Item(i))
               GoTo BEFORE_EXIT
            End If
            
            If cboTender_Tab5.Item(i).Text = "" Then
               Call MsgBox("กรุณาระบุความรับผิดชอบ" & TAB_5_TENDERS & "คนที่" & i + 1, vbExclamation, "ข้อควรระวัง")
               If Not tabMenu.Selected(TABFORM.TENDERS) Then
                  Call SetFrameSelect(TABFORM.TENDERS)
               End If
               Call SetFocusControl(cboTender_Tab5.Item(i))
               GoTo BEFORE_EXIT
            End If
         Else
            If cboTenderName_Tab5.Item(i).Text <> "" Then
               If txtTenderName_Tab5.Item(i).Text = "" Then
                  Call MsgBox("กรุณาระบุตำแหน่ง" & TAB_5_TENDERS & "คนที่" & i + 1, vbExclamation, "ข้อควรระวัง")
                  If Not tabMenu.Selected(TABFORM.TENDERS) Then
                     Call SetFrameSelect(TABFORM.TENDERS)
                  End If
                  Call SetFocusControl(txtTenderName_Tab5.Item(i))
                  GoTo BEFORE_EXIT
               End If
            Else
               If txtTenderName_Tab5.Item(i).Text <> "" Then
                  Call MsgBox("กรุณาระบุชื่อ" & TAB_5_TENDERS & "คนที่" & i + 1, vbExclamation, "ข้อควรระวัง")
                  If Not tabMenu.Selected(TABFORM.TENDERS) Then
                     Call SetFrameSelect(TABFORM.TENDERS)
                  End If
                  Call SetFocusControl(cboTenderName_Tab5.Item(i))
                  GoTo BEFORE_EXIT
               End If
            End If
            
            If cboTenderName_Tab5.Item(i).Text <> "" Then
               If cboTender_Tab5.Item(i).Text = "" Then
                  Call MsgBox("กรุณาระบุความรับผิดชอบ" & TAB_5_TENDERS & "คนที่" & i + 1, vbExclamation, "ข้อควรระวัง")
                  If Not tabMenu.Selected(TABFORM.TENDERS) Then
                     Call SetFrameSelect(TABFORM.TENDERS)
                  End If
                  Call SetFocusControl(cboTender_Tab5.Item(i))
                  GoTo BEFORE_EXIT
               End If
            Else
               If cboTender_Tab5.Item(i).Text <> "" Then
                  Call MsgBox("กรุณาระบุชื่อ" & TAB_5_TENDERS & "คนที่" & i + 1, vbExclamation, "ข้อควรระวัง")
                  If Not tabMenu.Selected(TABFORM.TENDERS) Then
                     Call SetFrameSelect(TABFORM.TENDERS)
                  End If
                  Call SetFocusControl(cboTenderName_Tab5.Item(i))
                  GoTo BEFORE_EXIT
               End If
            End If
         End If
         
         If Not clsValidate.AddCombo(cboTenderName_Tab5.Item(i), True) Then
            If Not tabMenu.Selected(TABFORM.TENDERS) Then
               Call SetFrameSelect(TABFORM.TENDERS)
            End If
            Call SetFocusControl(cboTenderName_Tab5.Item(i))
            GoTo BEFORE_EXIT
         End If
      Next
      
      If Not clsValidate.Validate Then
         If Not tabMenu.Selected(TABFORM.TENDERS) Then
            Call SetFrameSelect(TABFORM.TENDERS)
         End If
         GoTo BEFORE_EXIT
      End If
      Set clsValidate = Nothing
   End If

   ValidateForm = True

BEFORE_EXIT:
   Exit Function
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateForm")
   Err.Raise gErrhandler.LastErrNo, "ValidateForm", gErrhandler.LastErrMsg
End Function

Private Function ValidateDetail() As Boolean
   On Error GoTo errHandle
   
   ValidateDetail = False
   
   If Not AccValidate_Date(mskDate_header.Text, lblDate_header.Caption, True, True) Then
      mLock.UnlockUI
      If mskDate_header.Enabled And mskDate_header.Visible Then
         mskDate_header.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Number(txtQutPrice.Text, "ราคาที่สืบทราบ", True, False) Then
      mLock.UnlockUI
      If txtQutPrice.Enabled And txtQutPrice.Visible Then
         txtQutPrice.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   ValidateDetail = True
   
BEFORE_EXIT:
   Exit Function
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateDetail")
   Err.Raise gErrhandler.LastErrNo, "ValidateDetail", gErrhandler.LastErrMsg
End Function

Private Function ValidateDetailS() As Boolean
   On Error GoTo errHandle
   
   Dim i As Integer
   
   ValidateDetailS = False
   
   If Not AccValidate_Date(mskDate_header.Text, lblDate_header.Caption, True, True) Then
      mLock.UnlockUI
      If mskDate_header.Enabled And mskDate_header.Visible Then
         mskDate_header.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If txtRepairDesc.Text = "" Then
      Call MsgBox(GetMsg(Missing_Data, "รายละเอียด") _
         , vbExclamation _
         , MSG_TITLE_EXCLAMATION)
      Call SetFocusControl(txtRepairDesc)
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Number(txtQuantityS.Text, "จำนวน", True, True) Then
      Call SetFocusControl(txtQuantityS)
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Number(txtQutPriceS.Text, "ราคาที่สืบทราบ", True, False) Then
      Call SetFocusControl(txtQutPriceS)
      GoTo BEFORE_EXIT
   End If
   
   If mCArray.ItemCount > 0 Then
      If optServiceType(1).value Then
         For i = 1 To mCArray.ItemCount
            If mCArray(i, GRID_DATA_S.COL_SERVICE_DESC) = txtRepairDesc.Text Then
               If i = grdDataS.row And FormModeDetailS = Ready Then Exit For
               Call MsgBox(GetMsg(Duplicate_Data, "รายละเอียดการการจ้าง") _
                  , vbExclamation _
                  , MSG_TITLE_EXCLAMATION)
               Call SetFocusControl(txtRepairDesc)
               GoTo BEFORE_EXIT
            End If
         Next
      ElseIf optServiceType(0).value Then
         For i = 1 To mCArray.ItemCount
            If mCArray(i, GRID_DATA_S.COL_OFF_EQ_ID) = txtOffEqNo.tag And mCArray(i, GRID_DATA_S.COL_SERVICE_DESC) = txtRepairDesc.Text Then
               If i = grdDataS.row And FormModeDetailS = Ready Then Exit For
               Call MsgBox(GetMsg(Duplicate_Data, "รายละเอียดการการจ้าง") _
                  , vbExclamation _
                  , MSG_TITLE_EXCLAMATION)
               Call SetFocusControl(txtRepairDesc)
               GoTo BEFORE_EXIT
            End If
         Next
      End If
   End If
   
   ValidateDetailS = True
   
BEFORE_EXIT:
   Exit Function
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateDetailS")
   Err.Raise gErrhandler.LastErrNo, "ValidateDetail", gErrhandler.LastErrMsg
End Function

Private Sub CalculateDate()
   On Error GoTo errHandle
   
   Dim DiffDay As Integer
   
   If Not AccValidate_Date(mskFinishDateS_Fr.Text, lblFinishDateS_Fr.Caption, _
      True, False, False) Or _
      Not AccValidate_Date(mskFinishDateS_To.Text, lblFinishDateS_To.Caption, _
      True, False, False) Then
      txtFinishDateS.Text = ""
      GoTo BEFORE_EXIT
   End If
   
   If DateCompare(mskFinishDateS_Fr.Text, mskFinishDateS_To.Text) < 0 Then
      txtFinishDateS.Text = ""
      GoTo BEFORE_EXIT
   End If
   
   DiffDay = CDate(mskFinishDateS_To.Text) - CDate(mskFinishDateS_Fr.Text) + 1
   If DiffDay < 1 Then DiffDay = 1
   
   txtFinishDateS.Text = Format_Number(DiffDay, 0)
   
BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CalculateF141Amt")
   Err.Raise gErrhandler.LastErrNo, "CalculateF141Amt", gErrhandler.LastErrMsg
End Sub

Private Sub AfterGetData()
   On Error GoTo errHandle
   Dim grdRow As Integer
   
   FormMode = Ready
   
   Call SetFormMode(FormMode)
   
   Call SetUI
   
   Select Case gCurrAppPartType
      Case gAppType.App_Part_Type_E, gAppType.App_Part_Type_P
         grdData.row = 1
         grdRow = grdData.row
         
      Case gAppType.App_Part_Type_S
         grdDataS.row = 1
         grdRow = grdDataS.row
   End Select
   
   Call SetGrdUI(grdRow)
   Call SetReqStatus
   Call SetReserveStatus
   Call RefreshLastPrice
   Call SetPriorityLabel
   'Call SetComboExamineOption
   Call SetFrameSelect(TABFORM.MAIN_TAB)
   If gCurrAppPartType = gAppType.App_Part_Type_S Then
      FormModeDetailS = initial
      Call SetFormModeDetailS(FormModeDetailS)
      grdRow = 1
      Call SetGrdUI(grdRow)
   End If
   
BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AfterGetData")
   Err.Raise gErrhandler.LastErrNo, "AfterGetData", gErrhandler.LastErrMsg
End Sub

Private Sub grdData_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
   On Error GoTo errHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If f101_data Is Nothing Then GoTo BEFORE_EXIT
   If f101_data.GET_F101_ID = "" And mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT
   Call SetGrdUI(grdData.row)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdDataS_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
   On Error GoTo errHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If f101_data Is Nothing Then GoTo BEFORE_EXIT
   If f101_data.GET_F101_ID = "" And mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT
   Call SetGrdUI(grdDataS.row)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdDataS_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskFinishDateS_Fr_Change()
   On Error GoTo errHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call CalculateDate
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskFinishDateS_Fr_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskFinishDateS_Fr_GotFocus()
   On Error GoTo errHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call SetHighLightMaskEdBox(mskFinishDateS_Fr)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskFinishDateS_Fr_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskFinishDateS_To_GotFocus()
   On Error GoTo errHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call SetHighLightMaskEdBox(mskFinishDateS_To)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskFinishDateS_To_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskFinishDateS_To_Change()
   On Error GoTo errHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call CalculateDate
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskFinishDateS_To_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optServiceType_Click(Index As Integer)
   On Error GoTo errHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   '   f1281_data.SET_REF_TYPE = REF_TYPE_F109
   '
   '   If f1281_data.GET_F128_ID <> "" Then
   '      Call ClearUI(REF)
   '   End If
   If optServiceType(Index).value Then
      Call SetServiceTypeEnabled(Index)
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "optServiceType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub tabMenu_Click(Index As Integer)
   On Error GoTo errHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call SetFrameSelect(Index)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "tabMenu_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub btnAdd_Click()
   On Error GoTo errHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If gCurrAppPartType = gAppType.App_Part_Type_S Then optServiceType(0).value = True
   
   FormMode = Add
   Call SetFormMode(FormMode)
   Call Clear
   If gCurrAppPartType = gAppType.App_Part_Type_S Then
      Call ClearS
      Call ClearSDetail
     
      FormModeDetailS = Ready
      Call SetServiceTypeEnabled(SERVICE_TYPE_S.SERVICE_TYPE_S_R)
      Call SetFormModeDetailS(FormModeDetailS)
   End If
   Call SetFrameSelect(TABFORM.MAIN_TAB)
   Call HaveData
   Call SetTabOption
   Call SetComboExamineOption
   mLock.UnlockUI
   txtF101_No.SetFocus
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "btnAdd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub btnEdit_Click()
   On Error GoTo errHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   FormMode = edit
   Call SetFormMode(FormMode)
   If gCurrAppPartType = gAppType.App_Part_Type_S Then
      FormModeDetailS = Ready
      Call SetFormModeDetailS(FormModeDetailS)
   End If
   Call SetTabOption
   Call SetComboExamineOption
   If cboVAT.ValueStr = gVatType.NoVat Then txtVat.Locked = True
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "btnEdit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub btnEditDetail_Click()
   On Error GoTo errHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If mCArray.ItemCount = 0 Or grdData.row = 0 Then GoTo BEFORE_EXIT
   If Not ValidateDetail Then GoTo BEFORE_EXIT
   If Not EditRowData(grdData.row) Then GoTo BEFORE_EXIT
   Call CalculateWithVatType
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "btnEditDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub btnSave_Click()
   On Error GoTo errHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not ValidateForm Then GoTo BEFORE_EXIT
   
   Call GetUI
   
   If Not SaveData Then GoTo BEFORE_EXIT
   If Not GetData(f101_data.GET_F101_NO) Then GoTo BEFORE_EXIT
   Call AfterGetData
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "btnAdd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub btnCancel_Click()
   On Error GoTo errHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim blnIsEditMode As Boolean
   
   If FormMode = edit Then blnIsEditMode = True
   
   Call Clear
   If gCurrAppPartType = gAppType.App_Part_Type_S Then
      Call ClearS
      Call SetServiceTypeEnabled(SERVICE_TYPE_S.SERVICE_TYPE_S_R)
   End If
   
   If blnIsEditMode Then
      If GetData(f101_data.GET_LAST_F101_NO) Then
         Call AfterGetData
         GoTo BEFORE_EXIT
      End If
   End If
   
   If gCurrAppPartType = gAppType.App_Part_Type_S Then optServiceType(0).value = True
   FormMode = initial
   Call SetFormMode(FormMode)
   If gCurrAppPartType = gAppType.App_Part_Type_S Then
      FormModeDetailS = initial
      Call SetFormModeDetailS(FormModeDetailS)
   End If
   Call SetComboExamineOption
   Call SetFrameSelect(TABFORM.MAIN_TAB)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "btnCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtF101_No_Change()
   On Error GoTo errHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If FormMode <> initial And FormMode <> Ready Then GoTo BEFORE_EXIT
   If f101_data.GET_F101_ID = "" Then GoTo BEFORE_EXIT
   Call Clear(True)
   FormMode = initial
   Call SetFormMode(FormMode)
   If gCurrAppPartType = gAppType.App_Part_Type_S Then
      Call ClearS
      Call ClearSDetail
      FormModeDetailS = initial
      Call SetFormModeDetailS(FormModeDetailS)
   End If
   Call SetComboExamineOption
   Call SetFrameSelect(TABFORM.MAIN_TAB)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtF101_No_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtF101_No_KeyPress(KeyAscii As Integer)
   On Error GoTo errHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
    
   If KeyAscii <> vbKeyReturn Then GoTo BEFORE_EXIT
   If FormMode <> initial And FormMode <> Ready Then GoTo BEFORE_EXIT
   
   If Not CheckKeyPress_Permission(btnSearch.tag, vbKeyReturn) Then
      mLock.UnlockUI
      If txtF101_No.Enabled And txtF101_No.Visible Then
         txtF101_No.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtF101_No.Text, lblF101.Caption, 1, 20, True, False) Then
      mLock.UnlockUI
      If txtF101_No.Enabled And txtF101_No.Visible Then
         txtF101_No.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not GetData(txtF101_No.Text) Then GoTo BEFORE_EXIT
   Call AfterGetData
    
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtF101_No_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboName_Tab2_Click(Index As Integer)
   On Error GoTo errHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   txtName_Tab2.Item(Index).Text = cboName_Tab2.Item(Index).Text2

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboName_Tab2_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboName_Tab2_Change(Index As Integer)
   On Error GoTo errHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   txtName_Tab2.Item(Index).Text = ""

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboName_Tab2_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboCommitName_Tab4_Click(Index As Integer)
   On Error GoTo errHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   txtCommitName_Tab4.Item(Index).Text = cboCommitName_Tab4.Item(Index).Text2

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboCommitName_Tab4_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboCommitName_Tab4_Change(Index As Integer)
   On Error GoTo errHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   txtCommitName_Tab4.Item(Index).Text = ""

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboCommitName_Tab4_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboRecieveName_Tab4_Click(Index As Integer)
   On Error GoTo errHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   txtRecieveName_Tab4.Item(Index).Text = cboRecieveName_Tab4.Item(Index).Text2

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboRecieveName_Tab4_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboRecieveName_Tab4_Change(Index As Integer)
   On Error GoTo errHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   txtRecieveName_Tab4.Item(Index).Text = ""

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboRecieveName_Tab4_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboAssessName_Tab3_Click(Index As Integer)
   On Error GoTo errHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   txtAssessName_Tab3.Item(Index).Text = cboAssessName_Tab3.Item(Index).Text2

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboAssessName_Tab3_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboAssessName_Tab3_Change(Index As Integer)
   On Error GoTo errHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   txtAssessName_Tab3.Item(Index).Text = ""

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboAssessName_Tab3_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboExamineName_Tab3_Click(Index As Integer)
   On Error GoTo errHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   txtExamineName_Tab3.Item(Index).Text = cboExamineName_Tab3.Item(Index).Text2

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboExamineName_Tab3_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboExamineName_Tab3_Change(Index As Integer)
   On Error GoTo errHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   txtExamineName_Tab3.Item(Index).Text = ""

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboExamineName_Tab3_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboTenderName_Tab5_Click(Index As Integer)
   On Error GoTo errHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   txtTenderName_Tab5.Item(Index).Text = cboTenderName_Tab5.Item(Index).Text2

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboTenderName_Tab5_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboTenderName_Tab5_Change(Index As Integer)
   On Error GoTo errHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   txtTenderName_Tab5.Item(Index).Text = ""

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboTenderName_Tab5_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboProcure_Click()
   On Error GoTo errHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call SetTabOption
   Call SetPriorityLabel
   Call SetComboExamineOption
    
   Call ProcureMethod_OnChange

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboProcure_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboExamine_Tab3_Click(Index As Integer)
   On Error GoTo errHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Index = TAB3_E.EXAMINE1 Then Call SetComboExamineOption

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboExamine_Tab3_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub btnSearch_Click()
   On Error GoTo errHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not LstData Then GoTo BEFORE_EXIT
   If Not GetData(f101_data.GET_F101_NO) Then GoTo BEFORE_EXIT
   Call AfterGetData
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "btnSearch_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub btnDate_header_Click()
   On Error GoTo errHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClickCalendar(mskDate_header)
   mLock.UnlockUI
   mskDate_header.SetFocus
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "btnDate_header_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub btnDate_Tab2_Click(Index As Integer)
   On Error GoTo errHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClickCalendar(mskDate_Tab2.Item(Index))
   mLock.UnlockUI
   mskDate_Tab2.Item(Index).SetFocus
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "btnDate_Tab2_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub btnF101_No_Click()
   On Error GoTo errHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not LstData Then GoTo BEFORE_EXIT
   If Not GetData(f101_data.GET_F101_NO) Then GoTo BEFORE_EXIT
   Call AfterGetData
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "btnF101_No_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub btnDelete_Click()
   On Error GoTo errHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If MsgBox(GetMsg(Delete_Data_Confirm) _
      , vbYesNo + vbQuestion + vbDefaultButton2 _
      , MSG_TITLE_QUESTION) _
      = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   If Not DeleteData() Then GoTo BEFORE_EXIT
   Call Clear
   FormMode = initial
   Call SetFormMode(FormMode)
   If gCurrAppPartType = gAppType.App_Part_Type_S Then
      Call SetServiceTypeEnabled(SERVICE_TYPE_S.SERVICE_TYPE_S_R)
      Call ClearS
      Call ClearSDetail
      FormModeDetailS = initial
      Call SetFormModeDetailS(FormModeDetailS)
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "btnDelete_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub btnF20_Click()
   On Error GoTo errHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim grdRow As Integer

   Select Case gCurrAppPartType
      Case gAppType.App_Part_Type_E, gAppType.App_Part_Type_P
         If Not LstF20 Then GoTo BEFORE_EXIT
         If Not GetRefF20 Then GoTo BEFORE_EXIT
         Call SetUIByF20
         grdData.row = 1
         grdRow = grdData.row
      Case gAppType.App_Part_Type_S
         If Not LstF409 Then GoTo BEFORE_EXIT
         If Not GetRefF409 Then GoTo BEFORE_EXIT
         Call SetUIByF409
         grdDataS.row = 1
         grdRow = grdDataS.row
   End Select
   
   Call RefreshLastPrice
   Call SetGrdUI(grdRow)
   Call CalculateWithVatType
   If gCurrAppPartType = gAppType.App_Part_Type_S Then
      FormModeDetailS = Ready
      Call SetFormModeDetailS(FormModeDetailS)
   End If
   Call HaveData
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "btnF20_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboVAT_Click()
   On Error GoTo errHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Select Case cboVAT.ValueStr
      Case gVatType.IncVat, gVatType.ExcVat
         If Len(txtVat.Text) = 0 Then
            If Not GetVat Then GoTo BEFORE_EXIT
            txtVat.Text = f101_data.GET_E6VAT.GET_VAT_RATE
         ElseIf CLng(txtVat.Text) = 0 Then
            If Not GetVat Then GoTo BEFORE_EXIT
            txtVat.Text = f101_data.GET_E6VAT.GET_VAT_RATE
         End If
         txtVat.Locked = False
         
      Case gVatType.NoVat
         txtVat.Text = ""
         txtVat.Locked = True
   End Select
   
   If mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT
   Call CalculateWithVatType
   Call RefreshLastPrice
   
   If gCurrAppPartType = gAppType.App_Part_Type_S Then
      If FormModeDetailS = Add Then GoTo BEFORE_EXIT
   End If
   Call SetGrdUI(grdData.row)
    
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboVAT_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub btnReqReserved_Click()
   On Error GoTo errHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
    
   If Not MsgBox("ต้องการส่งกันงบฯหรือไม่", vbQuestion + vbYesNo, "ส่งกันงบฯ") = vbYes Then GoTo BEFORE_EXIT
   If Not SendData(RESERVE_SERVICE_OPTION.REQ_RESERVE) Then GoTo BEFORE_EXIT
   
   Call SetReqStatus
   Call SetReserveStatus
   Call SetDocByReqStatus
    
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "btnReqReserved_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub btnCancelReqReserved_Click()
   On Error GoTo errHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
    
   If Not MsgBox("ต้องการยกเลิกส่งกันงบฯหรือไม่", vbQuestion + vbYesNo, "ยกเลิกส่งกันงบฯ") = vbYes Then GoTo BEFORE_EXIT
   If Not SendData(RESERVE_SERVICE_OPTION.CANCEL_RESERVE) Then GoTo BEFORE_EXIT
   
   Call SetReqStatus
   Call SetReserveStatus
   Call SetDocByReqStatus
    
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "btnCancelReqReserved_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtQutPrice_Change()
   On Error GoTo errHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If txtQutPrice.Text = "" Then
      txtSumQutPrice.Text = ""
   Else
      txtSumQutPrice.Text = Format_Number(val(UnFormat_Number(txtQutPrice.Text)) * val(UnFormat_Number(txtQuantity.Text, 0)))
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtVAT_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtQutPriceS_Change()
   On Error GoTo errHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If txtQuantityS.Text = "" Or txtQutPriceS.Text = "" Then
      txtSumQutPriceS.Text = ""
   Else
      txtSumQutPriceS.Text = Format_Number(val(UnFormat_Number(txtQutPriceS.Text)) * val(UnFormat_Number(txtQuantityS.Text, 0)))
   End If
    
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtVAT_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtQuantityS_Change()
   On Error GoTo errHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If txtQuantityS.Text = "" Or txtQutPriceS.Text = "" Then
      txtSumQutPriceS.Text = ""
   Else
      txtSumQutPriceS.Text = Format_Number(val(UnFormat_Number(txtQuantityS.Text)) * val(UnFormat_Number(txtQutPriceS.Text)))
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtVAT_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtVAT_Change()
   On Error GoTo errHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
    
   If mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT
   Call CalculateWithVatType
   Call RefreshLastPrice
    
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtVAT_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub btnExit_Click()
   Call Me.Hide
   RaiseEvent UnloadForm
   Call Unload(Me)
End Sub

Private Sub Form_Unload(Cancel As Integer)
   Call Clear
   Set mCArray = Nothing
   Set mCGridEx = Nothing
   Set f101_service = Nothing
   Set f101_data = Nothing
End Sub

Private Sub SetFocusControl(frmUI As control)
   On Error GoTo errHandle

   If Not TypeOf frmUI Is GridEX And _
      Not TypeOf frmUI Is SmartTab And _
      Not TypeOf frmUI Is CheckBox And _
      Not TypeOf frmUI Is MaskEdBox And _
      Not TypeOf frmUI Is ComboSelect And _
      Not TypeOf frmUI Is SmartTextBox And _
      Not TypeOf frmUI Is CommandButton And _
      Not TypeOf frmUI Is OptionButton Then GoTo BEFORE_EXIT
      
   If Not mLock Is Nothing Then mLock.UnlockUI
   If frmUI.Visible And frmUI.Enabled Then
      frmUI.SetFocus
   End If

BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetFocusControl")
   Err.Raise gErrhandler.LastErrNo, "SetFocusControl", gErrhandler.LastErrMsg
End Sub
