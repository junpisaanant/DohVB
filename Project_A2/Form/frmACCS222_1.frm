VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmACCS208_1 
   BackColor       =   &H80000014&
   BorderStyle     =   0  'None
   Caption         =   "ค้นหาข้อมูลใบแจ้งเตือนการค้างชำระค่าเช่า"
   ClientHeight    =   4530
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11400
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4530
   ScaleWidth      =   11400
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame 
      BackColor       =   &H80000018&
      Height          =   4525
      Index           =   0
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11400
      Begin VB.ComboBox cboMonth 
         Height          =   315
         Left            =   2835
         Style           =   2  'Dropdown List
         TabIndex        =   59
         Top             =   135
         Width           =   1320
      End
      Begin VB.CommandButton cmd_User 
         Caption         =   "..."
         Height          =   320
         Index           =   2
         Left            =   6570
         TabIndex        =   58
         Top             =   150
         Width           =   375
      End
      Begin VB.Frame Frame5 
         BackColor       =   &H80000018&
         Caption         =   "ชำระด้วย"
         Height          =   3255
         Left            =   7880
         TabIndex        =   52
         Top             =   810
         Width           =   3350
         Begin VB.ComboBox Combo1 
            Height          =   315
            Left            =   1200
            Style           =   2  'Dropdown List
            TabIndex        =   83
            Top             =   1500
            Width           =   1890
         End
         Begin VB.ComboBox cboChequeType 
            Height          =   315
            Left            =   1200
            Style           =   2  'Dropdown List
            TabIndex        =   81
            Top             =   840
            Width           =   1900
         End
         Begin VB.ComboBox cboBank 
            Height          =   315
            Left            =   1200
            Style           =   2  'Dropdown List
            TabIndex        =   70
            Top             =   1170
            Width           =   1890
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Left            =   2340
            Style           =   1  'Graphical
            TabIndex        =   69
            TabStop         =   0   'False
            Top             =   2490
            Width           =   375
         End
         Begin VB.OptionButton optCash 
            BackColor       =   &H80000018&
            Caption         =   "เงินสด"
            Height          =   255
            Index           =   0
            Left            =   90
            TabIndex        =   54
            Top             =   270
            Width           =   855
         End
         Begin VB.OptionButton optCheqe 
            BackColor       =   &H80000018&
            Caption         =   " เช็ค"
            Height          =   255
            Index           =   0
            Left            =   90
            TabIndex        =   53
            Top             =   585
            Value           =   -1  'True
            Width           =   825
         End
         Begin EMS.SmartTextBox txtCash 
            Height          =   315
            Index           =   0
            Left            =   1320
            TabIndex        =   55
            Top             =   270
            Width           =   1455
            _extentx        =   2566
            _extenty        =   556
            alignment       =   0
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0
            maxlength       =   0
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   ""
            fixlength       =   0
            textfont        =   "frmACCS208_1.frx":0000
            textfont        =   "frmACCS208_1.frx":002C
         End
         Begin EMS.SmartTextBox txtBranch 
            Height          =   315
            Index           =   0
            Left            =   1200
            TabIndex        =   71
            Top             =   1830
            Width           =   1860
            _extentx        =   3281
            _extenty        =   556
            alignment       =   0
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            maxlength       =   0
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   " ปทุมธานี"
            fixlength       =   0
            textfont        =   "frmACCS208_1.frx":0058
            textfont        =   "frmACCS208_1.frx":0084
         End
         Begin EMS.SmartTextBox txtAccount_NO 
            Height          =   315
            Index           =   0
            Left            =   1200
            TabIndex        =   72
            Top             =   2160
            Width           =   1080
            _extentx        =   1905
            _extenty        =   556
            alignment       =   2
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            maxlength       =   0
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   "410237"
            fixlength       =   0
            textfont        =   "frmACCS208_1.frx":00B0
            textfont        =   "frmACCS208_1.frx":00DC
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Left            =   1200
            TabIndex        =   73
            Top             =   2490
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
         Begin EMS.SmartTextBox txtMoney 
            Height          =   315
            Index           =   0
            Left            =   1200
            TabIndex        =   74
            Top             =   2820
            Width           =   1455
            _extentx        =   2566
            _extenty        =   556
            alignment       =   1
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0
            maxlength       =   0
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   "292,918.00 "
            fixlength       =   0
            textfont        =   "frmACCS208_1.frx":0108
            textfont        =   "frmACCS208_1.frx":0134
         End
         Begin VB.Label Label18 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "โอนเข้าบัญชี"
            Height          =   195
            Left            =   240
            TabIndex        =   84
            Top             =   1560
            Width           =   870
         End
         Begin VB.Label Label17 
            BackColor       =   &H80000018&
            Caption         =   "ประเภทเช็ค"
            Height          =   195
            Left            =   255
            TabIndex        =   82
            Top             =   900
            Width           =   855
         End
         Begin VB.Label lblBranch 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "สาขา"
            Height          =   195
            Index           =   0
            Left            =   780
            TabIndex        =   80
            Top             =   1890
            Width           =   330
         End
         Begin VB.Label lblAccount_NO 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "เลขที่"
            Height          =   195
            Index           =   0
            Left            =   750
            TabIndex        =   79
            Top             =   2220
            Width           =   360
         End
         Begin VB.Label lblSaveDate 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "ลงวันที่"
            Height          =   195
            Index           =   0
            Left            =   630
            TabIndex        =   78
            Top             =   2550
            Width           =   480
         End
         Begin VB.Label Total 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "จำนวนเงิน"
            Height          =   195
            Index           =   0
            Left            =   345
            TabIndex        =   77
            Top             =   2880
            Width           =   765
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "บาท"
            Height          =   195
            Index           =   1
            Left            =   2805
            TabIndex        =   76
            Top             =   2880
            Width           =   285
         End
         Begin VB.Label Label16 
            BackColor       =   &H80000018&
            Caption         =   "เช็คธนาคาร"
            Height          =   195
            Left            =   285
            TabIndex        =   75
            Top             =   1230
            Width           =   825
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "บาท"
            Height          =   195
            Index           =   0
            Left            =   2865
            TabIndex        =   56
            Top             =   330
            Width           =   285
         End
      End
      Begin VB.Frame Frame6 
         BackColor       =   &H80000018&
         Caption         =   "รายละเอียดการชำระค่าเช่า"
         Height          =   3255
         Left            =   90
         TabIndex        =   1
         Top             =   810
         Width           =   7740
         Begin EMS.SmartTextBox txtAmount_Total 
            Height          =   315
            Left            =   6380
            TabIndex        =   2
            Top             =   2880
            Width           =   1200
            _extentx        =   2117
            _extenty        =   556
            alignment       =   1
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   192
            enabled         =   0
            maxlength       =   0
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   "5,795.00 "
            fixlength       =   0
            textfont        =   "frmACCS208_1.frx":0160
            textfont        =   "frmACCS208_1.frx":018C
         End
         Begin EMS.SmartTextBox txtAmount_Tax 
            Height          =   315
            Left            =   6380
            TabIndex        =   3
            Top             =   2520
            Width           =   1200
            _extentx        =   2117
            _extenty        =   556
            alignment       =   1
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   "-  "
            fixlength       =   0
            textfont        =   "frmACCS208_1.frx":01B8
            textfont        =   "frmACCS208_1.frx":01E4
         End
         Begin EMS.SmartTextBox txtAmount_VAT 
            Height          =   315
            Left            =   6380
            TabIndex        =   4
            Top             =   2160
            Width           =   1200
            _extentx        =   2117
            _extenty        =   556
            alignment       =   1
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   "5,795.00 "
            fixlength       =   0
            textfont        =   "frmACCS208_1.frx":0210
            textfont        =   "frmACCS208_1.frx":023C
         End
         Begin EMS.SmartTextBox txtAmount_S 
            Height          =   315
            Left            =   6380
            TabIndex        =   5
            Top             =   1800
            Width           =   1200
            _extentx        =   2117
            _extenty        =   556
            alignment       =   1
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   "1,225.00 "
            fixlength       =   0
            textfont        =   "frmACCS208_1.frx":0268
            textfont        =   "frmACCS208_1.frx":0294
         End
         Begin EMS.SmartTextBox txtAmount_O 
            Height          =   315
            Left            =   6380
            TabIndex        =   6
            Top             =   1440
            Width           =   1200
            _extentx        =   2117
            _extenty        =   556
            alignment       =   1
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   "-  "
            fixlength       =   0
            textfont        =   "frmACCS208_1.frx":02C0
            textfont        =   "frmACCS208_1.frx":02EC
         End
         Begin EMS.SmartTextBox txtAmount_C 
            Height          =   315
            Left            =   6380
            TabIndex        =   7
            Top             =   1080
            Width           =   1200
            _extentx        =   2117
            _extenty        =   556
            alignment       =   1
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   "-  "
            fixlength       =   0
            textfont        =   "frmACCS208_1.frx":0318
            textfont        =   "frmACCS208_1.frx":0344
         End
         Begin EMS.SmartTextBox txtAmount_V 
            Height          =   315
            Left            =   6380
            TabIndex        =   8
            Top             =   720
            Width           =   1200
            _extentx        =   2117
            _extenty        =   556
            alignment       =   1
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   "4,570.00 "
            fixlength       =   0
            textfont        =   "frmACCS208_1.frx":0370
            textfont        =   "frmACCS208_1.frx":039C
         End
         Begin EMS.SmartTextBox txtPayment_Total 
            Height          =   315
            Left            =   5130
            TabIndex        =   9
            Top             =   2880
            Width           =   1200
            _extentx        =   2117
            _extenty        =   556
            alignment       =   1
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   12582912
            enabled         =   0
            maxlength       =   0
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   "292,918.00 "
            fixlength       =   0
            textfont        =   "frmACCS208_1.frx":03C8
            textfont        =   "frmACCS208_1.frx":03F4
         End
         Begin EMS.SmartTextBox txtPayment_Tax 
            Height          =   315
            Left            =   5130
            TabIndex        =   10
            Top             =   2520
            Width           =   1200
            _extentx        =   2117
            _extenty        =   556
            alignment       =   1
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   "-  "
            fixlength       =   0
            textfont        =   "frmACCS208_1.frx":0420
            textfont        =   "frmACCS208_1.frx":044C
         End
         Begin EMS.SmartTextBox txtPayment_VAT 
            Height          =   315
            Left            =   5130
            TabIndex        =   11
            Top             =   2160
            Width           =   1200
            _extentx        =   2117
            _extenty        =   556
            alignment       =   1
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   "292,918.00 "
            fixlength       =   0
            textfont        =   "frmACCS208_1.frx":0478
            textfont        =   "frmACCS208_1.frx":04A4
         End
         Begin EMS.SmartTextBox txtPayment_S 
            Height          =   315
            Left            =   5130
            TabIndex        =   12
            Top             =   1800
            Width           =   1200
            _extentx        =   2117
            _extenty        =   556
            alignment       =   1
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   16777215
            scrollbars      =   0
            tabonenter      =   0
            text            =   "-  "
            fixlength       =   0
            textfont        =   "frmACCS208_1.frx":04D0
            textfont        =   "frmACCS208_1.frx":04FC
         End
         Begin EMS.SmartTextBox txtPayment_O 
            Height          =   315
            Left            =   5130
            TabIndex        =   13
            Top             =   1440
            Width           =   1200
            _extentx        =   2117
            _extenty        =   556
            alignment       =   1
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   16777215
            scrollbars      =   0
            tabonenter      =   0
            text            =   "-  "
            fixlength       =   0
            textfont        =   "frmACCS208_1.frx":0528
            textfont        =   "frmACCS208_1.frx":0554
         End
         Begin EMS.SmartTextBox txtPayment_C 
            Height          =   315
            Left            =   5130
            TabIndex        =   14
            Top             =   1080
            Width           =   1200
            _extentx        =   2117
            _extenty        =   556
            alignment       =   1
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   16777215
            scrollbars      =   0
            tabonenter      =   0
            text            =   "-  "
            fixlength       =   0
            textfont        =   "frmACCS208_1.frx":0580
            textfont        =   "frmACCS208_1.frx":05AC
         End
         Begin EMS.SmartTextBox txtPayment_V 
            Height          =   315
            Left            =   5130
            TabIndex        =   15
            Top             =   720
            Width           =   1200
            _extentx        =   2117
            _extenty        =   556
            alignment       =   1
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   16777215
            scrollbars      =   0
            tabonenter      =   0
            text            =   "-  "
            fixlength       =   0
            textfont        =   "frmACCS208_1.frx":05D8
            textfont        =   "frmACCS208_1.frx":0604
         End
         Begin EMS.SmartTextBox SmartTextBox32 
            Height          =   315
            Left            =   3890
            TabIndex        =   16
            Top             =   2880
            Width           =   1200
            _extentx        =   2117
            _extenty        =   556
            alignment       =   1
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0
            maxlength       =   0
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   "298,713.00 "
            fixlength       =   0
            textfont        =   "frmACCS208_1.frx":0630
            textfont        =   "frmACCS208_1.frx":065C
         End
         Begin EMS.SmartTextBox SmartTextBox31 
            Height          =   315
            Left            =   3890
            TabIndex        =   17
            Top             =   2520
            Width           =   1200
            _extentx        =   2117
            _extenty        =   556
            alignment       =   1
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   "-  "
            fixlength       =   0
            textfont        =   "frmACCS208_1.frx":0688
            textfont        =   "frmACCS208_1.frx":06B4
         End
         Begin EMS.SmartTextBox SmartTextBox30 
            Height          =   315
            Left            =   3890
            TabIndex        =   18
            Top             =   2160
            Width           =   1200
            _extentx        =   2117
            _extenty        =   556
            alignment       =   1
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   "298,713.00 "
            fixlength       =   0
            textfont        =   "frmACCS208_1.frx":06E0
            textfont        =   "frmACCS208_1.frx":070C
         End
         Begin EMS.SmartTextBox SmartTextBox29 
            Height          =   315
            Left            =   3890
            TabIndex        =   19
            Top             =   1800
            Width           =   1200
            _extentx        =   2117
            _extenty        =   556
            alignment       =   1
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   "1,225.00 "
            fixlength       =   0
            textfont        =   "frmACCS208_1.frx":0738
            textfont        =   "frmACCS208_1.frx":0764
         End
         Begin EMS.SmartTextBox SmartTextBox28 
            Height          =   315
            Left            =   3890
            TabIndex        =   20
            Top             =   1440
            Width           =   1200
            _extentx        =   2117
            _extenty        =   556
            alignment       =   1
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   "-  "
            fixlength       =   0
            textfont        =   "frmACCS208_1.frx":0790
            textfont        =   "frmACCS208_1.frx":07BC
         End
         Begin EMS.SmartTextBox SmartTextBox27 
            Height          =   315
            Left            =   3890
            TabIndex        =   21
            Top             =   1080
            Width           =   1200
            _extentx        =   2117
            _extenty        =   556
            alignment       =   1
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   "-  "
            fixlength       =   0
            textfont        =   "frmACCS208_1.frx":07E8
            textfont        =   "frmACCS208_1.frx":0814
         End
         Begin EMS.SmartTextBox SmartTextBox26 
            Height          =   315
            Left            =   3890
            TabIndex        =   22
            Top             =   720
            Width           =   1200
            _extentx        =   2117
            _extenty        =   556
            alignment       =   1
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   "4,570.00 "
            fixlength       =   0
            textfont        =   "frmACCS208_1.frx":0840
            textfont        =   "frmACCS208_1.frx":086C
         End
         Begin EMS.SmartTextBox txtRent_Total 
            Height          =   315
            Left            =   2635
            TabIndex        =   23
            Top             =   2880
            Width           =   1200
            _extentx        =   2117
            _extenty        =   556
            alignment       =   1
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0
            maxlength       =   0
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   "298,713.00 "
            fixlength       =   0
            forecolor       =   12582912
            textfont        =   "frmACCS208_1.frx":0898
            textfont        =   "frmACCS208_1.frx":08C4
         End
         Begin EMS.SmartTextBox txtRent_Tax 
            Height          =   315
            Left            =   2635
            TabIndex        =   24
            Top             =   2520
            Width           =   1200
            _extentx        =   2117
            _extenty        =   556
            alignment       =   1
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   "-  "
            fixlength       =   0
            textfont        =   "frmACCS208_1.frx":08F0
            textfont        =   "frmACCS208_1.frx":091C
         End
         Begin EMS.SmartTextBox txtRent_VAT 
            Height          =   315
            Left            =   2635
            TabIndex        =   25
            Top             =   2160
            Width           =   1200
            _extentx        =   2117
            _extenty        =   556
            alignment       =   1
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   "298,713.00 "
            fixlength       =   0
            textfont        =   "frmACCS208_1.frx":0948
            textfont        =   "frmACCS208_1.frx":0974
         End
         Begin EMS.SmartTextBox txtRent_S 
            Height          =   315
            Left            =   2635
            TabIndex        =   26
            Top             =   1800
            Width           =   1200
            _extentx        =   2117
            _extenty        =   556
            alignment       =   1
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   "1,225.00 "
            fixlength       =   0
            textfont        =   "frmACCS208_1.frx":09A0
            textfont        =   "frmACCS208_1.frx":09CC
         End
         Begin EMS.SmartTextBox txtRent_O 
            Height          =   315
            Left            =   2635
            TabIndex        =   27
            Top             =   1440
            Width           =   1200
            _extentx        =   2117
            _extenty        =   556
            alignment       =   1
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   "-  "
            fixlength       =   0
            textfont        =   "frmACCS208_1.frx":09F8
            textfont        =   "frmACCS208_1.frx":0A24
         End
         Begin EMS.SmartTextBox txtRent_C 
            Height          =   315
            Left            =   2635
            TabIndex        =   28
            Top             =   1080
            Width           =   1200
            _extentx        =   2117
            _extenty        =   556
            alignment       =   1
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   "-  "
            fixlength       =   0
            textfont        =   "frmACCS208_1.frx":0A50
            textfont        =   "frmACCS208_1.frx":0A7C
         End
         Begin EMS.SmartTextBox txtRent_V 
            Height          =   315
            Left            =   2635
            TabIndex        =   29
            Top             =   720
            Width           =   1200
            _extentx        =   2117
            _extenty        =   556
            alignment       =   1
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   "4,570.00 "
            fixlength       =   0
            textfont        =   "frmACCS208_1.frx":0AA8
            textfont        =   "frmACCS208_1.frx":0AD4
         End
         Begin EMS.SmartTextBox txtAmount_W 
            Height          =   315
            Left            =   6380
            TabIndex        =   30
            Top             =   360
            Width           =   1200
            _extentx        =   2117
            _extenty        =   556
            alignment       =   1
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0
            maxlength       =   0
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   "-  "
            fixlength       =   0
            textfont        =   "frmACCS208_1.frx":0B00
            textfont        =   "frmACCS208_1.frx":0B2C
         End
         Begin EMS.SmartTextBox txtPayment_W 
            Height          =   315
            Left            =   5130
            TabIndex        =   31
            Top             =   360
            Width           =   1200
            _extentx        =   2117
            _extenty        =   556
            alignment       =   1
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   16777215
            scrollbars      =   0
            tabonenter      =   0
            text            =   "292,918.00 "
            fixlength       =   0
            textfont        =   "frmACCS208_1.frx":0B58
            textfont        =   "frmACCS208_1.frx":0B84
         End
         Begin EMS.SmartTextBox SmartTextBox16 
            Height          =   315
            Left            =   3890
            TabIndex        =   32
            Top             =   360
            Width           =   1200
            _extentx        =   2117
            _extenty        =   556
            alignment       =   1
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   "292,918.00 "
            fixlength       =   0
            textfont        =   "frmACCS208_1.frx":0BB0
            textfont        =   "frmACCS208_1.frx":0BDC
         End
         Begin EMS.SmartTextBox txtRent_W 
            Height          =   315
            Left            =   2635
            TabIndex        =   33
            Top             =   360
            Width           =   1200
            _extentx        =   2117
            _extenty        =   556
            alignment       =   1
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   "292,918.00 "
            fixlength       =   0
            textfont        =   "frmACCS208_1.frx":0C08
            textfont        =   "frmACCS208_1.frx":0C34
         End
         Begin EMS.SmartTextBox txtPeriod_S 
            Height          =   315
            Left            =   1980
            TabIndex        =   34
            Top             =   1800
            Width           =   600
            _extentx        =   1058
            _extenty        =   556
            alignment       =   2
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   "2"
            fixlength       =   0
            textfont        =   "frmACCS208_1.frx":0C60
            textfont        =   "frmACCS208_1.frx":0C8C
         End
         Begin EMS.SmartTextBox txtPeriod_O 
            Height          =   315
            Left            =   1980
            TabIndex        =   35
            Top             =   1440
            Width           =   600
            _extentx        =   1058
            _extenty        =   556
            alignment       =   2
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   "-"
            fixlength       =   0
            textfont        =   "frmACCS208_1.frx":0CB8
            textfont        =   "frmACCS208_1.frx":0CE4
         End
         Begin EMS.SmartTextBox txtPeriod_C 
            Height          =   315
            Left            =   1980
            TabIndex        =   36
            Top             =   1080
            Width           =   600
            _extentx        =   1058
            _extenty        =   556
            alignment       =   2
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   "-"
            fixlength       =   0
            textfont        =   "frmACCS208_1.frx":0D10
            textfont        =   "frmACCS208_1.frx":0D3C
         End
         Begin EMS.SmartTextBox txtPeriod_V 
            Height          =   315
            Left            =   1980
            TabIndex        =   37
            Top             =   720
            Width           =   600
            _extentx        =   1058
            _extenty        =   556
            alignment       =   2
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   "1"
            fixlength       =   0
            textfont        =   "frmACCS208_1.frx":0D68
            textfont        =   "frmACCS208_1.frx":0D94
         End
         Begin EMS.SmartTextBox txtPeriod_W 
            Height          =   315
            Left            =   1980
            TabIndex        =   38
            Top             =   360
            Width           =   600
            _extentx        =   1058
            _extenty        =   556
            alignment       =   2
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   "5"
            fixlength       =   0
            textfont        =   "frmACCS208_1.frx":0DC0
            textfont        =   "frmACCS208_1.frx":0DEC
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "งานตามหน้าที่ปกติ (W) "
            Height          =   195
            Left            =   275
            TabIndex        =   51
            Top             =   405
            Width           =   1590
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "งวดที่"
            Height          =   195
            Left            =   2080
            TabIndex        =   50
            Top             =   135
            Width           =   375
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "งานอื่นๆ ของกรมฯ (V)"
            Height          =   195
            Left            =   335
            TabIndex        =   49
            Top             =   765
            Width           =   1530
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "งานฉุกเฉิน/สาธารณะ (C)"
            Height          =   195
            Left            =   110
            TabIndex        =   48
            Top             =   1125
            Width           =   1755
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "งานนอกกรมฯ (O)"
            Height          =   195
            Left            =   635
            TabIndex        =   47
            Top             =   1485
            Width           =   1230
         End
         Begin VB.Label Label8 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "รองานทุกกรณี (S)"
            Height          =   195
            Left            =   635
            TabIndex        =   46
            Top             =   1845
            Width           =   1230
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "รวมจำนวนเงินไม่รวม VAT"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Left            =   480
            TabIndex        =   45
            Top             =   2205
            Width           =   2100
         End
         Begin VB.Label Label10 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "ภาษีมูลค่าเพิ่ม"
            Height          =   195
            Left            =   1595
            TabIndex        =   44
            Top             =   2565
            Width           =   975
         End
         Begin VB.Label Label11 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "รวมทั้งสิ้น"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1790
            TabIndex        =   43
            Top             =   2925
            Width           =   780
         End
         Begin VB.Label Label12 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "ค่าเช่าตามใบแจ้งหนี้"
            Height          =   195
            Left            =   2520
            TabIndex        =   42
            Top             =   135
            Width           =   1425
         End
         Begin VB.Label Label13 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "ค้างชำระ"
            Height          =   195
            Left            =   4180
            TabIndex        =   41
            Top             =   135
            Width           =   600
         End
         Begin VB.Label Label14 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "จำนวนเงินที่ชำระ"
            Height          =   195
            Left            =   5130
            TabIndex        =   40
            Top             =   135
            Width           =   1215
         End
         Begin VB.Label Label15 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "คงเหลือ"
            Height          =   195
            Left            =   6640
            TabIndex        =   39
            Top             =   135
            Width           =   540
         End
      End
      Begin EMS.SmartTextBox txtPeriodDate 
         Height          =   315
         Left            =   2835
         TabIndex        =   57
         Top             =   495
         Width           =   1275
         _extentx        =   2249
         _extenty        =   556
         alignment       =   2
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         enabled         =   0
         maxlength       =   0
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   "05/07/2553"
         fixlength       =   0
         textfont        =   "frmACCS208_1.frx":0E18
         textfont        =   "frmACCS208_1.frx":0E44
      End
      Begin EMS.SmartTextBox txtYear 
         Height          =   315
         Left            =   4395
         TabIndex        =   60
         Top             =   120
         Width           =   585
         _extentx        =   1032
         _extenty        =   556
         alignment       =   2
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         enabled         =   0
         maxlength       =   0
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   "2553"
         fixlength       =   0
         textfont        =   "frmACCS208_1.frx":0E70
         textfont        =   "frmACCS208_1.frx":0E9C
      End
      Begin EMS.SmartTextBox txtReceipt 
         Height          =   315
         Left            =   1150
         TabIndex        =   61
         Top             =   4095
         Width           =   10080
         _extentx        =   17780
         _extenty        =   556
         alignment       =   0
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         maxlength       =   0
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   " ศูนย์สร้างและบูรณะสะพานที่ 3 (ปทุมธานี)"
         fixlength       =   0
         textfont        =   "frmACCS208_1.frx":0EC8
         textfont        =   "frmACCS208_1.frx":0EF4
      End
      Begin EMS.SmartTextBox txtName 
         Height          =   315
         Left            =   6990
         TabIndex        =   62
         Top             =   150
         Width           =   4070
         _extentx        =   7170
         _extenty        =   556
         alignment       =   0
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         enabled         =   0
         maxlength       =   0
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   " ศูนย์สร้างและบูรณะสะพานที่ 3 (ปทุมธานี)"
         fixlength       =   0
         textfont        =   "frmACCS208_1.frx":0F20
         textfont        =   "frmACCS208_1.frx":0F4C
      End
      Begin EMS.SmartTextBox txtCode 
         Height          =   315
         Left            =   5850
         TabIndex        =   63
         Top             =   150
         Width           =   705
         _extentx        =   1244
         _extenty        =   556
         alignment       =   2
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         maxlength       =   0
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   "755-00"
         fixlength       =   0
         textfont        =   "frmACCS208_1.frx":0F78
         textfont        =   "frmACCS208_1.frx":0FA4
      End
      Begin VB.Label lblReceipt 
         AutoSize        =   -1  'True
         BackColor       =   &H80000018&
         Caption         =   "ได้รับเงินจาก"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   0
         Left            =   100
         TabIndex        =   68
         Top             =   4155
         Width           =   930
      End
      Begin VB.Label lblMonth 
         AutoSize        =   -1  'True
         BackColor       =   &H80000018&
         Caption         =   "ค่าเช่าเครื่องจักรกล  ประจำเดือน / ปี"
         Height          =   195
         Left            =   180
         TabIndex        =   67
         Top             =   180
         Width           =   2535
      End
      Begin VB.Label lblYear 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "/"
         Height          =   195
         Left            =   4200
         TabIndex        =   66
         Top             =   180
         Width           =   75
      End
      Begin VB.Label lblUser 
         AutoSize        =   -1  'True
         BackColor       =   &H80000018&
         Caption         =   "ผู้เช่า"
         Height          =   195
         Left            =   5380
         TabIndex        =   65
         Top             =   180
         Width           =   360
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackColor       =   &H80000018&
         Caption         =   "ประจำงวดวันที่"
         Height          =   195
         Left            =   1710
         TabIndex        =   64
         Top             =   540
         Width           =   1020
      End
   End
End
Attribute VB_Name = "frmACCS208_1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Const MODULE_NAME As String = "frmACCS208_1"
Private mLock As clsLockUI

Private Sub Form_Load()
    Set mLock = New clsLockUI
    Call mLock.Init(Me)
    cmdDate.Picture = LoadResPicture("CALENDAR", 0)
    
    cboBank.AddItem ("กรุงไทย")
    cboBank.AddItem ("กสิกรไทย")
    cboBank.AddItem ("ไทยพาณิชย์")
    cboBank.AddItem ("กรุงเทพ")
    cboBank.ListIndex = 0
    
    cboChequeType.AddItem ("เช็คที่สั่งจ่ายกรมฯ")
    cboChequeType.AddItem ("เช็คที่ไม่ได้สั่งจ่ายกรมฯ")
    cboChequeType.AddItem ("เช็คเงินโอน")
    cboChequeType.ListIndex = 0
    
    cboMonth.AddItem ("มกราคม")
    cboMonth.AddItem ("กุมภาพันธ์")
    cboMonth.AddItem ("มีนาคม")
    cboMonth.AddItem ("เมษายน")
    cboMonth.AddItem ("พฤษภาคม")
    cboMonth.AddItem ("มิถุนายน")
    cboMonth.AddItem ("กรกฏาคม")
    cboMonth.AddItem ("สิงหาคม")
    cboMonth.AddItem ("กันยายน")
    cboMonth.AddItem ("ตุลาคม")
    cboMonth.AddItem ("พฤศจิกายน")
    cboMonth.AddItem ("ธันวาคม")
    
    cboMonth.Enabled = False
    cboMonth.ListIndex = 5
    txtYear.Enabled = False
    txtCode.Enabled = False
          
    txtPeriod_W.Text = "5"
    txtPeriod_V.Text = "1"
    txtPeriod_S.Text = "2"
    txtRent_W.Text = "292,918.00 "
    txtRent_V.Text = "4,570.00 "
    txtRent_C.Text = "-  "
    txtRent_O.Text = "-  "
    txtRent_S.Text = "1,225.00 "
    txtRent_VAT.Text = "298,713.00 "
    txtRent_Tax.Text = "-  "
    txtRent_Total.Text = "298,713.00 "
    SmartTextBox16.Text = "292,918.00 "
    SmartTextBox26.Text = "4,570.00 "
    SmartTextBox27.Text = "-  "
    SmartTextBox28.Text = "-  "
    SmartTextBox29.Text = "1,225.00 "
    SmartTextBox30.Text = "298,713.00 "
    SmartTextBox31.Text = "-  "
    SmartTextBox32.Text = "298,713.00 "
    txtPayment_W.Text = "298,713.00 "
    txtPayment_V.Text = "-  "
    txtPayment_C.Text = "-  "
    txtPayment_O.Text = "- "
    txtPayment_S.Text = "-  "
    txtPayment_VAT.Text = "292,918.00 "
    txtPayment_Tax.Text = "-  "
    txtPayment_Total.Text = "292,918.00 "
    txtAmount_W.Text = "-  "
    txtAmount_V.Text = "4,570.00 "
    txtAmount_C.Text = "-  "
    txtAmount_O.Text = "-  "
    txtAmount_S.Text = "1,225.00 "
    txtAmount_VAT.Text = "5,795.00 "
    txtAmount_Tax.Text = "-  "
    txtAmount_Total.Text = "5,795.00"
    
    mskDate.Text = "08/07/2553"
    
End Sub

Private Sub cmdDate_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDate)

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

