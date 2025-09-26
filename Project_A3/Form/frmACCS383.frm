VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS383 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   11520
   ClientLeft      =   -225
   ClientTop       =   1590
   ClientWidth     =   11880
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   11520
   ScaleWidth      =   11880
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์เช็ค"
      Height          =   375
      Left            =   4170
      TabIndex        =   100
      Top             =   6740
      Width           =   1335
   End
   Begin VB.Frame fraCheqeSampler 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ตัวอย่างเช็ค"
      Height          =   5115
      Left            =   0
      TabIndex        =   97
      Top             =   7200
      Visible         =   0   'False
      Width           =   11745
      Begin VB.CommandButton cmdClosePicture 
         Caption         =   "ปิด"
         Height          =   375
         Left            =   10320
         TabIndex        =   99
         Top             =   4590
         Width           =   1335
      End
      Begin VB.PictureBox picCheque 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   4215
         Left            =   90
         ScaleHeight     =   281
         ScaleMode       =   3  'Pixel
         ScaleWidth      =   771
         TabIndex        =   98
         Top             =   270
         Width           =   11565
      End
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2790
      TabIndex        =   30
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   30
      TabIndex        =   28
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9000
      TabIndex        =   31
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   32
      Top             =   6740
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6795
      Left            =   0
      TabIndex        =   0
      Top             =   -90
      Width           =   11715
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         Height          =   675
         Left            =   90
         TabIndex        =   46
         Top             =   180
         Width           =   11535
         Begin MSMask.MaskEdBox mskOrg 
            Height          =   315
            Left            =   1500
            TabIndex        =   1
            Top             =   210
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin VB.CommandButton cmdOrg 
            Caption         =   "..."
            Enabled         =   0   'False
            Height          =   315
            Left            =   2190
            TabIndex        =   2
            Top             =   210
            Width           =   375
         End
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Left            =   2580
            TabIndex        =   3
            TabStop         =   0   'False
            Top             =   210
            Width           =   7245
            _extentx        =   12779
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
            textfont        =   "frmACCS383.frx":0000
         End
         Begin VB.Label lblOrg 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "หน่วยงาน"
            ForeColor       =   &H000000FF&
            Height          =   195
            Left            =   720
            TabIndex        =   47
            Top             =   210
            Width           =   690
         End
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H00FFFFFF&
         Height          =   3345
         Left            =   90
         TabIndex        =   42
         Top             =   2790
         Width           =   11535
         Begin VB.Frame fraCheque 
            BackColor       =   &H00FFFFFF&
            Caption         =   "เช็ค"
            Height          =   2055
            Left            =   4290
            TabIndex        =   57
            Top             =   1200
            Width           =   7155
            Begin EMS.SmartTextBox txtChequeDateX 
               Height          =   315
               Left            =   2400
               TabIndex        =   17
               Top             =   210
               Width           =   615
               _extentx        =   1085
               _extenty        =   556
               alignment       =   1
               borderstyle     =   0
               bordercolor     =   0
               disableforecolor=   0
               maxlength       =   0
               scrollbars      =   0
               tabonenter      =   0   'False
               text            =   ""
               id              =   ""
               fixlength       =   0
               textfont        =   "frmACCS383.frx":002C
            End
            Begin EMS.SmartTextBox txtChequeDateY 
               Height          =   315
               Left            =   3840
               TabIndex        =   18
               Top             =   210
               Width           =   615
               _extentx        =   1085
               _extenty        =   556
               alignment       =   1
               borderstyle     =   0
               bordercolor     =   0
               disableforecolor=   0
               maxlength       =   0
               scrollbars      =   0
               tabonenter      =   0   'False
               text            =   ""
               id              =   ""
               fixlength       =   0
               textfont        =   "frmACCS383.frx":0058
            End
            Begin EMS.SmartTextBox txtDateWidth 
               Height          =   315
               Left            =   6120
               TabIndex        =   19
               Top             =   210
               Width           =   615
               _extentx        =   1085
               _extenty        =   556
               alignment       =   1
               borderstyle     =   0
               bordercolor     =   0
               disableforecolor=   0
               maxlength       =   0
               scrollbars      =   0
               tabonenter      =   0   'False
               text            =   ""
               id              =   ""
               fixlength       =   0
               textfont        =   "frmACCS383.frx":0084
            End
            Begin EMS.SmartTextBox txtPayX 
               Height          =   315
               Left            =   2400
               TabIndex        =   20
               Top             =   570
               Width           =   615
               _extentx        =   1085
               _extenty        =   556
               alignment       =   1
               borderstyle     =   0
               bordercolor     =   0
               disableforecolor=   0
               maxlength       =   0
               scrollbars      =   0
               tabonenter      =   0   'False
               text            =   ""
               id              =   ""
               fixlength       =   0
               textfont        =   "frmACCS383.frx":00B0
            End
            Begin EMS.SmartTextBox txtPayY 
               Height          =   315
               Left            =   3840
               TabIndex        =   21
               Top             =   570
               Width           =   615
               _extentx        =   1085
               _extenty        =   556
               alignment       =   1
               borderstyle     =   0
               bordercolor     =   0
               disableforecolor=   0
               maxlength       =   0
               scrollbars      =   0
               tabonenter      =   0   'False
               text            =   ""
               id              =   ""
               fixlength       =   0
               textfont        =   "frmACCS383.frx":00DC
            End
            Begin EMS.SmartTextBox txtHolderX 
               Height          =   315
               Left            =   2400
               TabIndex        =   22
               Top             =   930
               Width           =   615
               _extentx        =   1085
               _extenty        =   556
               alignment       =   1
               borderstyle     =   0
               bordercolor     =   0
               disableforecolor=   0
               maxlength       =   0
               scrollbars      =   0
               tabonenter      =   0   'False
               text            =   ""
               id              =   ""
               fixlength       =   0
               textfont        =   "frmACCS383.frx":0108
            End
            Begin EMS.SmartTextBox txtHolderY 
               Height          =   315
               Left            =   3840
               TabIndex        =   23
               Top             =   930
               Width           =   615
               _extentx        =   1085
               _extenty        =   556
               alignment       =   1
               borderstyle     =   0
               bordercolor     =   0
               disableforecolor=   0
               maxlength       =   0
               scrollbars      =   0
               tabonenter      =   0   'False
               text            =   ""
               id              =   ""
               fixlength       =   0
               textfont        =   "frmACCS383.frx":0134
            End
            Begin EMS.SmartTextBox txtAmtThX 
               Height          =   315
               Left            =   2400
               TabIndex        =   24
               Top             =   1290
               Width           =   615
               _extentx        =   1085
               _extenty        =   556
               alignment       =   1
               borderstyle     =   0
               bordercolor     =   0
               disableforecolor=   0
               maxlength       =   0
               scrollbars      =   0
               tabonenter      =   0   'False
               text            =   ""
               id              =   ""
               fixlength       =   0
               textfont        =   "frmACCS383.frx":0160
            End
            Begin EMS.SmartTextBox txtAmtThY 
               Height          =   315
               Left            =   3840
               TabIndex        =   25
               Top             =   1290
               Width           =   615
               _extentx        =   1085
               _extenty        =   556
               alignment       =   1
               borderstyle     =   0
               bordercolor     =   0
               disableforecolor=   0
               maxlength       =   0
               scrollbars      =   0
               tabonenter      =   0   'False
               text            =   ""
               id              =   ""
               fixlength       =   0
               textfont        =   "frmACCS383.frx":018C
            End
            Begin EMS.SmartTextBox txtAmtX 
               Height          =   315
               Left            =   2400
               TabIndex        =   26
               Top             =   1650
               Width           =   615
               _extentx        =   1085
               _extenty        =   556
               alignment       =   1
               borderstyle     =   0
               bordercolor     =   0
               disableforecolor=   0
               maxlength       =   0
               scrollbars      =   0
               tabonenter      =   0   'False
               text            =   ""
               id              =   ""
               fixlength       =   0
               textfont        =   "frmACCS383.frx":01B8
            End
            Begin EMS.SmartTextBox txtAmtY 
               Height          =   315
               Left            =   3840
               TabIndex        =   27
               Top             =   1650
               Width           =   615
               _extentx        =   1085
               _extenty        =   556
               alignment       =   1
               borderstyle     =   0
               bordercolor     =   0
               disableforecolor=   0
               maxlength       =   0
               scrollbars      =   0
               tabonenter      =   0   'False
               text            =   ""
               id              =   ""
               fixlength       =   0
               textfont        =   "frmACCS383.frx":01E4
            End
            Begin VB.Label lblCM 
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               Caption         =   "cm."
               ForeColor       =   &H00000000&
               Height          =   195
               Index           =   18
               Left            =   3030
               TabIndex        =   96
               Top             =   1650
               Width           =   255
            End
            Begin VB.Label lblCM 
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               Caption         =   "cm."
               ForeColor       =   &H00000000&
               Height          =   195
               Index           =   17
               Left            =   4470
               TabIndex        =   95
               Top             =   1650
               Width           =   255
            End
            Begin VB.Label lblCM 
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               Caption         =   "cm."
               ForeColor       =   &H00000000&
               Height          =   195
               Index           =   16
               Left            =   3030
               TabIndex        =   94
               Top             =   1290
               Width           =   255
            End
            Begin VB.Label lblCM 
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               Caption         =   "cm."
               ForeColor       =   &H00000000&
               Height          =   195
               Index           =   15
               Left            =   4470
               TabIndex        =   93
               Top             =   1290
               Width           =   255
            End
            Begin VB.Label lblCM 
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               Caption         =   "cm."
               ForeColor       =   &H00000000&
               Height          =   195
               Index           =   14
               Left            =   3030
               TabIndex        =   92
               Top             =   930
               Width           =   255
            End
            Begin VB.Label lblCM 
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               Caption         =   "cm."
               ForeColor       =   &H00000000&
               Height          =   195
               Index           =   13
               Left            =   4470
               TabIndex        =   91
               Top             =   930
               Width           =   255
            End
            Begin VB.Label lblCM 
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               Caption         =   "cm."
               ForeColor       =   &H00000000&
               Height          =   195
               Index           =   12
               Left            =   3030
               TabIndex        =   90
               Top             =   570
               Width           =   255
            End
            Begin VB.Label lblCM 
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               Caption         =   "cm."
               ForeColor       =   &H00000000&
               Height          =   195
               Index           =   11
               Left            =   4470
               TabIndex        =   89
               Top             =   570
               Width           =   255
            End
            Begin VB.Label lblCM 
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               Caption         =   "cm."
               ForeColor       =   &H00000000&
               Height          =   195
               Index           =   10
               Left            =   3030
               TabIndex        =   88
               Top             =   210
               Width           =   255
            End
            Begin VB.Label lblCM 
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               Caption         =   "cm."
               ForeColor       =   &H00000000&
               Height          =   195
               Index           =   9
               Left            =   4470
               TabIndex        =   87
               Top             =   210
               Width           =   255
            End
            Begin VB.Label lblCM 
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               Caption         =   "cm."
               ForeColor       =   &H00000000&
               Height          =   195
               Index           =   8
               Left            =   6780
               TabIndex        =   86
               Top             =   210
               Width           =   315
            End
            Begin VB.Label lblChequeDateY 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               Caption         =   "แกน Y"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   3330
               TabIndex        =   85
               Top             =   210
               Width           =   495
            End
            Begin VB.Label lblPayY 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               Caption         =   "แกน Y"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   3330
               TabIndex        =   84
               Top             =   570
               Width           =   495
            End
            Begin VB.Label lblHolderY 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               Caption         =   "แกน Y"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   3330
               TabIndex        =   83
               Top             =   930
               Width           =   495
            End
            Begin VB.Label lblAmtThY 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               Caption         =   "แกน Y"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   3330
               TabIndex        =   82
               Top             =   1290
               Width           =   495
            End
            Begin VB.Label lblAmtY 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               Caption         =   "แกน Y"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   3330
               TabIndex        =   81
               Top             =   1650
               Width           =   495
            End
            Begin VB.Label lblChequeDateX 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               Caption         =   "แกน X"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   1890
               TabIndex        =   80
               Top             =   210
               Width           =   495
            End
            Begin VB.Label lblPayX 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               Caption         =   "แกน X"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   1890
               TabIndex        =   79
               Top             =   570
               Width           =   495
            End
            Begin VB.Label lblHolderX 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               Caption         =   "แกน X"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   1890
               TabIndex        =   78
               Top             =   930
               Width           =   495
            End
            Begin VB.Label lblAmtThX 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               Caption         =   "แกน X"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   1890
               TabIndex        =   77
               Top             =   1290
               Width           =   495
            End
            Begin VB.Label lblAmtX 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               Caption         =   "แกน X"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   1890
               TabIndex        =   76
               Top             =   1650
               Width           =   495
            End
            Begin VB.Label lblDateWidth 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               Caption         =   "(5) Block วันที่กว้าง"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   4755
               TabIndex        =   71
               Top             =   210
               Width           =   1335
            End
            Begin VB.Label lblAmt 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               Caption         =   "(9) จำนวนเงิน"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   855
               TabIndex        =   70
               Top             =   1650
               Width           =   990
            End
            Begin VB.Label lblAmtTh 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               Caption         =   "(8) จำนวนเงิน (ตัวอักษร)"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   120
               TabIndex        =   69
               Top             =   1290
               Width           =   1725
            End
            Begin VB.Label lblHolder 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               Caption         =   "(7) หรือผู้ถือ"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   1035
               TabIndex        =   68
               Top             =   930
               Width           =   810
            End
            Begin VB.Label lblPay 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               Caption         =   "(6) จ่าย"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   1350
               TabIndex        =   67
               Top             =   570
               Width           =   495
            End
            Begin VB.Label lblChequeDate 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               Caption         =   "(4) วันที่"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   1305
               TabIndex        =   66
               Top             =   210
               Width           =   540
            End
         End
         Begin VB.Frame fraStub 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ต้นขั้วเช็ค"
            Height          =   2055
            Left            =   90
            TabIndex        =   56
            Top             =   1200
            Width           =   4155
            Begin EMS.SmartTextBox txtStubDateX 
               Height          =   315
               Left            =   1680
               TabIndex        =   12
               Top             =   210
               Width           =   615
               _extentx        =   1085
               _extenty        =   556
               alignment       =   1
               borderstyle     =   0
               bordercolor     =   0
               disableforecolor=   0
               maxlength       =   0
               scrollbars      =   0
               tabonenter      =   0   'False
               text            =   ""
               id              =   ""
               fixlength       =   0
               textfont        =   "frmACCS383.frx":0210
            End
            Begin EMS.SmartTextBox txtStubDateY 
               Height          =   315
               Left            =   3180
               TabIndex        =   13
               Top             =   210
               Width           =   615
               _extentx        =   1085
               _extenty        =   556
               alignment       =   1
               borderstyle     =   0
               bordercolor     =   0
               disableforecolor=   0
               maxlength       =   0
               scrollbars      =   0
               tabonenter      =   0   'False
               text            =   ""
               id              =   ""
               fixlength       =   0
               textfont        =   "frmACCS383.frx":023C
            End
            Begin EMS.SmartTextBox txtBalanceX 
               Height          =   315
               Left            =   1680
               TabIndex        =   14
               Top             =   570
               Width           =   615
               _extentx        =   1085
               _extenty        =   556
               alignment       =   1
               borderstyle     =   0
               bordercolor     =   0
               disableforecolor=   0
               maxlength       =   0
               scrollbars      =   0
               tabonenter      =   0   'False
               text            =   ""
               id              =   ""
               fixlength       =   0
               textfont        =   "frmACCS383.frx":0268
            End
            Begin EMS.SmartTextBox txtBalanceY 
               Height          =   315
               Left            =   3180
               TabIndex        =   15
               Top             =   570
               Width           =   615
               _extentx        =   1085
               _extenty        =   556
               alignment       =   1
               borderstyle     =   0
               bordercolor     =   0
               disableforecolor=   0
               maxlength       =   0
               scrollbars      =   0
               tabonenter      =   0   'False
               text            =   ""
               id              =   ""
               fixlength       =   0
               textfont        =   "frmACCS383.frx":0294
            End
            Begin EMS.SmartTextBox txtLineHeight 
               Height          =   315
               Left            =   1680
               TabIndex        =   16
               Top             =   930
               Width           =   615
               _extentx        =   1085
               _extenty        =   556
               alignment       =   1
               borderstyle     =   0
               bordercolor     =   0
               disableforecolor=   0
               maxlength       =   0
               scrollbars      =   0
               tabonenter      =   0   'False
               text            =   ""
               id              =   ""
               fixlength       =   0
               textfont        =   "frmACCS383.frx":02C0
            End
            Begin VB.Label lblBalanceY 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               Caption         =   "แกน Y"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   2640
               TabIndex        =   75
               Top             =   570
               Width           =   495
            End
            Begin VB.Label lblStubDateY 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               Caption         =   "แกน Y"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   2640
               TabIndex        =   74
               Top             =   210
               Width           =   495
            End
            Begin VB.Label lblBalanceX 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               Caption         =   "แกน X"
               ForeColor       =   &H00000000&
               Height          =   315
               Left            =   1110
               TabIndex        =   73
               Top             =   570
               Width           =   495
            End
            Begin VB.Label lblStubDateX 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               Caption         =   "แกน X"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   1110
               TabIndex        =   72
               Top             =   210
               Width           =   495
            End
            Begin VB.Label lblCM 
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               Caption         =   "cm."
               ForeColor       =   &H00000000&
               Height          =   315
               Index           =   7
               Left            =   2310
               TabIndex        =   65
               Top             =   930
               Width           =   255
            End
            Begin VB.Label lblCM 
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               Caption         =   "cm."
               ForeColor       =   &H00000000&
               Height          =   195
               Index           =   6
               Left            =   3810
               TabIndex        =   64
               Top             =   570
               Width           =   255
            End
            Begin VB.Label lblCM 
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               Caption         =   "cm."
               ForeColor       =   &H00000000&
               Height          =   315
               Index           =   5
               Left            =   2310
               TabIndex        =   63
               Top             =   570
               Width           =   255
            End
            Begin VB.Label lblCM 
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               Caption         =   "cm."
               ForeColor       =   &H00000000&
               Height          =   195
               Index           =   4
               Left            =   3810
               TabIndex        =   62
               Top             =   210
               Width           =   255
            End
            Begin VB.Label lblCM 
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               Caption         =   "cm."
               ForeColor       =   &H00000000&
               Height          =   195
               Index           =   3
               Left            =   2310
               TabIndex        =   61
               Top             =   210
               Width           =   255
            End
            Begin VB.Label lblLineHieght 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               Caption         =   "(3) ขนาดช่องบรรทัด"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   225
               TabIndex        =   60
               Top             =   930
               Width           =   1380
            End
            Begin VB.Label lblBalance 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               Caption         =   "(2) ยอดยกมา"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   120
               TabIndex        =   59
               Top             =   570
               Width           =   915
            End
            Begin VB.Label lblStubDate 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               Caption         =   "(1) วันที่"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   510
               TabIndex        =   58
               Top             =   210
               Width           =   525
            End
         End
         Begin VB.CommandButton cmdChequePreview 
            Caption         =   "ตัวอย่างเช็ค"
            Height          =   375
            Left            =   10080
            TabIndex        =   55
            Top             =   780
            Width           =   1335
         End
         Begin VB.CheckBox chkStatus 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ใช้งาน"
            Height          =   255
            Left            =   6390
            TabIndex        =   6
            Top             =   180
            Width           =   765
         End
         Begin VB.OptionButton optFeed 
            BackColor       =   &H00FFFFFF&
            Caption         =   "feed กระดาษจากด้านซ้ายของถาด"
            Height          =   285
            Index           =   1
            Left            =   6390
            TabIndex        =   8
            Top             =   540
            Width           =   2625
         End
         Begin VB.OptionButton optFeed 
            BackColor       =   &H00FFFFFF&
            Caption         =   "feed กระดาษจากตรงกลางถาด"
            Height          =   285
            Index           =   0
            Left            =   2130
            TabIndex        =   7
            Top             =   540
            Width           =   2415
         End
         Begin EMS.SmartTextBox txtChequeHeight 
            Height          =   315
            Left            =   3990
            TabIndex        =   9
            Top             =   840
            Width           =   615
            _extentx        =   1085
            _extenty        =   556
            alignment       =   1
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            maxlength       =   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS383.frx":02EC
         End
         Begin EMS.SmartTextBox txtPrinterModel 
            Height          =   315
            Left            =   2130
            TabIndex        =   5
            Top             =   180
            Width           =   3885
            _extentx        =   6853
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            maxlength       =   3
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS383.frx":0318
         End
         Begin EMS.SmartTextBox txtChequeWidth 
            Height          =   315
            Left            =   2130
            TabIndex        =   10
            Top             =   840
            Width           =   615
            _extentx        =   1085
            _extenty        =   556
            alignment       =   1
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            maxlength       =   100
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS383.frx":0344
         End
         Begin EMS.SmartTextBox txtStubWidth 
            Height          =   315
            Left            =   6660
            TabIndex        =   11
            Top             =   840
            Width           =   615
            _extentx        =   1085
            _extenty        =   556
            alignment       =   1
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            maxlength       =   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS383.frx":0370
         End
         Begin VB.Label lblCM 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "cm."
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   2
            Left            =   7410
            TabIndex        =   54
            Top             =   840
            Width           =   255
         End
         Begin VB.Label lblCM 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "cm."
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   1
            Left            =   4710
            TabIndex        =   53
            Top             =   840
            Width           =   255
         End
         Begin VB.Label lblCM 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "cm."
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   0
            Left            =   2850
            TabIndex        =   52
            Top             =   840
            Width           =   255
         End
         Begin VB.Label lblStubWidth 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ต้นขั้วเช็คกว้าง"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   5520
            TabIndex        =   51
            Top             =   840
            Width           =   1035
         End
         Begin VB.Label lblChequeHeight 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ยาว"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   3585
            TabIndex        =   50
            Top             =   840
            Width           =   270
         End
         Begin VB.Label lblChequeWidth 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "กว้าง"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1680
            TabIndex        =   49
            Top             =   840
            Width           =   345
         End
         Begin VB.Label lblChequeSize 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ขนาดเช็ค"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   750
            TabIndex        =   48
            Top             =   840
            Width           =   675
         End
         Begin VB.Label lblFeed 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ถาดรับกระดาษ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   975
            TabIndex        =   44
            Top             =   540
            Width           =   1050
         End
         Begin VB.Label lblPrinterModel 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ชื่อรุ่นเครื่องพิมพ์"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   840
            TabIndex        =   43
            Top             =   180
            Width           =   1185
         End
      End
      Begin VB.Frame Frame6 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Enabled         =   0   'False
         Height          =   435
         Left            =   120
         TabIndex        =   33
         Top             =   6240
         Width           =   11475
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   660
            TabIndex        =   34
            TabStop         =   0   'False
            Top             =   60
            Width           =   1875
            _extentx        =   3307
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   14737632
            disableforecolor=   0
            enabled         =   0   'False
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS383.frx":039C
         End
         Begin EMS.SmartTextBox txtCreateDate 
            Height          =   315
            Left            =   3480
            TabIndex        =   35
            TabStop         =   0   'False
            Top             =   60
            Width           =   1875
            _extentx        =   3307
            _extenty        =   556
            alignment       =   2
            borderstyle     =   0
            bordercolor     =   14737632
            disableforecolor=   0
            enabled         =   0   'False
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS383.frx":03C8
         End
         Begin EMS.SmartTextBox txtUpdateUser 
            Height          =   315
            Left            =   6420
            TabIndex        =   36
            TabStop         =   0   'False
            Top             =   60
            Width           =   1875
            _extentx        =   3307
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   14737632
            disableforecolor=   0
            enabled         =   0   'False
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS383.frx":03F4
         End
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9600
            TabIndex        =   37
            TabStop         =   0   'False
            Top             =   60
            Width           =   1875
            _extentx        =   3307
            _extenty        =   556
            alignment       =   2
            borderstyle     =   0
            bordercolor     =   14737632
            disableforecolor=   0
            enabled         =   0   'False
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS383.frx":0420
         End
         Begin VB.Label Label49 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   255
            Left            =   120
            TabIndex        =   41
            Top             =   60
            Width           =   555
         End
         Begin VB.Label Label48 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2820
            TabIndex        =   40
            Top             =   60
            Width           =   855
         End
         Begin VB.Label Label25 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8640
            TabIndex        =   39
            Top             =   60
            Width           =   915
         End
         Begin VB.Label Label38 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   255
            Left            =   5700
            TabIndex        =   38
            Top             =   60
            Width           =   735
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   1890
         Left            =   90
         TabIndex        =   4
         Top             =   900
         Width           =   11535
         _ExtentX        =   20346
         _ExtentY        =   3334
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         HeaderStyle     =   3
         MethodHoldFields=   -1  'True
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
         FormatStyle(1)  =   "frmACCS383.frx":044C
         FormatStyle(2)  =   "frmACCS383.frx":05A8
         FormatStyle(3)  =   "frmACCS383.frx":0658
         FormatStyle(4)  =   "frmACCS383.frx":070C
         FormatStyle(5)  =   "frmACCS383.frx":07E4
         FormatStyle(6)  =   "frmACCS383.frx":089C
         FormatStyle(7)  =   "frmACCS383.frx":097C
         ImageCount      =   0
         PrinterProperties=   "frmACCS383.frx":099C
      End
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1410
      TabIndex        =   29
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10380
      TabIndex        =   45
      Top             =   6740
      Width           =   1335
   End
End
Attribute VB_Name = "frmACCS383"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS383"
Private Const SCREEN_ID = "ACCS383"
Private Const TITLE_NAME = "กำหนดค่าสำหรับพิมพ์เช็ค"

Private Const OPT_FEED_CENTER As String = 0
Private Const OPT_FEED_LEFT As String = 1

Private iMode As Enum_ScrMode
Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Private rpt As clsReport
Private mErrCode As Long

Private Enum COL
   C_NO = 0
   C_PRINTER_MODEL
   C_TRAY_FEED_CENTER
   C_CHEQUE_SIZE
   C_STUB_SIZE
   C_STATUS
   C_CHEQUE_W
   C_CHEQUE_H
   C_CHEQUE_STUB_W
   C_STUB_DETAIL_X
   C_STUB_DETAIL_Y
   C_STUB_BALANCE_X
   C_STUB_BALANCE_Y
   C_STUB_LINE_H
   C_CHEQUE_DATE_X
   C_CHEQUE_DATE_Y
   C_CHEQUE_DATE_BOX_W
   C_CHEQUE_PAYEE_X
   C_CHEQUE_PAYEE_Y
   C_CHEQUE_PAYEE_MARK_X
   C_CHEQUE_PAYEE_MARK_Y
   C_CHEQUE_AMT_TH_X
   C_CHEQUE_AMT_TH_Y
   C_CHEQUE_AMT_X
   C_CHEQUE_AMT_Y
   C_ORG_ID
   C_PRINT_SETTING_ID
   C_CREATE_USER
   C_CREATE_DATETIME
   C_UPDATE_USER
   C_UPDATE_DATETIME
   C_COUNT
End Enum

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle

   Call SetModeAndControl(Add, True)
   
   Call ClearData
   
   If txtPrinterModel.Visible And txtPrinterModel.Enabled Then
      txtPrinterModel.SetFocus
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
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

   If mCArray.ItemCount > 0 Then
      Call SetFocusGrid
      Call SetModeAndControl(Ready, False)
   Else
      Call ClearData
      Call SetModeAndControl(Initial, True)
   End If
   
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

Private Sub cmdChequePreview_Click()
On Error GoTo ErrHandle
Dim pBitmap As IPictureDisp
   
   If Not mLock.LockUI Then
      Exit Sub
   End If
   

   fraCheqeSampler.Visible = True
   fraCheqeSampler.Enabled = True
   fraCheqeSampler.Top = grdData.Top
   
   picCheque.Picture = LoadResPicture("CHEQUE_SAMPLE", vbResBitmap)
   
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdChequePreview_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClosePicture_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   fraCheqeSampler.Visible = False
   fraCheqeSampler.Enabled = False
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdClosePicture_Click")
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

   If MsgBox(GetMsg(Delete_Data_Confirm, TITLE_NAME), vbQuestion + vbYesNo + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   If Not DeleteData Then
      GoTo BEFORE_EXIT
   End If
   
   If Not LoadData Then
      Call ClearData
      Call SetModeAndControl(Initial, False)
      GoTo BEFORE_EXIT
   End If
   
   Call SetModeAndControl(Ready, False)
   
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

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle

   Call SetModeAndControl(edit, True)
   
   If txtPrinterModel.Visible And txtPrinterModel.Enabled Then
      txtPrinterModel.SetFocus
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_Click")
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

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set rpt = New clsPrintCheque2
'   Call rpt.AddParam(mChequeID, "CHEQUE_ID")
   
   Call rpt.AddParam("YES", "SLASH")
   Call rpt.AddParam("YES", "HEADER")
   Call rpt.AddParam("YES", "STUB")
   Call rpt.AddParam("YES", "SAMPLE")

   Call rpt.AddParam(mCArray(grdData.row, COL.C_PRINT_SETTING_ID), "PRINT_SETTING_ID")

   Load frmPreview
   Set rpt.VSPrinter = frmPreview.mSVSP
   
   '#############  Preview report  ################
   If Not rpt.Previews(mErrCode) Then
      GoTo BEFORE_EXIT
   End If
   '############# show report  ################
   Call Openform_Child(frmPreview, frmMain.hwnd, True)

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

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim str As String
   
   str = Trim$(txtPrinterModel.Text)

   If Not ValidateData Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SaveData Then
      GoTo BEFORE_EXIT
   End If
   
   If Not LoadData Then
      Call SetModeAndControl(Initial, False)
      GoTo BEFORE_EXIT
   End If
   
   grdData.row = mCArray.FindPattern(COL.C_PRINTER_MODEL, str)
   Call SetModeAndControl(Ready, False)
   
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

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call initGrid
   Call SetProperty
   Call SetTabIndex
   Call InitData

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

Private Sub DoExit()
On Error GoTo ErrHandle
   Unload Me
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim rowCount As Long
   Dim pData(COL.C_COUNT) As String
   Dim i As Long
   Dim cls As clsPipeData

   LoadData = False

   mCArray.Clear
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mskOrg.tag) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "A3_LstPrintChequeSetting", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   rowCount = val(SASDGetValue(gSaSc, rcode, ROW_COUNT))
      
   
   Set cls = New clsPipeData
   If Not cls.Init(gSaSc, ColumnPipe, rowCount, COL.C_COUNT, rcode) Then
      GoTo BEFORE_EXIT
   End If
   
   Call cls.SetValue(COL.C_PRINTER_MODEL, "PRINTER_MODEL")
   Call cls.SetValue(COL.C_TRAY_FEED_CENTER, "TRAY_FEED_CENTER")
   Call cls.SetValue(COL.C_STATUS, "STATUS")
   Call cls.SetValue(COL.C_CHEQUE_W, "CHEQUE_W")
   Call cls.SetValue(COL.C_CHEQUE_H, "CHEQUE_H")
   Call cls.SetValue(COL.C_CHEQUE_STUB_W, "CHEQUE_STUB_W")
   Call cls.SetValue(COL.C_STUB_DETAIL_X, "STUB_DETAIL_X")
   Call cls.SetValue(COL.C_STUB_DETAIL_Y, "STUB_DETAIL_Y")
   Call cls.SetValue(COL.C_STUB_BALANCE_X, "STUB_BALANCE_X")
   Call cls.SetValue(COL.C_STUB_BALANCE_Y, "STUB_BALANCE_Y")
   Call cls.SetValue(COL.C_STUB_LINE_H, "STUB_LINE_H")
   Call cls.SetValue(COL.C_CHEQUE_DATE_X, "CHEQUE_DATE_X")
   Call cls.SetValue(COL.C_CHEQUE_DATE_Y, "CHEQUE_DATE_Y")
   Call cls.SetValue(COL.C_CHEQUE_DATE_BOX_W, "CHEQUE_DATE_BOX_W")
   Call cls.SetValue(COL.C_CHEQUE_PAYEE_X, "CHEQUE_PAYEE_X")
   Call cls.SetValue(COL.C_CHEQUE_PAYEE_Y, "CHEQUE_PAYEE_Y")
   Call cls.SetValue(COL.C_CHEQUE_PAYEE_MARK_X, "CHEQUE_PAYEE_MARK_X")
   Call cls.SetValue(COL.C_CHEQUE_PAYEE_MARK_Y, "CHEQUE_PAYEE_MARK_Y")
   Call cls.SetValue(COL.C_CHEQUE_AMT_TH_X, "CHEQUE_AMT_TH_X")
   Call cls.SetValue(COL.C_CHEQUE_AMT_TH_Y, "CHEQUE_AMT_TH_Y")
   Call cls.SetValue(COL.C_CHEQUE_AMT_X, "CHEQUE_AMT_X")
   Call cls.SetValue(COL.C_CHEQUE_AMT_Y, "CHEQUE_AMT_Y")
   Call cls.SetValue(COL.C_ORG_ID, "ORG_ID")
   Call cls.SetValue(COL.C_PRINT_SETTING_ID, "PRINT_SETTING_ID")
   Call cls.SetValue(COL.C_CREATE_USER, "CREATE_USER")
   Call cls.SetValue(COL.C_CREATE_DATETIME, "CREATE_DATETIME")
   Call cls.SetValue(COL.C_UPDATE_USER, "UPDATE_USER")
   Call cls.SetValue(COL.C_UPDATE_DATETIME, "UPDATE_DATETIME")
     
   For i = 1 To rowCount
      pData(COL.C_NO) = i
      pData(COL.C_PRINTER_MODEL) = cls.GetValue(COL.C_PRINTER_MODEL)
      pData(COL.C_TRAY_FEED_CENTER) = cls.GetValue(COL.C_TRAY_FEED_CENTER)
      pData(COL.C_STATUS) = cls.GetValue(COL.C_STATUS)
      pData(COL.C_CHEQUE_W) = cls.GetValue(COL.C_CHEQUE_W)
      pData(COL.C_CHEQUE_H) = cls.GetValue(COL.C_CHEQUE_H)
      pData(COL.C_CHEQUE_STUB_W) = cls.GetValue(COL.C_CHEQUE_STUB_W)
      pData(COL.C_STUB_DETAIL_X) = cls.GetValue(COL.C_STUB_DETAIL_X)
      pData(COL.C_STUB_DETAIL_Y) = cls.GetValue(COL.C_STUB_DETAIL_Y)
      pData(COL.C_STUB_BALANCE_X) = cls.GetValue(COL.C_STUB_BALANCE_X)
      pData(COL.C_STUB_BALANCE_Y) = cls.GetValue(COL.C_STUB_BALANCE_Y)
      pData(COL.C_STUB_LINE_H) = cls.GetValue(COL.C_STUB_LINE_H)
      pData(COL.C_CHEQUE_DATE_X) = cls.GetValue(COL.C_CHEQUE_DATE_X)
      pData(COL.C_CHEQUE_DATE_Y) = cls.GetValue(COL.C_CHEQUE_DATE_Y)
      pData(COL.C_CHEQUE_DATE_BOX_W) = cls.GetValue(COL.C_CHEQUE_DATE_BOX_W)
      pData(COL.C_CHEQUE_PAYEE_X) = cls.GetValue(COL.C_CHEQUE_PAYEE_X)
      pData(COL.C_CHEQUE_PAYEE_Y) = cls.GetValue(COL.C_CHEQUE_PAYEE_Y)
      pData(COL.C_CHEQUE_PAYEE_MARK_X) = cls.GetValue(COL.C_CHEQUE_PAYEE_MARK_X)
      pData(COL.C_CHEQUE_PAYEE_MARK_Y) = cls.GetValue(COL.C_CHEQUE_PAYEE_MARK_Y)
      pData(COL.C_CHEQUE_AMT_TH_X) = cls.GetValue(COL.C_CHEQUE_AMT_TH_X)
      pData(COL.C_CHEQUE_AMT_TH_Y) = cls.GetValue(COL.C_CHEQUE_AMT_TH_Y)
      pData(COL.C_CHEQUE_AMT_X) = cls.GetValue(COL.C_CHEQUE_AMT_X)
      pData(COL.C_CHEQUE_AMT_Y) = cls.GetValue(COL.C_CHEQUE_AMT_Y)
      pData(COL.C_ORG_ID) = cls.GetValue(COL.C_ORG_ID)
      pData(COL.C_PRINT_SETTING_ID) = cls.GetValue(COL.C_PRINT_SETTING_ID)
      pData(COL.C_CREATE_USER) = cls.GetValue(COL.C_CREATE_USER)
      pData(COL.C_CREATE_DATETIME) = ThaiDate(cls.GetValue(COL.C_CREATE_DATETIME))
      pData(COL.C_UPDATE_USER) = cls.GetValue(COL.C_UPDATE_USER)
      pData(COL.C_UPDATE_DATETIME) = ThaiDate(cls.GetValue(COL.C_UPDATE_DATETIME))
      
      pData(COL.C_CHEQUE_SIZE) = Format_Number(pData(COL.C_CHEQUE_W)) & " x " & Format_Number(pData(COL.C_CHEQUE_H)) & " cm."
      pData(COL.C_STUB_SIZE) = Format_Number(pData(COL.C_CHEQUE_STUB_W)) & " cm."
      
      If pData(COL.C_TRAY_FEED_CENTER) = ACTIVE_CODE Then
         pData(COL.C_TRAY_FEED_CENTER) = optFeed(OPT_FEED_CENTER).Caption
      Else
         pData(COL.C_TRAY_FEED_CENTER) = optFeed(OPT_FEED_LEFT).Caption
      End If
      
      If pData(COL.C_STATUS) = ACTIVE_CODE Then
         pData(COL.C_STATUS) = ACTIVE_NAME
      Else
         pData(COL.C_STATUS) = CANCEL_NAME
      End If
      
      mCArray.Add pData
   Next i
      
   LoadData = True

BEFORE_EXIT:
   mCGridEX.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function AddVar(ByRef pSASD As Long) As Boolean
On Error GoTo ErrHandle

   Dim sORG_ID As String
   Dim sPRINTER_MODEL As String
   Dim sTRAY_FEED_CENTER As String
   Dim sCHEQUE_W As String
   Dim sCHEQUE_H As String
   Dim sCHEQUE_STUB_W As String
   Dim sSTUB_DETAIL_X As String
   Dim sSTUB_DETAIL_Y As String
   Dim sSTUB_BALANCE_X As String
   Dim sSTUB_BALANCE_Y As String
   Dim sSTUB_LINE_H As String
   Dim sCHEQUE_DATE_X As String
   Dim sCHEQUE_DATE_Y As String
   Dim sCHEQUE_DATE_BOX_W As String
   Dim sCHEQUE_PAYEE_X As String
   Dim sCHEQUE_PAYEE_Y As String
   Dim sCHEQUE_PAYEE_MARK_X As String
   Dim sCHEQUE_PAYEE_MARK_Y As String
   Dim sCHEQUE_AMT_TH_X As String
   Dim sCHEQUE_AMT_TH_Y As String
   Dim sCHEQUE_AMT_X As String
   Dim sCHEQUE_AMT_Y As String
   Dim sSTATUS As String
   
   AddVar = False
   
   sORG_ID = mskOrg.tag
   sPRINTER_MODEL = Trim$(txtPrinterModel.Text)
   
   If optFeed(OPT_FEED_CENTER).value Then
      sTRAY_FEED_CENTER = ACTIVE_CODE
   Else
      sTRAY_FEED_CENTER = CANCEL_CODE
   End If
   
   sCHEQUE_W = Trim$(txtChequeWidth.Text)
   sCHEQUE_H = Trim$(txtChequeHeight.Text)
   sCHEQUE_STUB_W = Trim$(txtStubWidth.Text)
   sSTUB_DETAIL_X = Trim$(txtStubDateX.Text)
   sSTUB_DETAIL_Y = Trim$(txtStubDateY.Text)
   sSTUB_BALANCE_X = Trim$(txtBalanceX.Text)
   sSTUB_BALANCE_Y = Trim$(txtBalanceY.Text)
   sSTUB_LINE_H = Trim$(txtLineHeight.Text)
   sCHEQUE_DATE_X = Trim$(txtChequeDateX.Text)
   sCHEQUE_DATE_Y = Trim$(txtChequeDateY.Text)
   sCHEQUE_DATE_BOX_W = Trim$(txtDateWidth.Text)
   sCHEQUE_PAYEE_X = Trim$(txtPayX.Text)
   sCHEQUE_PAYEE_Y = Trim$(txtPayY.Text)
   sCHEQUE_PAYEE_MARK_X = Trim$(txtHolderX.Text)
   sCHEQUE_PAYEE_MARK_Y = Trim$(txtHolderY.Text)
   sCHEQUE_AMT_TH_X = Trim$(txtAmtThX.Text)
   sCHEQUE_AMT_TH_Y = Trim$(txtAmtThY.Text)
   sCHEQUE_AMT_X = Trim$(txtAmtX.Text)
   sCHEQUE_AMT_Y = Trim$(txtAmtY.Text)
   
   If chkStatus.value = vbChecked Then
      sSTATUS = ACTIVE_CODE
   Else
      sSTATUS = CANCEL_CODE
   End If
      
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", sORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PRINTER_MODEL", sPRINTER_MODEL) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TRAY_FEED_CENTER", sTRAY_FEED_CENTER) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CHEQUE_W", sCHEQUE_W) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CHEQUE_H", sCHEQUE_H) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CHEQUE_STUB_W", sCHEQUE_STUB_W) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "STUB_DETAIL_X", sSTUB_DETAIL_X) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "STUB_DETAIL_Y", sSTUB_DETAIL_Y) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "STUB_BALANCE_X", sSTUB_BALANCE_X) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "STUB_BALANCE_Y", sSTUB_BALANCE_Y) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "STUB_LINE_H", sSTUB_LINE_H) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CHEQUE_DATE_X", sCHEQUE_DATE_X) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CHEQUE_DATE_Y", sCHEQUE_DATE_Y) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CHEQUE_DATE_BOX_W", sCHEQUE_DATE_BOX_W) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CHEQUE_PAYEE_X", sCHEQUE_PAYEE_X) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CHEQUE_PAYEE_Y", sCHEQUE_PAYEE_Y) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CHEQUE_PAYEE_MARK_X", sCHEQUE_PAYEE_MARK_X) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CHEQUE_PAYEE_MARK_Y", sCHEQUE_PAYEE_MARK_Y) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CHEQUE_AMT_TH_X", sCHEQUE_AMT_TH_X) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CHEQUE_AMT_TH_Y", sCHEQUE_AMT_TH_Y) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CHEQUE_AMT_X", sCHEQUE_AMT_X) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CHEQUE_AMT_Y", sCHEQUE_AMT_Y) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "STATUS", sSTATUS) Then GoTo BEFORE_EXIT
   
   If iMode = edit Then
      If Not SASDAddVar(gSaSc, pSASD, "PRINT_SETTING_ID", mCArray(grdData.row, COL.C_PRINT_SETTING_ID)) Then GoTo BEFORE_EXIT
   End If
   
   AddVar = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVar")
   Err.Raise gErrhandler.LastErrNo, "AddVar", gErrhandler.LastErrMsg
End Function

Private Function SaveData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long

   SaveData = False

   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
   
   If iMode = Add Then
      If Not modUtil.CallService(gSaSc, "A3_InsPrintChequeSetting", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
      If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
   ElseIf iMode = edit Then
      If Not modUtil.CallService(gSaSc, "A3_UpdPrintChequeSetting", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT
      If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT
   End If

   SaveData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "SaveData")
   Err.Raise gErrhandler.LastErrNo, "SaveData", gErrhandler.LastErrMsg
End Function

Private Function DeleteData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long

   DeleteData = False
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "PRINT_SETTING_ID", mCArray(grdData.row, COL.C_PRINT_SETTING_ID)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "A3_DelPrintChequeSetting", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Delete(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   DeleteData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   Err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False
   
   If Not AccValidate_Lengh(txtPrinterModel.Text, lblPrinterModel.Caption, 1, 100, True) Then
      mLock.UnlockUI
      If txtPrinterModel.Visible And txtPrinterModel.Enabled Then
         txtPrinterModel.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Number(txtChequeWidth.Text, lblChequeSize.Caption & " (" & lblChequeHeight.Caption & ") ", True) Then
      mLock.UnlockUI
      If txtChequeWidth.Visible And txtChequeWidth.Enabled Then
         txtChequeWidth.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Number(txtChequeHeight.Text, lblChequeSize.Caption & " (" & lblChequeWidth.Caption & ") ", True) Then
      mLock.UnlockUI
      If txtChequeHeight.Visible And txtChequeHeight.Enabled Then
         txtChequeHeight.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Number(txtStubWidth.Text, lblStubWidth.Caption, True) Then
      mLock.UnlockUI
      If txtStubWidth.Visible And txtStubWidth.Enabled Then
         txtStubWidth.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Number(txtStubDateX.Text, lblStubDate.Caption & fraStub.Caption & " (" & lblStubDateX.Caption & ") ", True) Then
      mLock.UnlockUI
      If txtStubDateX.Visible And txtStubDateX.Enabled Then
         txtStubDateX.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Number(txtStubDateY.Text, lblStubDate.Caption & fraStub.Caption & " (" & lblStubDateY.Caption & ") ", True) Then
      mLock.UnlockUI
      If txtStubDateY.Visible And txtStubDateY.Enabled Then
         txtStubDateY.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Number(txtBalanceX.Text, lblBalance.Caption & " (" & lblBalanceX.Caption & ") ", True) Then
      mLock.UnlockUI
      If txtBalanceX.Visible And txtBalanceX.Enabled Then
         txtBalanceX.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Number(txtBalanceY.Text, lblBalance.Caption & " (" & lblBalanceY.Caption & ") ", True) Then
      mLock.UnlockUI
      If txtBalanceY.Visible And txtBalanceY.Enabled Then
         txtBalanceY.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Number(txtLineHeight.Text, lblLineHieght.Caption, True) Then
      mLock.UnlockUI
      If txtLineHeight.Visible And txtLineHeight.Enabled Then
         txtLineHeight.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Number(txtChequeDateX.Text, lblChequeDate.Caption & fraCheque.Caption & " (" & lblChequeDateX.Caption & ") ", True) Then
      mLock.UnlockUI
      If txtChequeDateX.Visible And txtChequeDateX.Enabled Then
         txtChequeDateX.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Number(txtChequeDateY.Text, lblChequeDate.Caption & fraCheque.Caption & " (" & lblChequeDateY.Caption & ") ", True) Then
      mLock.UnlockUI
      If txtChequeDateY.Visible And txtChequeDateY.Enabled Then
         txtChequeDateY.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Number(txtDateWidth.Text, lblDateWidth.Caption, True) Then
      mLock.UnlockUI
      If txtDateWidth.Visible And txtDateWidth.Enabled Then
         txtDateWidth.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Number(txtPayX.Text, lblPay.Caption & " (" & lblPayX.Caption & ") ", True) Then
      mLock.UnlockUI
      If txtPayX.Visible And txtPayX.Enabled Then
         txtPayX.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Number(txtPayY.Text, lblPay.Caption & " (" & lblPayY.Caption & ") ", True) Then
      mLock.UnlockUI
      If txtPayY.Visible And txtPayY.Enabled Then
         txtPayY.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Number(txtHolderX.Text, lblHolder.Caption & " (" & lblHolderX.Caption & ") ", True) Then
      mLock.UnlockUI
      If txtHolderX.Visible And txtHolderX.Enabled Then
         txtHolderX.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Number(txtHolderY.Text, lblHolder.Caption & " (" & lblHolderY.Caption & ") ", True) Then
      mLock.UnlockUI
      If txtHolderY.Visible And txtHolderY.Enabled Then
         txtHolderY.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Number(txtAmtThX.Text, lblAmtTh.Caption & " (" & lblAmtThX.Caption & ") ", True) Then
      mLock.UnlockUI
      If txtAmtThX.Visible And txtAmtThX.Enabled Then
         txtAmtThX.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Number(txtAmtThY.Text, lblAmtTh.Caption & " (" & lblAmtThY.Caption & ") ", True) Then
      mLock.UnlockUI
      If txtAmtThY.Visible And txtAmtThY.Enabled Then
         txtAmtThY.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Number(txtAmtX.Text, lblAmt.Caption & " (" & lblAmtX.Caption & ") ", True) Then
      mLock.UnlockUI
      If txtAmtX.Visible And txtAmtX.Enabled Then
         txtAmtX.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Number(txtAmtY.Text, lblAmt.Caption & " (" & lblAmtY.Caption & ") ", True) Then
      mLock.UnlockUI
      If txtAmtY.Visible And txtAmtY.Enabled Then
         txtAmtY.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   ValidateData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray
   Call Grid_Init_Default(grdData, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อรุ่นเครื่องพิมพ์", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ถาดรับกระดาษ", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขนาดเช็ค", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขนาดต้นขั้วเช็ค", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 2, jgexAlignCenter)

   m_TotalWidth = 17
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   
   Call mCArray.Init(COL.C_COUNT)
   Call mCGridEX.InitObject(grdData, mCArray, , False)

   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub SetProperty()
On Error GoTo ErrHandle
   
   mskOrg.Enabled = False
   cmdOrg.Enabled = False
   txtOrgName.Enabled = False
   txtOrgName.alignment = vbLeftJustify
   
   txtPrinterModel.Visible = True
   txtPrinterModel.Enabled = True
   txtPrinterModel.alignment = vbLeftJustify
   txtPrinterModel.InputStyle = eNormal
   txtPrinterModel.MaxLength = 100
   txtPrinterModel.MaxValue = 0
   
   txtChequeWidth.Visible = True
   txtChequeWidth.Enabled = True
   txtChequeWidth.alignment = vbRightJustify
   txtChequeWidth.InputStyle = eCurrency
   txtChequeWidth.MaxLength = 0
   txtChequeWidth.MaxValue = 999.99
   
   txtChequeHeight.Visible = True
   txtChequeHeight.Enabled = True
   txtChequeHeight.alignment = vbRightJustify
   txtChequeHeight.InputStyle = eCurrency
   txtChequeHeight.MaxLength = 0
   txtChequeHeight.MaxValue = 999.99
   
   txtStubWidth.Visible = True
   txtStubWidth.Enabled = True
   txtStubWidth.alignment = vbRightJustify
   txtStubWidth.InputStyle = eCurrency
   txtStubWidth.MaxLength = 0
   txtStubWidth.MaxValue = 999.99
   
   txtStubDateX.Visible = True
   txtStubDateX.Enabled = True
   txtStubDateX.alignment = vbRightJustify
   txtStubDateX.InputStyle = eCurrency
   txtStubDateX.MaxLength = 0
   txtStubDateX.MaxValue = 999.99
   
   txtStubDateY.Visible = True
   txtStubDateY.Enabled = True
   txtStubDateY.alignment = vbRightJustify
   txtStubDateY.InputStyle = eCurrency
   txtStubDateY.MaxLength = 0
   txtStubDateY.MaxValue = 999.99
   
   txtBalanceX.Visible = True
   txtBalanceX.Enabled = True
   txtBalanceX.alignment = vbRightJustify
   txtBalanceX.InputStyle = eCurrency
   txtBalanceX.MaxLength = 0
   txtBalanceX.MaxValue = 999.99
   
   txtBalanceY.Visible = True
   txtBalanceY.Enabled = True
   txtBalanceY.alignment = vbRightJustify
   txtBalanceY.InputStyle = eCurrency
   txtBalanceY.MaxLength = 0
   txtBalanceY.MaxValue = 999.99
   
   txtLineHeight.Visible = True
   txtLineHeight.Enabled = True
   txtLineHeight.alignment = vbRightJustify
   txtLineHeight.InputStyle = eCurrency
   txtLineHeight.MaxLength = 0
   txtLineHeight.MaxValue = 999.99
   
   txtChequeDateX.Visible = True
   txtChequeDateX.Enabled = True
   txtChequeDateX.alignment = vbRightJustify
   txtChequeDateX.InputStyle = eCurrency
   txtChequeDateX.MaxLength = 0
   txtChequeDateX.MaxValue = 999.99
   
   txtChequeDateY.Visible = True
   txtChequeDateY.Enabled = True
   txtChequeDateY.alignment = vbRightJustify
   txtChequeDateY.InputStyle = eCurrency
   txtChequeDateY.MaxLength = 0
   txtChequeDateY.MaxValue = 999.99
   
   txtDateWidth.Visible = True
   txtDateWidth.Enabled = True
   txtDateWidth.alignment = vbRightJustify
   txtDateWidth.InputStyle = eCurrency
   txtDateWidth.MaxLength = 0
   txtDateWidth.MaxValue = 999.99
   
   txtPayX.Visible = True
   txtPayX.Enabled = True
   txtPayX.alignment = vbRightJustify
   txtPayX.InputStyle = eCurrency
   txtPayX.MaxLength = 0
   txtPayX.MaxValue = 999.99
   
   txtPayY.Visible = True
   txtPayY.Enabled = True
   txtPayY.alignment = vbRightJustify
   txtPayY.InputStyle = eCurrency
   txtPayY.MaxLength = 0
   txtPayY.MaxValue = 999.99
   
   txtHolderX.Visible = True
   txtHolderX.Enabled = True
   txtHolderX.alignment = vbRightJustify
   txtHolderX.InputStyle = eCurrency
   txtHolderX.MaxLength = 0
   txtHolderX.MaxValue = 999.99
   
   txtHolderY.Visible = True
   txtHolderY.Enabled = True
   txtHolderY.alignment = vbRightJustify
   txtHolderY.InputStyle = eCurrency
   txtHolderY.MaxLength = 0
   txtHolderY.MaxValue = 999.99
   
   txtAmtThX.Visible = True
   txtAmtThX.Enabled = True
   txtAmtThX.alignment = vbRightJustify
   txtAmtThX.InputStyle = eCurrency
   txtAmtThX.MaxLength = 0
   txtAmtThX.MaxValue = 999.99
   
   txtAmtThY.Visible = True
   txtAmtThY.Enabled = True
   txtAmtThY.alignment = vbRightJustify
   txtAmtThY.InputStyle = eCurrency
   txtAmtThY.MaxLength = 0
   txtAmtThY.MaxValue = 999.99
   
   txtAmtX.Visible = True
   txtAmtX.Enabled = True
   txtAmtX.alignment = vbRightJustify
   txtAmtX.InputStyle = eCurrency
   txtAmtX.MaxLength = 0
   txtAmtX.MaxValue = 999.99
   
   txtAmtY.Visible = True
   txtAmtY.Enabled = True
   txtAmtY.alignment = vbRightJustify
   txtAmtY.InputStyle = eCurrency
   txtAmtY.MaxLength = 0
   txtAmtY.MaxValue = 999.99
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetProperty")
   Err.Raise gErrhandler.LastErrNo, "SetProperty", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle

   Dim Index As Integer
   
   Index = 0
   cmdAdd.TabIndex = Index
   Index = Index + 1
   cmdEdit.TabIndex = Index
   Index = Index + 1
   cmdDelete.TabIndex = Index
   Index = Index + 1
   cmdSave.TabIndex = Index
   Index = Index + 1
   cmdCancel.TabIndex = Index
   Index = Index + 1
   cmdExit.TabIndex = Index
   Index = Index + 1
   mskOrg.TabIndex = Index
   Index = Index + 1
   cmdOrg.TabIndex = Index
   Index = Index + 1
   txtOrgName.TabIndex = Index
   Index = Index + 1
   grdData.TabIndex = Index
   Index = Index + 1
   txtPrinterModel.TabIndex = Index
   Index = Index + 1
   chkStatus.TabIndex = Index
   Index = Index + 1
   optFeed(OPT_FEED_CENTER).TabIndex = Index
   Index = Index + 1
   optFeed(OPT_FEED_LEFT).TabIndex = Index
   Index = Index + 1
   txtChequeWidth.TabIndex = Index
   Index = Index + 1
   txtChequeHeight.TabIndex = Index
   Index = Index + 1
   txtStubWidth.TabIndex = Index
   Index = Index + 1
   cmdChequePreview.TabIndex = Index
   Index = Index + 1
   txtStubDateX.TabIndex = Index
   Index = Index + 1
   txtStubDateY.TabIndex = Index
   Index = Index + 1
   txtBalanceX.TabIndex = Index
   Index = Index + 1
   txtBalanceY.TabIndex = Index
   Index = Index + 1
   txtLineHeight.TabIndex = Index
   Index = Index + 1
   txtChequeDateX.TabIndex = Index
   Index = Index + 1
   txtChequeDateY.TabIndex = Index
   Index = Index + 1
   txtDateWidth.TabIndex = Index
   Index = Index + 1
   txtPayX.TabIndex = Index
   Index = Index + 1
   txtPayY.TabIndex = Index
   Index = Index + 1
   txtHolderX.TabIndex = Index
   Index = Index + 1
   txtHolderY.TabIndex = Index
   Index = Index + 1
   txtAmtThX.TabIndex = Index
   Index = Index + 1
   txtAmtThY.TabIndex = Index
   Index = Index + 1
   txtAmtX.TabIndex = Index
   Index = Index + 1
   txtAmtY.TabIndex = Index
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabindex")
   Err.Raise gErrhandler.LastErrNo, "SetTabindex", gErrhandler.LastErrMsg
End Sub

Private Sub InitData()
On Error GoTo ErrHandle

   Me.tag = SCREEN_ID
   
'   cmdAdd.tag = "ADD"
'   cmdEdit.tag = "EDIT"
'   cmdDelete.tag = "DELETE"
   
   Call InitForm_Style(Me, True, True)

   Call DefaultOrg
   
   If Not LoadData Then
      Call SetModeAndControl(Initial, False)
      GoTo BEFORE_EXIT
   End If
   
   Call SetModeAndControl(Ready, False)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitData")
   Err.Raise gErrhandler.LastErrNo, "InitData", gErrhandler.LastErrMsg
End Sub

Private Sub DefaultOrg()
On Error GoTo ErrHandle

   mskOrg.Text = Format_Org(gUser.ORG_FULLCODE)
   mskOrg.tag = gUser.ORG_ID
   txtOrgName.Text = gUser.ORG_NAME
   cmdOrg.Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DefaultOrg")
   Err.Raise gErrhandler.LastErrNo, "DefaultOrg", gErrhandler.LastErrMsg
End Sub

Private Sub ClearData()
On Error GoTo ErrHandle

   Dim obj As control
   
   For Each obj In Me
      If TypeOf obj Is SmartTextBox And obj.name <> txtOrgName.name Then
         obj.Text = ""
      End If
   Next obj
   
   chkStatus.value = vbChecked
   optFeed(OPT_FEED_CENTER).value = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearData")
   Err.Raise gErrhandler.LastErrNo, "ClearData", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle

   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Sub SetFocusGrid()
On Error GoTo ErrHandle

   If Not grdData.row > 0 Then
      GoTo BEFORE_EXIT
   End If
   
   If Not mCArray.ItemCount > 0 Then
      GoTo BEFORE_EXIT
   End If
   
   Dim lngRow As Long
   
   lngRow = grdData.row
   
   txtPrinterModel.Text = mCArray(lngRow, COL.C_PRINTER_MODEL)
   
   If mCArray(lngRow, COL.C_STATUS) = ACTIVE_NAME Then
      chkStatus.value = vbChecked
   Else
      chkStatus.value = vbUnchecked
   End If
   
   If mCArray(lngRow, COL.C_TRAY_FEED_CENTER) = optFeed(OPT_FEED_CENTER).Caption Then
      optFeed(OPT_FEED_CENTER).value = True
   Else
      optFeed(OPT_FEED_LEFT).value = True
   End If
   
   txtChequeWidth.Text = mCArray(lngRow, COL.C_CHEQUE_W)
   txtChequeHeight.Text = mCArray(lngRow, COL.C_CHEQUE_H)
   txtStubWidth.Text = mCArray(lngRow, COL.C_CHEQUE_STUB_W)
   txtStubDateX.Text = mCArray(lngRow, COL.C_STUB_DETAIL_X)
   txtStubDateY.Text = mCArray(lngRow, COL.C_STUB_DETAIL_Y)
   txtBalanceX.Text = mCArray(lngRow, COL.C_STUB_BALANCE_X)
   txtBalanceY.Text = mCArray(lngRow, COL.C_STUB_BALANCE_Y)
   txtLineHeight.Text = mCArray(lngRow, COL.C_STUB_LINE_H)
   txtChequeDateX.Text = mCArray(lngRow, COL.C_CHEQUE_DATE_X)
   txtChequeDateY.Text = mCArray(lngRow, COL.C_CHEQUE_DATE_Y)
   txtDateWidth.Text = mCArray(lngRow, COL.C_CHEQUE_DATE_BOX_W)
   txtPayX.Text = mCArray(lngRow, COL.C_CHEQUE_PAYEE_X)
   txtPayY.Text = mCArray(lngRow, COL.C_CHEQUE_PAYEE_Y)
   txtHolderX.Text = mCArray(lngRow, COL.C_CHEQUE_PAYEE_MARK_X)
   txtHolderY.Text = mCArray(lngRow, COL.C_CHEQUE_PAYEE_MARK_Y)
   txtAmtThX.Text = mCArray(lngRow, COL.C_CHEQUE_AMT_TH_X)
   txtAmtThY.Text = mCArray(lngRow, COL.C_CHEQUE_AMT_TH_Y)
   txtAmtX.Text = mCArray(lngRow, COL.C_CHEQUE_AMT_X)
   txtAmtY.Text = mCArray(lngRow, COL.C_CHEQUE_AMT_Y)
   txtCreateUser.Text = mCArray(lngRow, COL.C_CREATE_USER)
   txtCreateDate.Text = mCArray(lngRow, COL.C_CREATE_DATETIME)
   txtUpdateUser.Text = mCArray(lngRow, COL.C_UPDATE_USER)
   txtUpdateDate.Text = mCArray(lngRow, COL.C_UPDATE_DATETIME)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetFocusGrid")
   Err.Raise gErrhandler.LastErrNo, "SetFocusGrid", gErrhandler.LastErrMsg
End Sub

Private Sub SetModeAndControl(Mode As Enum_ScrMode, pVal As Boolean)
On Error GoTo ErrHandle
   
   iMode = Mode
   Call SetMode(Me, Mode)
   
   If Mode = Initial Then
      cmdChequePreview.Enabled = False
   Else
      cmdChequePreview.Enabled = True
   End If
   
   
   txtPrinterModel.Locked = Not pVal
   chkStatus.Enabled = pVal
   optFeed(OPT_FEED_CENTER).Enabled = pVal
   optFeed(OPT_FEED_LEFT).Enabled = pVal
   txtChequeWidth.Locked = Not pVal
   txtChequeHeight.Locked = Not pVal
   txtStubWidth.Locked = Not pVal
   txtStubDateX.Locked = Not pVal
   txtStubDateY.Locked = Not pVal
   txtBalanceX.Locked = Not pVal
   txtBalanceY.Locked = Not pVal
   txtLineHeight.Locked = Not pVal
   txtChequeDateX.Locked = Not pVal
   txtChequeDateY.Locked = Not pVal
   txtDateWidth.Locked = Not pVal
   txtPayX.Locked = Not pVal
   txtPayY.Locked = Not pVal
   txtHolderX.Locked = Not pVal
   txtHolderY.Locked = Not pVal
   txtAmtThX.Locked = Not pVal
   txtAmtThY.Locked = Not pVal
   txtAmtX.Locked = Not pVal
   txtAmtY.Locked = Not pVal
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetModeAndControl")
   Err.Raise gErrhandler.LastErrNo, "SetModeAndControl", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCGridEX = Nothing
   Set mCArray = Nothing
   Set frmACCS383 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_SelectionChange()
On Error GoTo ErrHandle

   Call SetFocusGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_SelectionChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_Change()
On Error GoTo ErrHandle
   
   mskOrg.tag = ""
   txtOrgName.Text = ""
   
   Call ClearGrid
   Call ClearData

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim cls As clsOrg
   Set cls = New clsOrg

   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   If Not GetOrg_Acc(cls, mskOrg) Then
      GoTo BEFORE_EXIT
   End If
   
   mskOrg.Text = cls.ORG_FULLCODE
   mskOrg.tag = cls.ORG_ID
   txtOrgName.Text = cls.ORG_NAME
   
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
