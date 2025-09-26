VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS130 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   8235
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   15210
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   8235
   ScaleWidth      =   15210
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   8940
      TabIndex        =   44
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2740
      TabIndex        =   6
      Top             =   6740
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6795
      Left            =   0
      TabIndex        =   4
      Top             =   -90
      Width           =   11715
      Begin VB.Frame Frame1 
         BackColor       =   &H00FFFFFF&
         Height          =   1455
         Left            =   90
         TabIndex        =   19
         Top             =   4170
         Width           =   11535
         Begin VB.CommandButton cmdDetailExpense 
            Caption         =   "รายละเอียด"
            Height          =   315
            Left            =   9330
            TabIndex        =   46
            Top             =   210
            Width           =   1515
         End
         Begin VB.CommandButton cmdCalen 
            Height          =   315
            Index           =   1
            Left            =   7875
            Style           =   1  'Graphical
            TabIndex        =   36
            Top             =   1005
            Width           =   375
         End
         Begin EMS.SmartTextBox txtName 
            Height          =   315
            Left            =   1590
            TabIndex        =   20
            TabStop         =   0   'False
            Top             =   210
            Width           =   2490
            _extentx        =   4392
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS130.frx":0000
            textfont        =   "frmACCS130.frx":002C
         End
         Begin EMS.SmartTextBox txtAmt 
            Height          =   315
            Left            =   6690
            TabIndex        =   22
            TabStop         =   0   'False
            Top             =   210
            Width           =   1500
            _extentx        =   2646
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0
            inputstyle      =   2
            maxlength       =   20
            maxvalue        =   9999999999999.99
            scrollbars      =   0
            tabonenter      =   0
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS130.frx":0058
            textfont        =   "frmACCS130.frx":0084
            alignment       =   1
            alignment       =   1
         End
         Begin EMS.SmartTextBox txtPer 
            Height          =   315
            Left            =   1590
            TabIndex        =   24
            TabStop         =   0   'False
            Top             =   600
            Width           =   1500
            _extentx        =   2646
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0
            inputstyle      =   2
            maxlength       =   20
            maxvalue        =   9999999999999.99
            scrollbars      =   0
            tabonenter      =   0
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS130.frx":00B0
            textfont        =   "frmACCS130.frx":00DC
            alignment       =   1
            alignment       =   1
         End
         Begin EMS.SmartTextBox txtOpr 
            Height          =   315
            Left            =   4350
            TabIndex        =   26
            TabStop         =   0   'False
            Top             =   600
            Width           =   1500
            _extentx        =   2646
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0
            inputstyle      =   2
            maxlength       =   20
            maxvalue        =   9999999999999.99
            scrollbars      =   0
            tabonenter      =   0
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS130.frx":0108
            textfont        =   "frmACCS130.frx":0134
            alignment       =   1
            alignment       =   1
         End
         Begin EMS.SmartTextBox txtInv 
            Height          =   315
            Left            =   6690
            TabIndex        =   28
            TabStop         =   0   'False
            Top             =   600
            Width           =   1500
            _extentx        =   2646
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0
            inputstyle      =   2
            maxlength       =   20
            maxvalue        =   9999999999999.99
            scrollbars      =   0
            tabonenter      =   0
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS130.frx":0160
            textfont        =   "frmACCS130.frx":018C
            alignment       =   1
            alignment       =   1
         End
         Begin EMS.SmartTextBox txtDocNo 
            Height          =   315
            Left            =   1590
            TabIndex        =   30
            Top             =   1005
            Width           =   2490
            _extentx        =   4392
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disablebackcolor=   16777215
            disableforecolor=   0
            maxlength       =   20
            scrollbars      =   0
            tabonenter      =   0
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS130.frx":01B8
            textfont        =   "frmACCS130.frx":01E4
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   0
            Left            =   -240
            TabIndex        =   35
            Top             =   120
            Visible         =   0   'False
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   1
            Left            =   6690
            TabIndex        =   37
            Top             =   1005
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin VB.CommandButton cmdCalen 
            Height          =   315
            Index           =   0
            Left            =   930
            Style           =   1  'Graphical
            TabIndex        =   34
            Top             =   120
            Visible         =   0   'False
            Width           =   375
         End
         Begin EMS.SmartTextBox txtOth 
            Height          =   315
            Left            =   9345
            TabIndex        =   47
            TabStop         =   0   'False
            Top             =   1005
            Width           =   1500
            _extentx        =   2646
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0
            inputstyle      =   2
            maxlength       =   20
            maxvalue        =   9999999999999.99
            scrollbars      =   0
            tabonenter      =   0
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS130.frx":0210
            textfont        =   "frmACCS130.frx":023C
            alignment       =   1
            alignment       =   1
         End
         Begin EMS.SmartTextBox txtOthInv 
            Height          =   315
            Left            =   9345
            TabIndex        =   50
            TabStop         =   0   'False
            Top             =   600
            Width           =   1500
            _extentx        =   2646
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0
            inputstyle      =   2
            maxlength       =   20
            maxvalue        =   9999999999999.99
            scrollbars      =   0
            tabonenter      =   0
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS130.frx":0268
            textfont        =   "frmACCS130.frx":0294
            alignment       =   1
            alignment       =   1
         End
         Begin VB.Label lblOthInv 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "งบลงทุนอื่น"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   8490
            TabIndex        =   51
            Top             =   645
            Width           =   780
         End
         Begin VB.Label lblOth 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "งบรายจ่ายอื่น"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   8340
            TabIndex        =   48
            Top             =   1050
            Width           =   930
         End
         Begin VB.Label lblDocDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ลงวันที่"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   6105
            TabIndex        =   33
            Top             =   1065
            Width           =   480
         End
         Begin VB.Label lblDocNo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   $"frmACCS130.frx":02C0
            ForeColor       =   &H00FF0000&
            Height          =   390
            Left            =   225
            TabIndex        =   31
            Top             =   960
            Width           =   1275
         End
         Begin VB.Label lblInv 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "งบลงทุน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6015
            TabIndex        =   29
            Top             =   630
            Width           =   570
         End
         Begin VB.Label lblOpr 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "งบดำเนินงาน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3300
            TabIndex        =   27
            Top             =   630
            Width           =   945
         End
         Begin VB.Label lblPer 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "งบบุคลากร"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   750
            TabIndex        =   25
            Top             =   630
            Width           =   750
         End
         Begin VB.Label lblAmt 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "รวม"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6300
            TabIndex        =   23
            Top             =   255
            Width           =   285
         End
         Begin VB.Label lblName 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "งบประมาณ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   720
            TabIndex        =   21
            Top             =   210
            Width           =   765
         End
         Begin VB.Label lblReceiveDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่ได้รับอนุมัติงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   -315
            TabIndex        =   32
            Top             =   135
            Visible         =   0   'False
            Width           =   1890
         End
      End
      Begin VB.Frame Frame6 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Enabled         =   0   'False
         Height          =   435
         Left            =   120
         TabIndex        =   7
         Top             =   6240
         Width           =   11475
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   540
            TabIndex        =   8
            TabStop         =   0   'False
            Top             =   90
            Width           =   1875
            _extentx        =   3307
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   14737632
            disableforecolor=   0
            enabled         =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS130.frx":02E3
            textfont        =   "frmACCS130.frx":030F
         End
         Begin EMS.SmartTextBox txtCreateDate 
            Height          =   315
            Left            =   3390
            TabIndex        =   9
            TabStop         =   0   'False
            Top             =   90
            Width           =   1875
            _extentx        =   3307
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   14737632
            disableforecolor=   0
            enabled         =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS130.frx":033B
            textfont        =   "frmACCS130.frx":0367
            alignment       =   2
            alignment       =   2
         End
         Begin EMS.SmartTextBox txtUpdateUser 
            Height          =   315
            Left            =   6420
            TabIndex        =   10
            TabStop         =   0   'False
            Top             =   90
            Width           =   1875
            _extentx        =   3307
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   14737632
            disableforecolor=   0
            enabled         =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS130.frx":0393
            textfont        =   "frmACCS130.frx":03BF
         End
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9570
            TabIndex        =   11
            TabStop         =   0   'False
            Top             =   90
            Width           =   1875
            _extentx        =   3307
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   14737632
            disableforecolor=   0
            enabled         =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS130.frx":03EB
            textfont        =   "frmACCS130.frx":0417
            alignment       =   2
            alignment       =   2
         End
         Begin VB.Label Label38 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   255
            Left            =   5640
            TabIndex        =   15
            Top             =   120
            Width           =   735
         End
         Begin VB.Label Label25 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8580
            TabIndex        =   14
            Top             =   120
            Width           =   915
         End
         Begin VB.Label Label48 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2700
            TabIndex        =   13
            Top             =   120
            Width           =   855
         End
         Begin VB.Label Label49 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   255
            Left            =   30
            TabIndex        =   12
            Top             =   120
            Width           =   555
         End
      End
      Begin EMS.SmartTextBox txtYear 
         Height          =   315
         Left            =   2280
         TabIndex        =   16
         Top             =   270
         Width           =   735
         _extentx        =   1296
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disablebackcolor=   16777215
         disableforecolor=   0
         inputstyle      =   1
         maxlength       =   4
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmACCS130.frx":0443
         textfont        =   "frmACCS130.frx":046F
         alignment       =   2
         alignment       =   2
      End
      Begin EMS.SmartTextBox txtRemark 
         Height          =   465
         Left            =   1680
         TabIndex        =   17
         Top             =   5670
         Width           =   9255
         _extentx        =   16325
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disablebackcolor=   16777215
         disableforecolor=   0
         maxlength       =   250
         multiline       =   -1
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmACCS130.frx":049B
         textfont        =   "frmACCS130.frx":04C7
      End
      Begin GridEX20.GridEX grdData 
         Height          =   3045
         Left            =   90
         TabIndex        =   38
         Top             =   690
         Width           =   11535
         _ExtentX        =   20346
         _ExtentY        =   5371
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
         FormatStyle(1)  =   "frmACCS130.frx":04F3
         FormatStyle(2)  =   "frmACCS130.frx":064F
         FormatStyle(3)  =   "frmACCS130.frx":06FF
         FormatStyle(4)  =   "frmACCS130.frx":07B3
         FormatStyle(5)  =   "frmACCS130.frx":088B
         FormatStyle(6)  =   "frmACCS130.frx":0943
         FormatStyle(7)  =   "frmACCS130.frx":0A23
         ImageCount      =   0
         PrinterProperties=   "frmACCS130.frx":0A43
      End
      Begin EMS.SmartTextBox txtAmount 
         Height          =   315
         Left            =   1540
         TabIndex        =   40
         TabStop         =   0   'False
         Top             =   3810
         Width           =   1650
         _extentx        =   2910
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         enabled         =   0
         inputstyle      =   3
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmACCS130.frx":0C1B
         textfont        =   "frmACCS130.frx":0C47
         alignment       =   1
         alignment       =   1
      End
      Begin EMS.SmartTextBox txtAmountPer 
         Height          =   315
         Left            =   3250
         TabIndex        =   41
         TabStop         =   0   'False
         Top             =   3810
         Width           =   1260
         _extentx        =   2223
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         enabled         =   0
         inputstyle      =   3
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmACCS130.frx":0C73
         textfont        =   "frmACCS130.frx":0C9F
         alignment       =   1
         alignment       =   1
      End
      Begin EMS.SmartTextBox txtAmountOpr 
         Height          =   315
         Left            =   4570
         TabIndex        =   42
         TabStop         =   0   'False
         Top             =   3810
         Width           =   1230
         _extentx        =   2170
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         enabled         =   0
         inputstyle      =   3
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmACCS130.frx":0CCB
         textfont        =   "frmACCS130.frx":0CF7
         alignment       =   1
         alignment       =   1
      End
      Begin EMS.SmartTextBox txtAmountInv 
         Height          =   315
         Left            =   5860
         TabIndex        =   43
         TabStop         =   0   'False
         Top             =   3810
         Width           =   1230
         _extentx        =   2170
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         enabled         =   0
         inputstyle      =   3
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmACCS130.frx":0D23
         textfont        =   "frmACCS130.frx":0D4F
         alignment       =   1
         alignment       =   1
      End
      Begin EMS.SmartTextBox txtAmountOth 
         Height          =   315
         Left            =   8470
         TabIndex        =   49
         TabStop         =   0   'False
         Top             =   3810
         Width           =   1260
         _extentx        =   2223
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         enabled         =   0
         inputstyle      =   3
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmACCS130.frx":0D7B
         textfont        =   "frmACCS130.frx":0DA7
         alignment       =   1
         alignment       =   1
      End
      Begin EMS.SmartTextBox txtAmountOthInv 
         Height          =   315
         Left            =   7150
         TabIndex        =   52
         TabStop         =   0   'False
         Top             =   3810
         Width           =   1260
         _extentx        =   2223
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         enabled         =   0
         inputstyle      =   3
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmACCS130.frx":0DD3
         textfont        =   "frmACCS130.frx":0DFF
         alignment       =   1
         alignment       =   1
      End
      Begin VB.Label lblAmountAll 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "รวม"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1210
         TabIndex        =   39
         Top             =   3810
         Width           =   285
      End
      Begin VB.Label lblRemark 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "หมายเหตุ "
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   885
         TabIndex        =   18
         Top             =   5655
         Width           =   720
      End
      Begin VB.Label lblYear 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ปีงบประมาณ"
         ForeColor       =   &H000000FF&
         Height          =   195
         Left            =   1305
         TabIndex        =   5
         Top             =   315
         Width           =   870
      End
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   2
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1360
      TabIndex        =   1
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4140
      TabIndex        =   0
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
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   3
      Top             =   6740
      Width           =   1335
   End
End
Attribute VB_Name = "frmACCS130"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmACCS130"
Private Const SCREEN_ID = "ACCS130"
Private Const TITLE_NAME = "บันทึกวงเงินงบประมาณประจำปี"

Private Const FIRST_TIME = "ประจำปี"
Private Const NOT_FIRST_TIME = "เพิ่มเติมครั้งที่ "

Private mLock As clsLockUI
Private iMode As Enum_ScrMode

Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Private mCArrDetail As CgrdArray
Private gEstimateID As String
Private gReceiveNo As String
Private mBlnMAddLoadEstimate As Boolean

Private Enum COL
   C_RECEIVE_NAME = 0
   C_AMT
   C_PER_AMT
   C_OPR_AMT
   C_INV_AMT
   C_OTH_INV_AMT
   C_OTH_AMT
   C_DOC_NO
   C_DOC_DATE
   C_REMARK
   C_RECEIVE_NO
   C_BUDGET_YEAR
   C_CREATE_USER
   C_CREATE_DATETIME
   C_UPDATE_USER
   C_UPDATE_DATETIME
   C_ESTIMATE_ID
   C_COUNT
End Enum


Private Sub cmdAdd_Click()
On Error GoTo ErrHandle

   iMode = Add
   txtName.text = ""
   txtAmt.text = ""
   txtPer.text = ""
   txtOpr.text = ""
   txtInv.text = ""
   txtOthInv.text = ""
   txtOth.text = ""
   mskDate(0).text = gConstMskDate
   txtDocNo.text = ""
   mskDate(1).text = gConstMskDate
   txtRemark.text = ""
   gEstimateID = ""
   mCArrDetail.Clear
   mBlnMAddLoadEstimate = False
   
   If grdData.row > 0 Then
      txtName.text = NOT_FIRST_TIME & Val(mCArray(grdData.Rowcount, COL.C_RECEIVE_NO)) + 1
   Else
      txtName.text = FIRST_TIME
   End If

   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   
   If txtPer.Visible And txtPer.Enabled Then txtPer.SetFocus
  
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCalen_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDate.Item(Index))

   If Not mLock Is Nothing Then mLock.UnlockUI
   If mskDate.Item(Index).Enabled Then mskDate.Item(Index).SetFocus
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

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call LoadData
   If grdData.Rowcount > 0 Then
      iMode = Ready
   Else
      iMode = initial
      
      Call ClearField
   End If
   
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   
   mBlnMAddLoadEstimate = False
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

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   
   Dim sRow As String
   sRow = grdData.row
   
   Dim sDetail As String
   sDetail = Replace(TITLE_NAME & CStr(IIf(mCArray(grdData.row, COL.C_RECEIVE_NAME) = "ประจำปี", "", mCArray(grdData.row, COL.C_RECEIVE_NAME))) & " ", "ข้อมูล", "")
   
   If MsgBox(GetMsg(Delete_Data_Confirm, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   If Not DeleteData Then GoTo BEFORE_EXIT
   
   If LoadData Then
      iMode = Ready
   Else
      iMode = initial
      Call ClearField
   End If
   
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   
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

Private Sub cmdDetailExpense_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim frm As frmACCS130_1
   Set frm = New frmACCS130_1
   
   Dim i As Long
   Dim j As Long
   Dim strArrData() As String
   If iMode = Add Then
      If Not mBlnMAddLoadEstimate Then
         If grdData.row > 0 Then
             Call LoadGetEstimate(txtYear.text, Val(mCArray(grdData.Rowcount, COL.C_RECEIVE_NO)) + 1, "N", "")
             gReceiveNo = Val(mCArray(grdData.Rowcount, COL.C_RECEIVE_NO)) + 1
         Else
            Call LoadGetEstimate(txtYear.text, "0", "Y", "")
            gReceiveNo = 0
         End If
      End If
   
      frm.P_RECEIVE_NO = gReceiveNo
      frm.P_YEAR = txtYear.text
   Else
      frm.P_RECEIVE_NO = mCArray(grdData.row, COL.C_RECEIVE_NO)
      frm.P_YEAR = mCArray(grdData.row, COL.C_BUDGET_YEAR)
   End If
   
   
   frm.P_RECEIVE_Name = txtName.text
   frm.P_Mode = iMode
   
   If Not (iMode = Add Or iMode = edit) Then
      Call LoadExpData(mCArray(grdData.row, COL.C_BUDGET_YEAR), mCArray(grdData.row, COL.C_RECEIVE_NO), mCArray(grdData.row, COL.C_ESTIMATE_ID))
   End If
  

   If Not mCArrDetail Is Nothing Then
      If mCArrDetail.ItemCount > 0 Then
         If Not frm.Set_mCArray(mCArrDetail) Then GoTo BEFORE_EXIT
         frm.P_ESTIMATE_ID = mCArrDetail(mCArrDetail.ItemCount, frmACCS130_1.COL_ESTIMATE_ID)
      End If
   End If

   Load frm
   frm.Show vbModal
   If frm.RefreshNow Then
      If Not frm.Get_mCArray(mCArrDetail) Then GoTo BEFORE_EXIT
      gEstimateID = frm.EstimateId
      txtPer.text = Format_Money(str$(frm.SumP), , , False, "0.00")
      txtOpr.text = Format_Money(str$(frm.SumO), , , False, "0.00")
      txtInv.text = Format_Money(str$(frm.SumI), , , False, "0.00")
      txtOthInv.text = Format_Money(str$(frm.SumH), , , False, "0.00")
      txtOth.text = Format_Money(str$(frm.SumE), , , False, "0.00")
      
      If iMode = Add Then
         mBlnMAddLoadEstimate = True
      End If
   Else
      If iMode = Add Then
         If Not mBlnMAddLoadEstimate Then
            gEstimateID = ""
            mCArrDetail.Clear
            txtPer.text = ""
            txtOpr.text = ""
            txtInv.text = ""
            txtOthInv.text = ""
            txtOth.text = ""
         End If
      End If
   End If
          
BEFORE_EXIT:
   If Not frm Is Nothing Then Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDetailExpense_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEdit_Click()
Dim sBudgetYear As String
Dim sReceiveNo As String
Dim sEstimateID As String
On Error GoTo ErrHandle

   iMode = edit
   sBudgetYear = mCArray(grdData.row, COL.C_BUDGET_YEAR)
   sReceiveNo = mCArray(grdData.row, COL.C_RECEIVE_NO)
   sEstimateID = mCArray(grdData.row, COL.C_ESTIMATE_ID)
   gReceiveNo = sReceiveNo
   gEstimateID = sEstimateID
   Call LoadExpData(sBudgetYear, sReceiveNo, sEstimateID)
 
   
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   
   If txtPer.Visible And txtPer.Enabled Then txtPer.SetFocus
   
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

Private Sub cmdSave_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
      
   Dim dbl_AMT As Double
   Dim dbl_PerAmt As Double
   Dim dbl_OprAmt As Double
   Dim dbl_InvAmt As Double
   Dim i As Long
   Dim str As String
   
   str = txtName.text
   
   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not SaveData Then GoTo BEFORE_EXIT
   If Not LoadData Then GoTo BEFORE_EXIT
   
   grdData.row = mCArray.FindItem(COL.C_RECEIVE_NAME, str)
   
   iMode = Ready
   
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   
   mBlnMAddLoadEstimate = False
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

   Dim frm As frmACCS130s
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Set frm = New frmACCS130s

   Load frm
   frm.Show vbModal
   If Not frm.P_SELECT_CANCEL Then
      txtYear.text = frm.P_BUDGET_YEAR
      gReceiveNo = frm.P_RECEIVE_NO
      Call LoadData
      iMode = Ready
      Call SetMode(Me, iMode)
      Call SetLocalMode(iMode)
      grdData.row = mCArray.FindItem(COL.C_RECEIVE_NO, gReceiveNo)
   Else
      If grdData.Rowcount > 0 Then
         iMode = Ready
      Else
         iMode = initial
      End If
      Call SetMode(Me, iMode)
      Call SetLocalMode(iMode)

   End If
   Unload frm
      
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

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   Set mCArrDetail = New CgrdArray
   Call mCArrDetail.Init(frmACCS130_1.COL_COUNT)


   Me.tag = SCREEN_ID
   
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   
   Call InitForm_Style(Me, True, True)
   Call initGrid
   Call SetTabIndex
   
   cmdCalen(0).Picture = LoadResPicture("CALENDAR", 0)
   cmdCalen(1).Picture = LoadResPicture("CALENDAR", 0)
   txtYear.text = gUser.Default_Budget_Year
   If LoadData Then
      iMode = Ready
   Else
      iMode = initial
   End If
   
   Call SetMode(Me, iMode)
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

Private Sub DoExit()
On Error GoTo ErrHandle
   Unload Me
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle

   Dim obj As control
   
   For Each obj In Me
      If TypeOf obj Is SmartTextBox And obj.name <> "txtYear" Then
         obj.text = ""
      End If
      If TypeOf obj Is MaskEdBox Then
         obj.text = gConstMskDate
      End If
   Next obj
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub SetLocalMode(Mode As Enum_ScrMode)
On Error GoTo ErrHandle

   Dim obj As control
   
   Select Case Mode
      Case initial
         If txtYear.text < gUser.Default_Budget_Year Or txtYear.text > Val(gUser.Default_Budget_Year) + 1 Then
            cmdAdd.Visible = True
            cmdAdd.Enabled = False
            cmdEdit.Visible = True
            cmdEdit.Enabled = False
            cmdDelete.Visible = True
            cmdDelete.Enabled = False
         Else
            cmdAdd.Visible = True
            cmdAdd.Enabled = cBoolTag(cmdAdd.tag)
            cmdEdit.Visible = False
            cmdEdit.Enabled = False
            cmdDelete.Visible = False
            cmdDelete.Enabled = False
         End If
        For Each obj In Me
            If TypeOf obj Is SmartTextBox And obj.name <> "txtYear" Then
               obj.Locked = True
            End If
            If TypeOf obj Is MaskEdBox Then
               obj.Enabled = False
            End If
         Next obj
         txtYear.Locked = False
         cmdCalen(0).Enabled = False
         cmdCalen(1).Enabled = False
         grdData.Enabled = True
         
         cmdDetailExpense.Enabled = False
      Case Add
         For Each obj In Me
            If TypeOf obj Is SmartTextBox And obj.name <> "txtYear" Then
               obj.Locked = False
            End If
            If TypeOf obj Is MaskEdBox Then
               obj.Enabled = True
            End If
         Next obj
         cmdCalen(0).Enabled = True
         cmdCalen(1).Enabled = True
         txtYear.Locked = True
         grdData.Enabled = False
         
         cmdDetailExpense.Enabled = True
      Case edit
         For Each obj In Me
            If TypeOf obj Is SmartTextBox And obj.name <> "txtYear" Then
               obj.Locked = False
            End If
            If TypeOf obj Is MaskEdBox Then
               obj.Enabled = True
            End If
         Next obj
         cmdCalen(0).Enabled = True
         cmdCalen(1).Enabled = True
         txtYear.Locked = True
         grdData.Enabled = False
         
         cmdDetailExpense.Enabled = True
      Case Ready
         If txtYear.text < gUser.Default_Budget_Year Or txtYear.text > Val(gUser.Default_Budget_Year) + 1 Then
            cmdAdd.Visible = True
            cmdAdd.Enabled = False
            cmdEdit.Visible = True
            cmdEdit.Enabled = False
            cmdDelete.Visible = True
            cmdDelete.Enabled = False
         Else
            cmdAdd.Visible = True
            cmdAdd.Enabled = cBoolTag(cmdAdd.tag)
            cmdEdit.Visible = True
            cmdEdit.Enabled = cBoolTag(cmdEdit.tag)
            cmdDelete.Visible = True
            cmdDelete.Enabled = cBoolTag(cmdDelete.tag)
         End If
         For Each obj In Me
            If TypeOf obj Is SmartTextBox And obj.name <> "txtYear" Then
               obj.Locked = True
            End If
            If TypeOf obj Is MaskEdBox Then
               obj.Enabled = False
            End If
         Next obj
         cmdCalen(0).Enabled = False
         cmdCalen(1).Enabled = False
         txtYear.Locked = False
         grdData.Enabled = True
         
         cmdDetailExpense.Enabled = True
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()

   Dim Index As Integer
   
   Index = 0
   txtYear.TabIndex = Index
   Index = Index + 1
   grdData.TabIndex = Index
   Index = Index + 1
   txtPer.TabIndex = Index
   Index = Index + 1
   txtOpr.TabIndex = Index
   Index = Index + 1
   txtInv.TabIndex = Index
   Index = Index + 1
   txtOthInv.TabIndex = Index
   Index = Index + 1
   txtOth.TabIndex = Index
   Index = Index + 1
'   mskDate(0).TabIndex = index
'   index = index + 1
   cmdCalen(0).TabIndex = Index
   Index = Index + 1
   txtDocNo.TabIndex = Index
   Index = Index + 1
   mskDate(1).TabIndex = Index
   Index = Index + 1
   cmdCalen(1).TabIndex = Index
   Index = Index + 1
   cmdAdd.TabIndex = Index
   Index = Index + 1
   cmdEdit.TabIndex = Index
   Index = Index + 1
   cmdDelete.TabIndex = Index
   Index = Index + 1
   cmdSearch.TabIndex = Index
   Index = Index + 1
   cmdExit.TabIndex = Index
   Index = Index + 1
   cmdSave.TabIndex = Index
   Index = Index + 1
   cmdCancel.TabIndex = Index

End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
 ValidateData = False
 
   Dim eERR As Enum_ErrorType
   
   If Len(Trim$(txtYear.text)) <> 4 Then
      If Trim$(txtYear.text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblYear.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      Else
         Call GetResMsg(0, GetMsg(Invalid_Data, lblYear.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      End If
      mLock.UnlockUI
      If txtYear.Visible And txtYear.Enabled Then txtYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   
'   If Trim$(txtPer.text) = "" Then
'      Call GetResMsg(0, GetMsg(Missing_Data, lblPer.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'      mLock.UnlockUI
'      If txtPer.Visible And txtPer.Enabled Then txtPer.SetFocus
'      GoTo BEFORE_EXIT
'   End If
'
'   If Trim$(txtOpr.text) = "" Then
'      Call GetResMsg(0, GetMsg(Missing_Data, lblOpr.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'      mLock.UnlockUI
'      If txtOpr.Visible And txtOpr.Enabled Then txtOpr.SetFocus
'      GoTo BEFORE_EXIT
'   End If
'
'   If Trim$(txtInv.text) = "" Then
'      Call GetResMsg(0, GetMsg(Missing_Data, lblInv.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'      mLock.UnlockUI
'      If txtInv.Visible And txtInv.Enabled Then txtInv.SetFocus
'      GoTo BEFORE_EXIT
'   End If

   If Not mCArrDetail Is Nothing Then
      If mCArrDetail.ItemCount <= 0 Then
         Call GetResMsg(0, GetMsg(Missing_Data, "รายละเอียดวงเงินงบประมาณ", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         GoTo BEFORE_EXIT
      End If
   Else
      Call GetResMsg(0, GetMsg(Missing_Data, "รายละเอียดวงเงินงบประมาณ", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      GoTo BEFORE_EXIT
   End If
'ซ่อนรายการวันที่อนุมัติแล้ว จึงไม่จำเป็นต้องตรวจสอบอีก
'   If Not AccValidate_Date_FromTo_Ex(mskDate(0), mskDate(1), "วันที่ได้รับอนุมัติงบประมาณ", "ลงวันที่", True, True, True, eERR) Then
'      mLock.UnlockUI
'      If eERR = ERR_TYPE_FROM Then
'         If mskDate(0).Visible And mskDate(0).Enabled Then
'            mskDate(0).SetFocus
'         End If
'      Else
'         If mskDate(1).Visible And mskDate(1).Enabled Then
'            mskDate(1).SetFocus
'         End If
'      End If
'      GoTo BEFORE_EXIT
'   End If
   
   If Trim$(txtDocNo.text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblDocNo.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtDocNo.Visible And txtDocNo.Enabled Then txtDocNo.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not Validate_Date(mskDate(1).text, True, , "ลงวันที่") Then
      mLock.UnlockUI
      If mskDate(1).Visible And mskDate(1).Enabled Then mskDate(1).SetFocus
      GoTo BEFORE_EXIT
   End If

   If grdData.Rowcount > 0 Then
      If iMode = Add Then
'         If Not AccValidate_Date_FromTo(mCArray(grdData.rowCount, COL.C_APPROVE_DATE), mskDate(0).text, "วันที่ได้รับอนุมัติงบประมาณ" & mCArray(grdData.rowCount, COL.C_RECEIVE_NAME) & " (" & mCArray(grdData.rowCount, COL.C_APPROVE_DATE) & ") ", "ข้อมูลวันที่ได้รับอนุมัติงบประมาณ" & txtName.text) Then
'            mLock.UnlockUI
'            If mskDate(0).Visible And mskDate(0).Enabled Then mskDate(0).SetFocus
'            GoTo BEFORE_EXIT
'         End If
         If Not AccValidate_Date_FromTo(mCArray(grdData.Rowcount, COL.C_DOC_DATE), mskDate(1).text, "ลงวันที่" & mCArray(grdData.Rowcount, COL.C_RECEIVE_NAME) & " (" & mCArray(grdData.Rowcount, COL.C_DOC_DATE) & ") ", "ข้อมูลลงวันที่" & txtName.text & " ") Then
            mLock.UnlockUI
            If mskDate(1).Visible And mskDate(1).Enabled Then mskDate(1).SetFocus
            GoTo BEFORE_EXIT
         End If
      ElseIf iMode = edit Then
         If grdData.row > 1 Then
'            If Not AccValidate_Date_FromTo(mCArray(grdData.row - 1, COL.C_APPROVE_DATE), mskDate(0).text, "วันที่ได้รับอนุมัติงบประมาณ" & mCArray(grdData.row - 1, COL.C_RECEIVE_NAME) & " (" & mCArray(grdData.row - 1, COL.C_APPROVE_DATE) & ") ", "ข้อมูลวันที่ได้รับอนุมัติงบประมาณ" & mCArray(grdData.row, COL.C_RECEIVE_NAME)) Then
'               mLock.UnlockUI
'               If mskDate(0).Visible And mskDate(0).Enabled Then mskDate(0).SetFocus
'               GoTo BEFORE_EXIT
'            End If
            If Not AccValidate_Date_FromTo(mCArray(grdData.row - 1, COL.C_DOC_DATE), mskDate(1).text, "ลงวันที่" & mCArray(grdData.row - 1, COL.C_RECEIVE_NAME) & " (" & mCArray(grdData.row - 1, COL.C_DOC_DATE) & ") ", "ข้อมูลลงวันที่" & mCArray(grdData.row, COL.C_RECEIVE_NAME) & " ") Then
               mLock.UnlockUI
               If mskDate(1).Visible And mskDate(1).Enabled Then mskDate(1).SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
         If grdData.row < grdData.Rowcount Then
'            If Not AccValidate_Date_FromTo(mskDate(0).text, mCArray(grdData.row + 1, COL.C_APPROVE_DATE), "วันที่ได้รับอนุมัติงบประมาณ" & mCArray(grdData.row, COL.C_RECEIVE_NAME), "ข้อมูลวันที่ได้รับอนุมัติงบประมาณ" & mCArray(grdData.row + 1, COL.C_RECEIVE_NAME) & " (" & mCArray(grdData.row + 1, COL.C_APPROVE_DATE) & ") ") Then
'               mLock.UnlockUI
'               If mskDate(0).Visible And mskDate(0).Enabled Then mskDate(0).SetFocus
'               GoTo BEFORE_EXIT
'            End If
            If Not AccValidate_Date_FromTo(mskDate(1).text, mCArray(grdData.row + 1, COL.C_DOC_DATE), "ลงวันที่" & mCArray(grdData.row, COL.C_RECEIVE_NAME), "ข้อมูลลงวันที่" & mCArray(grdData.row + 1, COL.C_RECEIVE_NAME) & " (" & mCArray(grdData.row + 1, COL.C_DOC_DATE) & ") ") Then
               mLock.UnlockUI
               If mskDate(1).Visible And mskDate(1).Enabled Then mskDate(1).SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
      End If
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
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "งบประมาณ", 3.8, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วงเงินที่ได้รับอนุมัติ", 7, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "งบบุคลากร", 5, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "งบดำเนินงาน", 5, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "งบลงทุน", 5, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "งบลงทุนอื่น", 5, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "งบรายจ่ายอื่น", 5, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "อนุมัติประมาณการรายจ่ายเลขที่", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลงวันที่", 4, jgexAlignCenter)
   
   m_TotalWidth = 43
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   
   Call mCArray.Init(COL.C_COUNT)
   Call mCGridEX.InitObject(grdData, mCArray, , False)
   
   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "initGrid")
   Err.Raise gErrhandler.LastErrNo, "initGrid", gErrhandler.LastErrMsg
End Sub

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim pData(COL.C_COUNT) As String
   Dim i As Long
   Dim sBudgetYear As String
   Dim dbl_AMT As Double
   Dim dbl_PerAmt As Double
   Dim dbl_OprAmt As Double
   Dim dbl_InvAmt As Double
   Dim dbl_OthInvAmt As Double
   Dim dbl_OthAmt As Double
   Dim cls As clsPipeData

   LoadData = False

   mCArray.Clear

   sBudgetYear = Trim$(txtYear.text)
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBudgetYear) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "A1_GetYearlyBudget", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode, , , False) Then GoTo BEFORE_EXIT
   
   Rowcount = Val(SASDGetValue(gSaSc, rcode, ROW_COUNT))
   
   Set cls = New clsPipeData
   Call cls.Init(gSaSc, columnpipe, Rowcount, COL.C_COUNT, rcode)
   
   Call cls.SetValue(COL.C_PER_AMT, "PER_AMT")
   Call cls.SetValue(COL.C_OPR_AMT, "OPR_AMT")
   Call cls.SetValue(COL.C_INV_AMT, "INV_AMT")
   Call cls.SetValue(COL.C_OTH_INV_AMT, "OTH_INV_AMT")
   Call cls.SetValue(COL.C_OTH_AMT, "OTH_AMT")
'   Call cls.SetValue(COL.C_APPROVE_DATE, "APPROVE_DATE")
   Call cls.SetValue(COL.C_ESTIMATE_ID, "ESTIMATE_ID")
   Call cls.SetValue(COL.C_DOC_NO, "DOC_NO")
   Call cls.SetValue(COL.C_DOC_DATE, "DOC_DATE")
   Call cls.SetValue(COL.C_REMARK, "REMARK")
   Call cls.SetValue(COL.C_RECEIVE_NO, "RECEIVE_NO")
   Call cls.SetValue(COL.C_BUDGET_YEAR, "BUDGET_YEAR")
   Call cls.SetValue(COL.C_CREATE_USER, "CREATE_USER")
   Call cls.SetValue(COL.C_CREATE_DATETIME, "CREATE_DATETIME")
   Call cls.SetValue(COL.C_UPDATE_USER, "UPDATE_USER")
   Call cls.SetValue(COL.C_UPDATE_DATETIME, "UPDATE_DATETIME")
   
   For i = 0 To Rowcount - 1
      pData(COL.C_PER_AMT) = Format_Money(cls.GetValue(COL.C_PER_AMT))
      pData(COL.C_OPR_AMT) = Format_Money(cls.GetValue(COL.C_OPR_AMT))
      pData(COL.C_INV_AMT) = Format_Money(cls.GetValue(COL.C_INV_AMT))
      pData(COL.C_OTH_INV_AMT) = Format_Money(cls.GetValue(COL.C_OTH_INV_AMT))
      pData(COL.C_OTH_AMT) = Format_Money(cls.GetValue(COL.C_OTH_AMT))
   '  pData(COL.C_APPROVE_DATE) = ThaiDate(cls.GetValue(COL.C_APPROVE_DATE))
      pData(COL.C_ESTIMATE_ID) = cls.GetValue(COL.C_ESTIMATE_ID)
      pData(COL.C_DOC_NO) = cls.GetValue(COL.C_DOC_NO)
      pData(COL.C_DOC_DATE) = ThaiDate(cls.GetValue(COL.C_DOC_DATE))
      pData(COL.C_REMARK) = cls.GetValue(COL.C_REMARK)
      pData(COL.C_RECEIVE_NO) = cls.GetValue(COL.C_RECEIVE_NO)
      pData(COL.C_BUDGET_YEAR) = cls.GetValue(COL.C_BUDGET_YEAR)
      
      If pData(COL.C_RECEIVE_NO) = "0" Then
         pData(COL.C_RECEIVE_NAME) = FIRST_TIME
      Else
         pData(COL.C_RECEIVE_NAME) = NOT_FIRST_TIME & pData(COL.C_RECEIVE_NO)
      End If
      
      pData(COL.C_AMT) = Format_Money(CDbl(Unformat_Money(pData(COL.C_PER_AMT))) + CDbl(Unformat_Money(pData(COL.C_OPR_AMT))) + CDbl(Unformat_Money(pData(COL.C_INV_AMT))) + CDbl(Unformat_Money(pData(COL.C_OTH_AMT))))
      
      pData(COL.C_CREATE_USER) = cls.GetValue(COL.C_CREATE_USER)
      pData(COL.C_CREATE_DATETIME) = modDate.ThaiDate(cls.GetValue(COL.C_CREATE_DATETIME))
      pData(COL.C_UPDATE_USER) = cls.GetValue(COL.C_UPDATE_USER)
      pData(COL.C_UPDATE_DATETIME) = modDate.ThaiDate(cls.GetValue(COL.C_UPDATE_DATETIME))
      
      dbl_AMT = dbl_AMT + CDbl(Unformat_Money(pData(COL.C_AMT)))
      dbl_PerAmt = dbl_PerAmt + CDbl(Unformat_Money(pData(COL.C_PER_AMT)))
      dbl_OprAmt = dbl_OprAmt + CDbl(Unformat_Money(pData(COL.C_OPR_AMT)))
      dbl_InvAmt = dbl_InvAmt + CDbl(Unformat_Money(pData(COL.C_INV_AMT)))
      dbl_OthInvAmt = dbl_OthInvAmt + CDbl(Unformat_Money(pData(COL.C_OTH_INV_AMT)))
      dbl_OthAmt = dbl_OthAmt + CDbl(Unformat_Money(pData(COL.C_OTH_AMT)))
           
      mCArray.Add pData
   Next i
   
'   txtAmount.text = Format_Money(str(dbl_AMT))
'   txtAmountPer.text = Format_Money(str(dbl_PerAmt))
'   txtAmountOpr.text = Format_Money(str(dbl_OprAmt))
'   txtAmountInv.text = Format_Money(str(dbl_InvAmt))
'   txtAmountOth.text = Format_Money(str(dbl_OthAmt))
   txtAmount.text = Format_Money(str$(dbl_AMT), , , False, "0.00")
   txtAmountPer.text = Format_Money(str$(dbl_PerAmt), , , False, "0.00")
   txtAmountOpr.text = Format_Money(str$(dbl_OprAmt), , , False, "0.00")
   txtAmountInv.text = Format_Money(str$(dbl_InvAmt), , , False, "0.00")
   txtAmountOthInv.text = Format_Money(str$(dbl_OthInvAmt), , , False, "0.00")
   txtAmountOth.text = Format_Money(str$(dbl_OthAmt), , , False, "0.00")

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

Private Function SaveData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long

   Dim i As Long

   Dim sBUDGET_YEAR As String
   Dim sRECEIVE_NO As String
   Dim sESTIMATE_ID As String
   Dim sPER_AMT As String
   Dim sOPR_AMT As String
   Dim sINV_AMT As String
   Dim sOth_INV_AMT As String
   Dim sOTH_AMT As String
   'Dim sAPPROVE_DATE As String
   Dim sDOC_NO As String
   Dim sDOC_DATE As String
   Dim sRemark As String
   Dim X As Integer
    
   SaveData = False

   sBUDGET_YEAR = Trim$(txtYear.text)
   sRECEIVE_NO = Trim$(txtName.text)
   If sRECEIVE_NO = FIRST_TIME Then
      sRECEIVE_NO = "0"
   Else
      sRECEIVE_NO = Replace(sRECEIVE_NO, NOT_FIRST_TIME, "")
   End If
   sESTIMATE_ID = gEstimateID
   sPER_AMT = Unformat_Money(Trim$(txtPer.text))
   sOPR_AMT = Unformat_Money(Trim$(txtOpr.text))
   sINV_AMT = Unformat_Money(Trim$(txtInv.text))
   sOth_INV_AMT = Unformat_Money(Trim$(txtOthInv.text))
   sOTH_AMT = Unformat_Money(Trim$(txtOth.text))
   'sAPPROVE_DATE = DateDMY2YMD(mskDate(0).text)
   sDOC_NO = Trim$(txtDocNo.text)
   sDOC_DATE = DateDMY2YMD(mskDate(1).text)
   sRemark = Trim$(txtRemark.text)
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBUDGET_YEAR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RECEIVE_NO", sRECEIVE_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ESTIMATE_ID", sESTIMATE_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PER_AMT", sPER_AMT) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "OPR_AMT", sOPR_AMT) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "INV_AMT", sINV_AMT) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "OTH_INV_AMT", sOth_INV_AMT) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "OTH_AMT", sOTH_AMT) Then GoTo BEFORE_EXIT
   'If Not SASDAddVar(gSaSc, pSASD, "APPROVE_DATE", sAPPROVE_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", sDOC_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_DATE", sDOC_DATE) Then GoTo BEFORE_EXIT
   If sRemark <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "REMARK", sRemark) Then GoTo BEFORE_EXIT
   End If

    For X = 1 To mCArrDetail.ItemCount
          If Not SASDAddVar_Array(gSaSc, pSASD, "EXP_ID", mCArrDetail(X, frmACCS130_1.COL_EXP_ID), X - 1) Then GoTo BEFORE_EXIT
          If Not SASDAddVar_Array(gSaSc, pSASD, "BUDGET_AMT", Unformat_Money(mCArrDetail(X, frmACCS130_1.COL_BUDGET_AMT)), X - 1) Then GoTo BEFORE_EXIT
    Next X
        
      If Not SASDAddVar(gSaSc, pSASD, "DETAIL_COUNT", CStr(mCArrDetail.ItemCount)) Then GoTo BEFORE_EXIT

   If iMode = Add Then
      If Not modUtil.CallService(gSaSc, "A1_InsYearlyBudget", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
      If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
   Else: iMode = edit
      If Not modUtil.CallService(gSaSc, "A1_UpdYearlyBudget", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT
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
   Dim sBUDGET_YEAR As String
   Dim sRECEIVE_NO As String

   DeleteData = False
   
   sBUDGET_YEAR = Trim$(txtYear.text)
   sRECEIVE_NO = Trim$(txtName.text)
   If sRECEIVE_NO = FIRST_TIME Then
      sRECEIVE_NO = "0"
   Else
      sRECEIVE_NO = Replace(sRECEIVE_NO, NOT_FIRST_TIME, "")
   End If

   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBUDGET_YEAR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RECEIVE_NO", sRECEIVE_NO) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "A1_DelYearlyBudget", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT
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


Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCGridEX = Nothing
   Set mCArray = Nothing
   Set frmACCS130 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub grdData_RowColChange(ByVal lastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle

   If Not grdData.row > 0 Then GoTo BEFORE_EXIT
   If Not mCArray.ItemCount > 0 Then GoTo BEFORE_EXIT
   
   mCArrDetail.Clear
   
   txtName.text = mCArray(grdData.row, COL.C_RECEIVE_NAME)
   If mCArray(grdData.row, COL.C_AMT) = "-" Then
      txtAmt.text = "0.00"
   Else
      txtAmt.text = mCArray(grdData.row, COL.C_AMT)
   End If
   If mCArray(grdData.row, COL.C_PER_AMT) = "-" Then
      txtPer.text = "0.00"
   Else
      txtPer.text = mCArray(grdData.row, COL.C_PER_AMT)
   End If
   If mCArray(grdData.row, COL.C_OPR_AMT) = "-" Then
      txtOpr.text = "0.00"
   Else
      txtOpr.text = mCArray(grdData.row, COL.C_OPR_AMT)
   End If
   If mCArray(grdData.row, COL.C_INV_AMT) = "-" Then
      txtInv.text = "0.00"
   Else
      txtInv.text = mCArray(grdData.row, COL.C_INV_AMT)
   End If
   If mCArray(grdData.row, COL.C_OTH_INV_AMT) = "-" Then
      txtOthInv.text = "0.00"
   Else
      txtOthInv.text = mCArray(grdData.row, COL.C_OTH_INV_AMT)
   End If
   If mCArray(grdData.row, COL.C_OTH_AMT) = "-" Then
      txtOth.text = "0.00"
   Else
      txtOth.text = mCArray(grdData.row, COL.C_OTH_AMT)
   End If
   
   'mskDate(0).text = mCArray(grdData.row, COL.C_APPROVE_DATE)
   txtDocNo.text = mCArray(grdData.row, COL.C_DOC_NO)
   mskDate(1).text = mCArray(grdData.row, COL.C_DOC_DATE)
   txtRemark.text = mCArray(grdData.row, COL.C_REMARK)
   txtCreateUser.text = mCArray(grdData.row, COL.C_CREATE_USER)
   txtCreateDate.text = mCArray(grdData.row, COL.C_CREATE_DATETIME)
   txtUpdateUser.text = mCArray(grdData.row, COL.C_UPDATE_USER)
   txtUpdateDate.text = mCArray(grdData.row, COL.C_UPDATE_DATETIME)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_RowColChange")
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

Private Sub txtDocNo_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtDocNo)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtInv_Change()
On Error GoTo ErrHandle

   Dim dbl_AMT As Double
   Dim dbl_Per As Double
   Dim dbl_Opr As Double
   Dim dbl_Inv As Double
   Dim dbl_Oth_Inv As Double
   Dim dbl_Oth As Double
   
   If txtPer.text <> "" Then
      dbl_Per = CDbl(txtPer.text)
   End If
   If txtOpr.text <> "" Then
      dbl_Opr = CDbl(txtOpr.text)
   End If
   If txtInv.text <> "" Then
      dbl_Inv = CDbl(txtInv.text)
   End If
   If txtOthInv.text <> "" Then
      dbl_Oth_Inv = CDbl(txtOthInv.text)
   End If
   If txtOth.text <> "" Then
      dbl_Oth = CDbl(txtOth.text)
   End If
   
   dbl_AMT = dbl_Per + dbl_Opr + dbl_Inv + dbl_Oth_Inv + dbl_Oth
   
   If (txtPer.text <> "" Or txtOpr.text <> "" Or txtInv.text <> "" Or txtOthInv.text <> "" Or txtOth.text <> "") Then
      txtAmt.text = Format_Number(str(dbl_AMT))
   Else
      txtAmt.text = ""
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtInv_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtInv_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtInv)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtInv_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtOpr_Change()
On Error GoTo ErrHandle
   
   Dim dbl_AMT As Double
   Dim dbl_Per As Double
   Dim dbl_Opr As Double
   Dim dbl_Inv As Double
   Dim dbl_Oth_Inv As Double
   Dim dbl_Oth As Double
   
   If txtPer.text <> "" Then
      dbl_Per = CDbl(txtPer.text)
   End If
   If txtOpr.text <> "" Then
      dbl_Opr = CDbl(txtOpr.text)
   End If
   If txtInv.text <> "" Then
      dbl_Inv = CDbl(txtInv.text)
   End If
   If txtOthInv.text <> "" Then
      dbl_Oth_Inv = CDbl(txtOthInv.text)
   End If
   If txtOth.text <> "" Then
      dbl_Oth = CDbl(txtOth.text)
   End If
   
   dbl_AMT = dbl_Per + dbl_Opr + dbl_Inv + dbl_Oth_Inv + dbl_Oth
   
   If (txtPer.text <> "" Or txtOpr.text <> "" Or txtInv.text <> "" Or txtOthInv.text <> "" Or txtOth.text <> "") Then
      txtAmt.text = Format_Number(str(dbl_AMT))
   Else
      txtAmt.text = ""
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtOpr_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtOpr_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtOpr)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtOpr_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPer_Change()
On Error GoTo ErrHandle
   
   Dim dbl_AMT As Double
   Dim dbl_Per As Double
   Dim dbl_Opr As Double
   Dim dbl_Inv As Double
   Dim dbl_OthInv As Double
   Dim dbl_Oth As Double
   
   If txtPer.text <> "" Then
      dbl_Per = CDbl(txtPer.text)
   End If
   If txtOpr.text <> "" Then
      dbl_Opr = CDbl(txtOpr.text)
   End If
   If txtInv.text <> "" Then
      dbl_Inv = CDbl(txtInv.text)
   End If
   If txtOthInv.text <> "" Then
      dbl_OthInv = CDbl(txtOthInv.text)
   End If
   If txtOth.text <> "" Then
      dbl_Oth = CDbl(txtOth.text)
   End If
   
   dbl_AMT = dbl_Per + dbl_Opr + dbl_Inv + dbl_OthInv + dbl_Oth
   
   If (txtPer.text <> "" Or txtOpr.text <> "" Or txtInv.text <> "" Or txtOthInv.text <> "" Or txtOth.text <> "") Then
      txtAmt.text = Format_Number(str(dbl_AMT))
   Else
      txtAmt.text = ""
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPer_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPer_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtPer)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPer_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub txtOthInv_Change()
On Error GoTo ErrHandle
   Dim dbl_AMT As Double
   Dim dbl_Per As Double
   Dim dbl_Opr As Double
   Dim dbl_Inv As Double
   Dim dbl_OthInv As Double
   Dim dbl_Oth As Double
   
   If txtPer.text <> "" Then
      dbl_Per = CDbl(txtPer.text)
   End If
   If txtOpr.text <> "" Then
      dbl_Opr = CDbl(txtOpr.text)
   End If
   If txtInv.text <> "" Then
      dbl_Inv = CDbl(txtInv.text)
   End If
   If txtOthInv.text <> "" Then
      dbl_OthInv = CDbl(txtOthInv.text)
   End If
   If txtOth.text <> "" Then
      dbl_Oth = CDbl(txtOth.text)
   End If
   
   dbl_AMT = dbl_Per + dbl_Opr + dbl_Inv + dbl_OthInv + dbl_Oth
   
   If (txtPer.text <> "" Or txtOpr.text <> "" Or txtInv.text <> "" Or txtOthInv.text <> "" Or txtOth.text <> "") Then
      txtAmt.text = Format_Number(str(dbl_AMT))
   Else
      txtAmt.text = ""
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtOthInv_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtOth_Change()
On Error GoTo ErrHandle
   Dim dbl_AMT As Double
   Dim dbl_Per As Double
   Dim dbl_Opr As Double
   Dim dbl_Inv As Double
   Dim dbl_OthInv As Double
   Dim dbl_Oth As Double
   
   If txtPer.text <> "" Then
      dbl_Per = CDbl(txtPer.text)
   End If
   If txtOpr.text <> "" Then
      dbl_Opr = CDbl(txtOpr.text)
   End If
   If txtInv.text <> "" Then
      dbl_Inv = CDbl(txtInv.text)
   End If
   If txtOthInv.text <> "" Then
      dbl_OthInv = CDbl(txtOthInv.text)
   End If
   If txtOth.text <> "" Then
      dbl_Oth = CDbl(txtOth.text)
   End If
   
   dbl_AMT = dbl_Per + dbl_Opr + dbl_Inv + dbl_OthInv + dbl_Oth
   
   If (txtPer.text <> "" Or txtOpr.text <> "" Or txtInv.text <> "" Or txtOthInv.text <> "" Or txtOth.text <> "") Then
      txtAmt.text = Format_Number(str(dbl_AMT))
   Else
      txtAmt.text = ""
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtOth_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtOth_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtOth)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtOth_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRemark_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtRemark)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRemark_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_Change()
On Error GoTo ErrHandle
   
   iMode = initial
   Call ClearField
   If grdData.Rowcount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
      
      cmdDetailExpense.Enabled = False
   End If
   
   If cmdAdd.Visible Then
      Call SetMode(Me, iMode)
      cmdAdd.Visible = False
      cmdAdd.Enabled = False
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtYear)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_GotFocus")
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

   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   If Len(Trim$(txtYear.text)) <> 4 Then
      If Trim$(txtYear.text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblYear.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      Else
         Call GetResMsg(0, GetMsg(Invalid_Data, lblYear.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      End If
      mLock.UnlockUI
      If txtYear.Visible And txtYear.Enabled Then txtYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If LoadData Then
      iMode = Ready
   Else
      iMode = initial
   End If
   
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)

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

Private Function LoadExpData(sBudgetYear As String, sReceiveNo As String, sEstimateID As String) As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim pData() As String
   Dim i As Long


   Dim cls As clsPipeData

   LoadExpData = False

   mCArrDetail.Clear
    ReDim pData(frmACCS130_1.COL_COUNT) As String
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RECEIVE_NO", sReceiveNo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ESTIMATE_ID", sEstimateID) Then GoTo BEFORE_EXIT
 
   If Not modUtil.CallService(gSaSc, "A1_LstYearlyBudgetD", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode, , , False) Then GoTo BEFORE_EXIT
   
   Rowcount = Val(SASDGetValue(gSaSc, rcode, ROW_COUNT))
   
   Set cls = New clsPipeData
   If Not cls.Init(gSaSc, columnpipe, Rowcount, frmACCS130_1.COL_COUNT, rcode) Then GoTo BEFORE_EXIT
    
   Call cls.SetValue(frmACCS130_1.COL_BUDGET_TYPE, "BUDGET_TYPE")
   Call cls.SetValue(frmACCS130_1.COL_BUDGET_TYPE_NAME, "BUDGET_TYPE_NAME")
   Call cls.SetValue(frmACCS130_1.COL_EXP_ID, "EXP_ID")
   Call cls.SetValue(frmACCS130_1.COL_EXP_NAME, "EXP_NAME")
   Call cls.SetValue(frmACCS130_1.COL_ESTIMATE_AMT, "ESTIMATE_AMT")
   Call cls.SetValue(frmACCS130_1.COL_BUDGET_AMT, "BUDGET_AMT")
   
   For i = 0 To Rowcount - 1
      pData(frmACCS130_1.COL_BUDGET_TYPE) = cls.GetValue(frmACCS130_1.COL_BUDGET_TYPE)
      pData(frmACCS130_1.COL_BUDGET_TYPE_NAME) = cls.GetValue(frmACCS130_1.COL_BUDGET_TYPE_NAME)
      pData(frmACCS130_1.COL_EXP_ID) = cls.GetValue(frmACCS130_1.COL_EXP_ID)
      pData(frmACCS130_1.COL_EXP_NAME) = cls.GetValue(frmACCS130_1.COL_EXP_NAME)
      pData(frmACCS130_1.COL_ESTIMATE_AMT) = Format_Money(cls.GetValue(frmACCS130_1.COL_ESTIMATE_AMT))
      pData(frmACCS130_1.COL_BUDGET_AMT) = Format_Money(cls.GetValue(frmACCS130_1.COL_BUDGET_AMT))
      
      mCArrDetail.Add pData
   Next i
   LoadExpData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadExpData")
   Err.Raise gErrhandler.LastErrNo, "LoadExpData", gErrhandler.LastErrMsg
End Function

Private Function CgrdArrayClone(ByRef fromCgrdArry As CgrdArray, ByRef toCgrdArray As CgrdArray) As Boolean
On Error GoTo ErrHandle
   Dim i As Long
   Dim j As Long
   Dim strArrData() As String
      
   CgrdArrayClone = False

   If Not fromCgrdArry Is Nothing Then
      If toCgrdArray Is Nothing Then
         Set toCgrdArray = New CgrdArray
      End If
      toCgrdArray.Clear
      Call toCgrdArray.Init(fromCgrdArry.ColumnCount)
      If fromCgrdArry.ItemCount > 0 Then
         ReDim strArrData(fromCgrdArry.ColumnCount) As String
      
         For i = 1 To fromCgrdArry.ItemCount
            For j = 0 To fromCgrdArry.ColumnCount - 1
               strArrData(j) = fromCgrdArry.DATA(i, j)
            Next j
            
            toCgrdArray.Add strArrData
         Next i
      End If

      CgrdArrayClone = True
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CgrdArrayClone")
   Err.Raise gErrhandler.LastErrNo, "CgrdArrayClone", gErrhandler.LastErrMsg
End Function

 

Private Function LoadGetEstimate(sBudgetYear As String, sReceiveNo As String, ByVal sYearlyFlag As String, sEstimateID As String) As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim pData() As String
   Dim i As Long
   Dim cls As clsPipeData

   LoadGetEstimate = False

   ReDim pData(frmACCS130_1.COL_COUNT) As String
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If sEstimateID = "" Then
      If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBudgetYear) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "ESTIMATE_NO", sReceiveNo) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "YEARLY_FLAG", sYearlyFlag) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "NOT_IN_OPTION", "1") Then GoTo BEFORE_EXIT
   Else
      
      If Not SASDAddVar(gSaSc, pSASD, "ESTIMATE_ID", sEstimateID) Then GoTo BEFORE_EXIT
   End If
   If Not modUtil.CallService(gSaSc, "A1_LstEstimateExp", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   'If Not SASDShow_Return_Get(gSaSc, rcode, , , False) Then GoTo BEFORE_EXIT
   
   Rowcount = Val(SASDGetValue(gSaSc, rcode, ROW_COUNT))
   If Rowcount <= 0 Then GoTo BEFORE_EXIT
   mCArrDetail.Clear
   Set cls = New clsPipeData
   Call cls.Init(gSaSc, columnpipe, Rowcount, COL.C_COUNT, rcode)
   
   Call cls.SetValue(frmACCS130_1.COL_BUDGET_TYPE_NAME, "BUDGET_TYPE_NAME")
   Call cls.SetValue(frmACCS130_1.COL_EXP_ID, "EXP_ID")
   Call cls.SetValue(frmACCS130_1.COL_EXP_NAME, "EXP_NAME")
   Call cls.SetValue(frmACCS130_1.COL_ESTIMATE_AMT, "ESTIMATE_AMT")
   Call cls.SetValue(frmACCS130_1.COL_BUDGET_TYPE, "BUDGET_TYPE")
   Call cls.SetValue(frmACCS130_1.COL_ESTIMATE_ID, "ESTIMATE_ID")
   
   For i = 0 To Rowcount - 1
      pData(frmACCS130_1.COL_BUDGET_TYPE_NAME) = cls.GetValue(frmACCS130_1.COL_BUDGET_TYPE_NAME)
      pData(frmACCS130_1.COL_EXP_ID) = cls.GetValue(frmACCS130_1.COL_EXP_ID)
      pData(frmACCS130_1.COL_EXP_NAME) = cls.GetValue(frmACCS130_1.COL_EXP_NAME)
      pData(frmACCS130_1.COL_ESTIMATE_AMT) = Format_Money(cls.GetValue(frmACCS130_1.COL_ESTIMATE_AMT))
      pData(frmACCS130_1.COL_BUDGET_AMT) = Format_Money(pData(frmACCS130_1.COL_ESTIMATE_AMT))
      pData(frmACCS130_1.COL_BUDGET_TYPE) = cls.GetValue(frmACCS130_1.COL_BUDGET_TYPE)
      pData(frmACCS130_1.COL_ESTIMATE_ID) = cls.GetValue(frmACCS130_1.COL_ESTIMATE_ID)
      mCArrDetail.Add pData
   Next i

   LoadGetEstimate = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadGetEstimate")
   Err.Raise gErrhandler.LastErrNo, "LoadGetEstimate", gErrhandler.LastErrMsg
End Function
