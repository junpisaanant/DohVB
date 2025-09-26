VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS210 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "บันทึกปรับปรุงยอดการชำระเงินค่าเช่า  [ACCS250]"
   ClientHeight    =   6510
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   12090
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6510
   ScaleWidth      =   12090
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdExit 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10740
      TabIndex        =   52
      Top             =   6060
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9360
      TabIndex        =   51
      Top             =   6060
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6015
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   12075
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         Height          =   615
         Left            =   90
         TabIndex        =   31
         Top             =   3660
         Width           =   11955
         Begin EMS.SmartTextBox txtSendAmt 
            Height          =   315
            Index           =   5
            Left            =   8790
            TabIndex        =   36
            TabStop         =   0   'False
            Top             =   180
            Width           =   1365
            _extentx        =   2408
            _extenty        =   556
            backcolor       =   0
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0
            maxlength       =   0
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS210.frx":0000
            textfont        =   "frmACCS210.frx":002C
            alignment       =   1
            alignment       =   1
         End
         Begin EMS.SmartTextBox txtSendAmt 
            Height          =   315
            Index           =   4
            Left            =   7380
            TabIndex        =   37
            TabStop         =   0   'False
            Top             =   180
            Width           =   1365
            _extentx        =   2408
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
            textfont        =   "frmACCS210.frx":0058
            textfont        =   "frmACCS210.frx":0084
            alignment       =   1
            alignment       =   1
         End
         Begin EMS.SmartTextBox txtSendAmt 
            Height          =   315
            Index           =   3
            Left            =   5970
            TabIndex        =   38
            TabStop         =   0   'False
            Top             =   180
            Width           =   1365
            _extentx        =   2408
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
            textfont        =   "frmACCS210.frx":00B0
            textfont        =   "frmACCS210.frx":00DC
            alignment       =   1
            alignment       =   1
         End
         Begin EMS.SmartTextBox txtSendAmt 
            Height          =   315
            Index           =   2
            Left            =   4560
            TabIndex        =   39
            TabStop         =   0   'False
            Top             =   180
            Width           =   1365
            _extentx        =   2408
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
            textfont        =   "frmACCS210.frx":0108
            textfont        =   "frmACCS210.frx":0134
            alignment       =   1
            alignment       =   1
         End
         Begin EMS.SmartTextBox txtSendAmt 
            Height          =   315
            Index           =   1
            Left            =   3150
            TabIndex        =   40
            TabStop         =   0   'False
            Top             =   180
            Width           =   1365
            _extentx        =   2408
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
            textfont        =   "frmACCS210.frx":0160
            textfont        =   "frmACCS210.frx":018C
            alignment       =   1
            alignment       =   1
         End
         Begin EMS.SmartTextBox txtSendAmt 
            Height          =   315
            Index           =   0
            Left            =   1740
            TabIndex        =   41
            TabStop         =   0   'False
            Top             =   180
            Width           =   1365
            _extentx        =   2408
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
            textfont        =   "frmACCS210.frx":01B8
            textfont        =   "frmACCS210.frx":01E4
            alignment       =   1
            alignment       =   1
         End
         Begin EMS.SmartTextBox txtSendAmt 
            Height          =   315
            Index           =   6
            Left            =   10185
            TabIndex        =   43
            TabStop         =   0   'False
            Top             =   180
            Width           =   1545
            _extentx        =   2725
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0
            maxlength       =   0
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS210.frx":0210
            textfont        =   "frmACCS210.frx":023C
            alignment       =   1
            alignment       =   1
         End
         Begin VB.Label Label27 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "จำนวนเงินที่ชำระ"
            Height          =   195
            Left            =   450
            TabIndex        =   42
            Top             =   240
            Width           =   1215
         End
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00E8EFE0&
         Height          =   1095
         Left            =   90
         TabIndex        =   24
         Top             =   4260
         Width           =   11955
         Begin VB.CommandButton cmdEditDetail 
            Caption         =   "แก้ไขรายการ"
            Height          =   375
            Left            =   10260
            TabIndex        =   53
            Top             =   570
            Width           =   1485
         End
         Begin EMS.SmartTextBox txtAdjAmt 
            Height          =   315
            Index           =   5
            Left            =   8760
            TabIndex        =   44
            Top             =   180
            Width           =   1365
            _extentx        =   2408
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            maxlength       =   0
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS210.frx":0268
            textfont        =   "frmACCS210.frx":0294
            alignment       =   1
            alignment       =   1
         End
         Begin EMS.SmartTextBox txtAdjAmt 
            Height          =   315
            Index           =   4
            Left            =   7350
            TabIndex        =   45
            Top             =   180
            Width           =   1365
            _extentx        =   2408
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS210.frx":02C0
            textfont        =   "frmACCS210.frx":02EC
            alignment       =   1
            alignment       =   1
         End
         Begin EMS.SmartTextBox txtAdjAmt 
            Height          =   315
            Index           =   3
            Left            =   5940
            TabIndex        =   46
            Top             =   180
            Width           =   1365
            _extentx        =   2408
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS210.frx":0318
            textfont        =   "frmACCS210.frx":0344
            alignment       =   1
            alignment       =   1
         End
         Begin EMS.SmartTextBox txtAdjAmt 
            Height          =   315
            Index           =   2
            Left            =   4530
            TabIndex        =   47
            Top             =   180
            Width           =   1365
            _extentx        =   2408
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS210.frx":0370
            textfont        =   "frmACCS210.frx":039C
            alignment       =   1
            alignment       =   1
         End
         Begin EMS.SmartTextBox txtAdjAmt 
            Height          =   315
            Index           =   1
            Left            =   3120
            TabIndex        =   48
            Top             =   180
            Width           =   1365
            _extentx        =   2408
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS210.frx":03C8
            textfont        =   "frmACCS210.frx":03F4
            alignment       =   1
            alignment       =   1
         End
         Begin EMS.SmartTextBox txtAdjAmt 
            Height          =   315
            Index           =   0
            Left            =   1710
            TabIndex        =   49
            Top             =   180
            Width           =   1365
            _extentx        =   2408
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS210.frx":0420
            textfont        =   "frmACCS210.frx":044C
            alignment       =   1
            alignment       =   1
         End
         Begin EMS.SmartTextBox txtAdjAmt 
            Height          =   315
            Index           =   6
            Left            =   10155
            TabIndex        =   50
            TabStop         =   0   'False
            Top             =   180
            Width           =   1575
            _extentx        =   2778
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   12582912
            enabled         =   0
            maxlength       =   0
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS210.frx":0478
            textfont        =   "frmACCS210.frx":04A4
            alignment       =   1
            alignment       =   1
         End
         Begin VB.Label Label20 
            AutoSize        =   -1  'True
            BackColor       =   &H80000013&
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวนเงินที่ปรับปรุง"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   195
            TabIndex        =   30
            Top             =   240
            Width           =   1440
         End
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H00FFFFFF&
         Caption         =   "รายละเอียดค่าเช่า"
         Height          =   1635
         Left            =   90
         TabIndex        =   1
         Top             =   2025
         Width           =   11955
         Begin EMS.SmartTextBox txtDiffAmt 
            Height          =   315
            Index           =   5
            Left            =   8805
            TabIndex        =   23
            TabStop         =   0   'False
            Top             =   1200
            Width           =   1365
            _extentx        =   2408
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0
            maxlength       =   0
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS210.frx":04D0
            textfont        =   "frmACCS210.frx":04FC
            alignment       =   1
            alignment       =   1
         End
         Begin EMS.SmartTextBox txtDiffAmt 
            Height          =   315
            Index           =   4
            Left            =   7395
            TabIndex        =   22
            TabStop         =   0   'False
            Top             =   1200
            Width           =   1365
            _extentx        =   2408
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
            textfont        =   "frmACCS210.frx":0528
            textfont        =   "frmACCS210.frx":0554
            alignment       =   1
            alignment       =   1
         End
         Begin EMS.SmartTextBox txtDiffAmt 
            Height          =   315
            Index           =   3
            Left            =   5985
            TabIndex        =   21
            TabStop         =   0   'False
            Top             =   1200
            Width           =   1365
            _extentx        =   2408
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
            textfont        =   "frmACCS210.frx":0580
            textfont        =   "frmACCS210.frx":05AC
            alignment       =   1
            alignment       =   1
         End
         Begin EMS.SmartTextBox txtDiffAmt 
            Height          =   315
            Index           =   2
            Left            =   4575
            TabIndex        =   20
            TabStop         =   0   'False
            Top             =   1200
            Width           =   1365
            _extentx        =   2408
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
            textfont        =   "frmACCS210.frx":05D8
            textfont        =   "frmACCS210.frx":0604
            alignment       =   1
            alignment       =   1
         End
         Begin EMS.SmartTextBox txtDiffAmt 
            Height          =   315
            Index           =   1
            Left            =   3165
            TabIndex        =   19
            TabStop         =   0   'False
            Top             =   1200
            Width           =   1365
            _extentx        =   2408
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
            textfont        =   "frmACCS210.frx":0630
            textfont        =   "frmACCS210.frx":065C
            alignment       =   1
            alignment       =   1
         End
         Begin EMS.SmartTextBox txtDiffAmt 
            Height          =   315
            Index           =   0
            Left            =   1755
            TabIndex        =   18
            TabStop         =   0   'False
            Top             =   1200
            Width           =   1365
            _extentx        =   2408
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
            textfont        =   "frmACCS210.frx":0688
            textfont        =   "frmACCS210.frx":06B4
            alignment       =   1
            alignment       =   1
         End
         Begin EMS.SmartTextBox txtCorrectAmt 
            Height          =   315
            Index           =   5
            Left            =   8805
            TabIndex        =   16
            TabStop         =   0   'False
            Top             =   840
            Width           =   1365
            _extentx        =   2408
            _extenty        =   556
            backcolor       =   0
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0
            maxlength       =   0
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS210.frx":06E0
            textfont        =   "frmACCS210.frx":070C
            alignment       =   1
            alignment       =   1
         End
         Begin EMS.SmartTextBox txtCorrectAmt 
            Height          =   315
            Index           =   4
            Left            =   7395
            TabIndex        =   15
            TabStop         =   0   'False
            Top             =   840
            Width           =   1365
            _extentx        =   2408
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
            textfont        =   "frmACCS210.frx":0738
            textfont        =   "frmACCS210.frx":0764
            alignment       =   1
            alignment       =   1
         End
         Begin EMS.SmartTextBox txtCorrectAmt 
            Height          =   315
            Index           =   3
            Left            =   5985
            TabIndex        =   14
            TabStop         =   0   'False
            Top             =   840
            Width           =   1365
            _extentx        =   2408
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
            textfont        =   "frmACCS210.frx":0790
            textfont        =   "frmACCS210.frx":07BC
            alignment       =   1
            alignment       =   1
         End
         Begin EMS.SmartTextBox txtCorrectAmt 
            Height          =   315
            Index           =   2
            Left            =   4575
            TabIndex        =   13
            TabStop         =   0   'False
            Top             =   840
            Width           =   1365
            _extentx        =   2408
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
            textfont        =   "frmACCS210.frx":07E8
            textfont        =   "frmACCS210.frx":0814
            alignment       =   1
            alignment       =   1
         End
         Begin EMS.SmartTextBox txtCorrectAmt 
            Height          =   315
            Index           =   1
            Left            =   3165
            TabIndex        =   12
            TabStop         =   0   'False
            Top             =   840
            Width           =   1365
            _extentx        =   2408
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
            textfont        =   "frmACCS210.frx":0840
            textfont        =   "frmACCS210.frx":086C
            alignment       =   1
            alignment       =   1
         End
         Begin EMS.SmartTextBox txtCorrectAmt 
            Height          =   315
            Index           =   0
            Left            =   1755
            TabIndex        =   11
            TabStop         =   0   'False
            Top             =   840
            Width           =   1365
            _extentx        =   2408
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0
            maxlength       =   0
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS210.frx":0898
            textfont        =   "frmACCS210.frx":08C4
            alignment       =   1
            alignment       =   1
         End
         Begin EMS.SmartTextBox txtInvAmt 
            Height          =   315
            Index           =   5
            Left            =   8805
            TabIndex        =   9
            TabStop         =   0   'False
            Top             =   480
            Width           =   1365
            _extentx        =   2408
            _extenty        =   556
            backcolor       =   0
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0
            maxlength       =   0
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS210.frx":08F0
            textfont        =   "frmACCS210.frx":091C
            alignment       =   1
            alignment       =   1
         End
         Begin EMS.SmartTextBox txtInvAmt 
            Height          =   315
            Index           =   4
            Left            =   7395
            TabIndex        =   8
            TabStop         =   0   'False
            Top             =   480
            Width           =   1365
            _extentx        =   2408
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
            textfont        =   "frmACCS210.frx":0948
            textfont        =   "frmACCS210.frx":0974
            alignment       =   1
            alignment       =   1
         End
         Begin EMS.SmartTextBox txtInvAmt 
            Height          =   315
            Index           =   3
            Left            =   5985
            TabIndex        =   7
            TabStop         =   0   'False
            Top             =   480
            Width           =   1365
            _extentx        =   2408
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
            textfont        =   "frmACCS210.frx":09A0
            textfont        =   "frmACCS210.frx":09CC
            alignment       =   1
            alignment       =   1
         End
         Begin EMS.SmartTextBox txtInvAmt 
            Height          =   315
            Index           =   2
            Left            =   4575
            TabIndex        =   6
            TabStop         =   0   'False
            Top             =   480
            Width           =   1365
            _extentx        =   2408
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
            textfont        =   "frmACCS210.frx":09F8
            textfont        =   "frmACCS210.frx":0A24
            alignment       =   1
            alignment       =   1
         End
         Begin EMS.SmartTextBox txtInvAmt 
            Height          =   315
            Index           =   1
            Left            =   3165
            TabIndex        =   5
            TabStop         =   0   'False
            Top             =   480
            Width           =   1365
            _extentx        =   2408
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
            textfont        =   "frmACCS210.frx":0A50
            textfont        =   "frmACCS210.frx":0A7C
            alignment       =   1
            alignment       =   1
         End
         Begin EMS.SmartTextBox txtInvAmt 
            Height          =   315
            Index           =   0
            Left            =   1755
            TabIndex        =   3
            TabStop         =   0   'False
            Top             =   480
            Width           =   1365
            _extentx        =   2408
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
            textfont        =   "frmACCS210.frx":0AA8
            textfont        =   "frmACCS210.frx":0AD4
            alignment       =   1
            alignment       =   1
         End
         Begin EMS.SmartTextBox txtDiffAmt 
            Height          =   315
            Index           =   6
            Left            =   10200
            TabIndex        =   32
            TabStop         =   0   'False
            Top             =   1200
            Width           =   1545
            _extentx        =   2725
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0
            maxlength       =   0
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS210.frx":0B00
            textfont        =   "frmACCS210.frx":0B2C
            alignment       =   1
            alignment       =   1
         End
         Begin EMS.SmartTextBox txtCorrectAmt 
            Height          =   315
            Index           =   6
            Left            =   10200
            TabIndex        =   33
            TabStop         =   0   'False
            Top             =   840
            Width           =   1545
            _extentx        =   2725
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0
            maxlength       =   0
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS210.frx":0B58
            textfont        =   "frmACCS210.frx":0B84
            alignment       =   1
            alignment       =   1
         End
         Begin EMS.SmartTextBox txtInvAmt 
            Height          =   315
            Index           =   6
            Left            =   10200
            TabIndex        =   34
            TabStop         =   0   'False
            Top             =   480
            Width           =   1545
            _extentx        =   2725
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0
            maxlength       =   0
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS210.frx":0BB0
            textfont        =   "frmACCS210.frx":0BDC
            alignment       =   1
            alignment       =   1
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "รวมเงิน"
            Height          =   195
            Left            =   10725
            TabIndex        =   35
            Top             =   210
            Width           =   555
         End
         Begin VB.Label Label15 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "VAT"
            Height          =   195
            Left            =   9315
            TabIndex        =   29
            Top             =   210
            Width           =   345
         End
         Begin VB.Label Label14 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "รหัสงาน O"
            Height          =   195
            Left            =   7710
            TabIndex        =   28
            Top             =   210
            Width           =   720
         End
         Begin VB.Label Label13 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "รหัสงาน S"
            Height          =   195
            Left            =   6315
            TabIndex        =   27
            Top             =   210
            Width           =   705
         End
         Begin VB.Label Label11 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "รหัสงาน C"
            Height          =   195
            Left            =   4905
            TabIndex        =   26
            Top             =   210
            Width           =   705
         End
         Begin VB.Label Label10 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "รหัสงาน V"
            Height          =   195
            Left            =   3480
            TabIndex        =   25
            Top             =   210
            Width           =   735
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ผลต่าง"
            Height          =   195
            Left            =   1245
            TabIndex        =   17
            Top             =   1260
            Width           =   450
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ค่าเช่าที่ถูกต้อง"
            Height          =   195
            Left            =   675
            TabIndex        =   10
            Top             =   900
            Width           =   1020
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "รหัสงาน W"
            Height          =   195
            Left            =   2055
            TabIndex        =   4
            Top             =   210
            Width           =   765
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ค่าเช่าเดิม"
            Height          =   195
            Left            =   975
            TabIndex        =   2
            Top             =   540
            Width           =   720
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   1905
         Left            =   60
         TabIndex        =   54
         Top             =   60
         Width           =   11955
         _ExtentX        =   21087
         _ExtentY        =   3360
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
         FormatStyle(1)  =   "frmACCS210.frx":0C08
         FormatStyle(2)  =   "frmACCS210.frx":0CE8
         FormatStyle(3)  =   "frmACCS210.frx":0E44
         FormatStyle(4)  =   "frmACCS210.frx":0EF4
         FormatStyle(5)  =   "frmACCS210.frx":0FA8
         FormatStyle(6)  =   "frmACCS210.frx":1080
         FormatStyle(7)  =   "frmACCS210.frx":1138
         ImageCount      =   0
         PrinterProperties=   "frmACCS210.frx":1158
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "ต้องไปแก้ไขที่หน้าจอการ mapping"
         Height          =   225
         Left            =   990
         TabIndex        =   57
         Top             =   5700
         Width           =   10995
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "การปรับปรุงยอดการชำระเงินค่าเช่าในหน้าจอนี้ จะปรับปรุงเฉพาะยอดที่มีการชำระแบบอ้างอิงใบแจ้งหนี้เท่านั้น หากเป็นยอดจากการ Mapping"
         Height          =   225
         Left            =   990
         TabIndex        =   56
         Top             =   5430
         Width           =   11025
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเหตุ"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   700
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   120
         TabIndex        =   55
         Top             =   5430
         Width           =   765
      End
   End
End
Attribute VB_Name = "frmACCS210"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmACCS210"
Private Const SCREEN_ID = "ACCS210"
Private Const TITLE_NAME = "บันทึกปรับปรุงยอดการชำระค่าเช่า"
Private Enum COL_DT
C_REF_DOC_NO
C_REF_SK_NO
C_REF_SK_DATE
'รหัส W
C_INV_W_AMT
C_CORRECT_W_AMT
C_DIF_W_AMT
C_W_PAY_AMT
C_NEW_W_PAY_AMT
'รหัส V
C_INV_V_AMT
C_CORRECT_V_AMT
C_DIF_V_AMT
C_V_PAY_AMT
C_NEW_V_PAY_AMT
'รหัส C
C_INV_C_AMT
C_CORRECT_C_AMT
C_DIF_C_AMT
C_C_PAY_AMT
C_NEW_C_PAY_AMT
'รหัส O
C_INV_O_AMT
C_CORRECT_O_AMT
C_DIF_O_AMT
C_O_PAY_AMT
C_NEW_O_PAY_AMT
'รหัส S
C_INV_S_AMT
C_CORRECT_S_AMT
C_DIF_S_AMT
C_S_PAY_AMT
C_NEW_S_PAY_AMT
'ภาษีมูลค่าเพิ่ม
C_INV_VAT_AMT
C_CORRECT_VAT_AMT
C_DIF_VAT_AMT
C_VAT_PAY_AMT
C_NEW_VAT_PAY_AMT
'รวมทั้งสิ้น
C_TOT_INV_AMT
C_TOT_CORRECT_AMT
C_TOT_DIF_AMT
C_TOT_PAY_AMT
C_TOT_NEW_PAY_AMT
c_REF_INV_ID
c_REF_DCC_ID
C_COUNT
End Enum

Private Enum COL
   w = 0
   v
   c
   s
   O
   VAT
   total
End Enum
Private mColName() As String
Private m_nLockFilling As Long
Private mLock As ClsLockUI
Private mDccID As String
Private mSave As Boolean
Private mBudgetYear As String
Private mCGridEX As CGridEX
Private mCArray As CgrdArray

Public Property Get pSaved() As Boolean
   pSaved = mSave
End Property

Public Property Let pBudgetYear(sVal As String)
   mBudgetYear = sVal
End Property

Public Property Let pDccId(sVal As String)
   mDccID = sVal
End Property

Private Sub CalculateTotal(ByVal isUpdate As Boolean)
On Error GoTo ErrHandle
Dim iloop As Long
Dim jloop As Long
Dim dblTotal(COL_DT.C_COUNT) As Double
Dim pData(COL_DT.C_COUNT) As String

   For iloop = 1 To mCArray.ItemCount - IIf(isUpdate, 1, 0) ' ไม่รวม "รายการรวม"
      For jloop = C_INV_W_AMT To C_TOT_NEW_PAY_AMT
         dblTotal(jloop) = dblTotal(jloop) + val(Unformat_Money(mCArray(iloop, jloop)))
      Next jloop
   Next iloop
   
   For jloop = C_INV_W_AMT To C_TOT_NEW_PAY_AMT
      pData(jloop) = Format_Money(CStr(dblTotal(jloop)))
   Next jloop
   
   If isUpdate Then
      Call mCArray.Remove(mCArray.ItemCount)
   End If
   
   pData(COL_DT.C_REF_SK_DATE) = "รวมทั้งสิ้น"
   
   Call mCArray.Add(pData)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CalculateTotal")
   err.Raise gErrhandler.LastErrNo, "CalculateTotal", gErrhandler.LastErrMsg
End Sub

Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub cmdEditDetail_Click()
On Error GoTo ErrHandle
   
   If Not EditDetail Then GoTo BEFORE_EXIT

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEditDetail_Click")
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
   
'   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not A2_InsAdjRentReceipt Then GoTo BEFORE_EXIT
   mSave = True
   Me.Hide
   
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

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New ClsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Me.Caption = TITLE_NAME & " [ " & SCREEN_ID & " ] "
   Call InitForm_Style(Me, True, True)
   Call initGrid
   Call SetUI
   Call A2_LstAdjRentReceipt
   
   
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

Private Sub SetUI()
On Error GoTo ErrHandle
   Dim i As Integer
   Dim Index As Integer

   For Index = COL.w To COL.total
      Call SetSmartTextBoxProperty(txtInvAmt(Index), i, True, eCurrency)
   Next Index
   For Index = COL.w To COL.total
      Call SetSmartTextBoxProperty(txtCorrectAmt(Index), i, True, eCurrency)
       txtCorrectAmt(Index).DisableForeColor = &HFF0000
   Next Index
   For Index = COL.w To COL.total
      Call SetSmartTextBoxProperty(txtDiffAmt(Index), i, True, eCurrency)
   Next Index
   For Index = COL.w To COL.total
      Call SetSmartTextBoxProperty(txtSendAmt(Index), i, True, eCurrency)
   Next Index
   For Index = COL.w To COL.total
      Call SetSmartTextBoxProperty(txtAdjAmt(Index), i, Index = COL.total, eCurrency)
   Next Index
   Call SetCtrlProperty(cmdSave, i)
   Call SetCtrlProperty(cmdExit, i)

   ReDim mColName(0 To COL.total) As String

   mColName(COL.w) = "W"
   mColName(COL.v) = "V"
   mColName(COL.c) = "C"
   mColName(COL.O) = "O"
   mColName(COL.s) = "S"
   mColName(COL.VAT) = "VAT"
   mColName(COL.total) = "TOT"


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetUI")
   err.Raise gErrhandler.LastErrNo, "SetUI", gErrhandler.LastErrMsg
End Sub

Private Sub OnTxtAmtChange()
On Error GoTo ErrHandle
   Call LockFilling
   Dim Index As Integer
   Dim total As Double
   total = 0
   For Index = COL.w To COL.total - 1
     total = total + StrToDbl(txtAdjAmt(Index).Text)
   Next Index
   
   txtAdjAmt(COL.total).Text = Format_Money(CStr(total))
   
BEFORE_EXIT:
   Call UnLockFilling
   Exit Sub
ErrHandle:
   Call UnLockFilling
   Call gErrhandler.LogError(MODULE_NAME, "OnTxtAmtChange")
   err.Raise gErrhandler.LastErrNo, "OnTxtAmtChange", gErrhandler.LastErrMsg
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

Private Sub grdData_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle

   If grdData.row = grdData.ItemCount Then
      grdData.row = LastRow
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_SelectionChange()
On Error GoTo ErrHandle

   If Not grdData.row > 0 Then GoTo BEFORE_EXIT
   If Not mCArray.ItemCount > 0 Then GoTo BEFORE_EXIT
   '===   ค่าเช่าเดิม   ===
   txtInvAmt(COL.w).Text = mCArray(grdData.row, COL_DT.C_INV_W_AMT)
   txtInvAmt(COL.c).Text = mCArray(grdData.row, COL_DT.C_INV_C_AMT)
   txtInvAmt(COL.v).Text = mCArray(grdData.row, COL_DT.C_INV_V_AMT)
   txtInvAmt(COL.O).Text = mCArray(grdData.row, COL_DT.C_INV_O_AMT)
   txtInvAmt(COL.s).Text = mCArray(grdData.row, COL_DT.C_INV_S_AMT)
   txtInvAmt(COL.VAT).Text = mCArray(grdData.row, COL_DT.C_INV_VAT_AMT)
   txtInvAmt(COL.total).Text = mCArray(grdData.row, COL_DT.C_TOT_INV_AMT)
   '=== ค่าเช่าที่ถูกต้อง ===
   txtCorrectAmt(COL.w).Text = mCArray(grdData.row, COL_DT.C_CORRECT_W_AMT)
   txtCorrectAmt(COL.c).Text = mCArray(grdData.row, COL_DT.C_CORRECT_C_AMT)
   txtCorrectAmt(COL.v).Text = mCArray(grdData.row, COL_DT.C_CORRECT_V_AMT)
   txtCorrectAmt(COL.O).Text = mCArray(grdData.row, COL_DT.C_CORRECT_O_AMT)
   txtCorrectAmt(COL.s).Text = mCArray(grdData.row, COL_DT.C_CORRECT_S_AMT)
   txtCorrectAmt(COL.VAT).Text = mCArray(grdData.row, COL_DT.C_CORRECT_VAT_AMT)
   txtCorrectAmt(COL.total).Text = mCArray(grdData.row, COL_DT.C_TOT_CORRECT_AMT)
   '=== ผลต่าง ===
   txtDiffAmt(COL.w).Text = mCArray(grdData.row, COL_DT.C_DIF_W_AMT)
   txtDiffAmt(COL.c).Text = mCArray(grdData.row, COL_DT.C_DIF_C_AMT)
   txtDiffAmt(COL.v).Text = mCArray(grdData.row, COL_DT.C_DIF_V_AMT)
   txtDiffAmt(COL.O).Text = mCArray(grdData.row, COL_DT.C_DIF_O_AMT)
   txtDiffAmt(COL.s).Text = mCArray(grdData.row, COL_DT.C_DIF_S_AMT)
   txtDiffAmt(COL.VAT).Text = mCArray(grdData.row, COL_DT.C_DIF_VAT_AMT)
   txtDiffAmt(COL.total).Text = mCArray(grdData.row, COL_DT.C_TOT_DIF_AMT)
   '=== จำนวนเงินที่ชำระ ===
   txtSendAmt(COL.w).Text = mCArray(grdData.row, COL_DT.C_W_PAY_AMT)
   txtSendAmt(COL.v).Text = mCArray(grdData.row, COL_DT.C_V_PAY_AMT)
   txtSendAmt(COL.c).Text = mCArray(grdData.row, COL_DT.C_C_PAY_AMT)
   txtSendAmt(COL.O).Text = mCArray(grdData.row, COL_DT.C_O_PAY_AMT)
   txtSendAmt(COL.s).Text = mCArray(grdData.row, COL_DT.C_S_PAY_AMT)
   txtSendAmt(COL.VAT).Text = mCArray(grdData.row, COL_DT.C_VAT_PAY_AMT)
   txtSendAmt(COL.total).Text = mCArray(grdData.row, COL_DT.C_TOT_PAY_AMT)
   '=== จำนวนเงินที่ปรับปรุง ===
   txtAdjAmt(COL.w).Text = mCArray(grdData.row, COL_DT.C_NEW_W_PAY_AMT)
   txtAdjAmt(COL.v).Text = mCArray(grdData.row, COL_DT.C_NEW_V_PAY_AMT)
   txtAdjAmt(COL.c).Text = mCArray(grdData.row, COL_DT.C_NEW_C_PAY_AMT)
   txtAdjAmt(COL.O).Text = mCArray(grdData.row, COL_DT.C_NEW_O_PAY_AMT)
   txtAdjAmt(COL.s).Text = mCArray(grdData.row, COL_DT.C_NEW_S_PAY_AMT)
   txtAdjAmt(COL.VAT).Text = mCArray(grdData.row, COL_DT.C_NEW_VAT_PAY_AMT)
   txtAdjAmt(COL.total).Text = mCArray(grdData.row, COL_DT.C_TOT_NEW_PAY_AMT)
   
   If val(Unformat_Money(mCArray(grdData.row, COL_DT.C_TOT_PAY_AMT))) <> 0 Then
      cmdEditDetail.Enabled = True
   Else
      cmdEditDetail.Enabled = False
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_SelectionChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAdjAmt_Change(Index As Integer)
On Error GoTo ErrHandle
   If IsFilling Then GoTo BEFORE_EXIT
   
   Call OnTxtAmtChange
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAdjAmt_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function IsFilling() As Boolean
   IsFilling = (m_nLockFilling > 0)
End Function

Private Sub LockFilling()
   m_nLockFilling = m_nLockFilling + 1
End Sub

Private Sub UnLockFilling()
   m_nLockFilling = m_nLockFilling - 1
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
   
   Dim i As Long
        
   If StrToDbl(txtAdjAmt(COL.total).Text) <> StrToDbl(txtSendAmt(COL.total).Text) Then
      Call GetResMsg(0, "จำนวนเงินที่ปรับปรุง (เงินรวม) ต้องมีค่าเท่ากับ จำนวนเงินที่นำส่ง ( รวมนำส่งทั้งสิ้น )", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      
      For i = 0 To COL.total - 1
         If ChkSetFocus(txtAdjAmt(i)) Then
            txtAdjAmt(i).SetFocus
            Exit For
         End If
      Next i
   
      GoTo BEFORE_EXIT
   End If
   
   ValidateData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function A2_InsAdjRentReceipt() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim row As Long
   Dim i As Long
   Dim refInvId As String
   Dim refDccId As String
   Dim adjW As String
   Dim adjV As String
   Dim adjC As String
   Dim adjO As String
   Dim adjS As String
   Dim adjVat As String
   Dim adjTotal As String
   Dim invW As String
   Dim invC As String
   Dim invV As String
   Dim invO As String
   Dim invS As String
   Dim invVat As String
   Dim invTotal As String
   
   row = mCArray.ItemCount
   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DCC_ID", mDccID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TOTAL_ADJ_AMT", Unformat_Money(mCArray(row, COL_DT.C_TOT_NEW_PAY_AMT))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REC_COUNT", mCArray.ItemCount - 1) Then GoTo BEFORE_EXIT
   
   For i = 1 To mCArray.ItemCount
      refInvId = refInvId & mCArray(i, COL_DT.c_REF_INV_ID) & "|"
      refDccId = refDccId & mCArray(i, COL_DT.c_REF_DCC_ID) & "|"
      adjW = adjW & Unformat_Money(mCArray(i, COL_DT.C_NEW_W_PAY_AMT)) & "|"
      adjV = adjV & Unformat_Money(mCArray(i, COL_DT.C_NEW_V_PAY_AMT)) & "|"
      adjC = adjC & Unformat_Money(mCArray(i, COL_DT.C_NEW_C_PAY_AMT)) & "|"
      adjO = adjO & Unformat_Money(mCArray(i, COL_DT.C_NEW_O_PAY_AMT)) & "|"
      adjS = adjS & Unformat_Money(mCArray(i, COL_DT.C_NEW_S_PAY_AMT)) & "|"
      adjVat = adjVat & Unformat_Money(mCArray(i, COL_DT.C_NEW_VAT_PAY_AMT)) & "|"
      adjTotal = adjTotal & Unformat_Money(mCArray(i, COL_DT.C_TOT_NEW_PAY_AMT)) & "|"
      
      invW = invW & Unformat_Money(mCArray(i, COL_DT.C_CORRECT_W_AMT)) & "|"
      invV = invV & Unformat_Money(mCArray(i, COL_DT.C_CORRECT_V_AMT)) & "|"
      invC = invC & Unformat_Money(mCArray(i, COL_DT.C_CORRECT_C_AMT)) & "|"
      invO = invO & Unformat_Money(mCArray(i, COL_DT.C_CORRECT_O_AMT)) & "|"
      invS = invS & Unformat_Money(mCArray(i, COL_DT.C_CORRECT_S_AMT)) & "|"
      invVat = invVat & Unformat_Money(mCArray(i, COL_DT.C_CORRECT_VAT_AMT)) & "|"
      invTotal = invTotal & Unformat_Money(mCArray(i, COL_DT.C_TOT_CORRECT_AMT)) & "|"
   Next i
   
   If Not SASDAddVar(gSaSc, pSASD, "REF_INV_ID", refInvId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REF_DCC_ID", refDccId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ADJ_W_PAY_AMT", adjW) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ADJ_V_PAY_AMT", adjV) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ADJ_C_PAY_AMT", adjC) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ADJ_O_PAY_AMT", adjO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ADJ_S_PAY_AMT", adjS) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ADJ_VAT_PAY_AMT", adjVat) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ADJ_TOTAL", adjTotal) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "W_INV_AMT", invW) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "V_INV_AMT", invV) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "C_INV_AMT", invC) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "O_INV_AMT", invO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "S_INV_AMT", invS) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "VAT_INV_AMT", invVat) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TOT_INV_AMT", invTotal) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "A2_InsAdjRentReceipt", pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
      
   A2_InsAdjRentReceipt = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_InsAdjRentReceipt")
   err.Raise gErrhandler.LastErrNo, "A2_InsAdjRentReceipt", gErrhandler.LastErrMsg
End Function

Private Function A2_LstAdjRentReceipt() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim RowCount As Long
   Dim rcode As Long
   Dim sData As String
   Dim i As Long
   Dim cls As clsPipeData
   Dim pData() As String
   
   A2_LstAdjRentReceipt = False
   
   mCArray.Clear
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DCC_ID", mDccID) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A2_LstAdjRentReceipt", pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   RowCount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))
   Set cls = New clsPipeData
   Call cls.Init(gSaSc, ColumnPipe, RowCount, COL_DT.C_COUNT, rcode)
   Call cls.SetValue(COL_DT.C_REF_DOC_NO, "REF_DOC_NO")
   Call cls.SetValue(COL_DT.C_REF_SK_NO, "REF_SK_NO")
   Call cls.SetValue(COL_DT.C_REF_SK_DATE, "REF_SK_DATE")
   Call cls.SetValue(COL_DT.C_INV_W_AMT, "INV_W_AMT")
   Call cls.SetValue(COL_DT.C_CORRECT_W_AMT, "CORRECT_W_AMT")
   Call cls.SetValue(COL_DT.C_DIF_W_AMT, "DIF_W_AMT")
   Call cls.SetValue(COL_DT.C_W_PAY_AMT, "W_PAY_AMT")
   Call cls.SetValue(COL_DT.C_NEW_W_PAY_AMT, "NEW_W_PAY_AMT")
   Call cls.SetValue(COL_DT.C_INV_V_AMT, "INV_V_AMT")
   Call cls.SetValue(COL_DT.C_CORRECT_V_AMT, "CORRECT_V_AMT")
   Call cls.SetValue(COL_DT.C_DIF_V_AMT, "DIF_V_AMT")
   Call cls.SetValue(COL_DT.C_V_PAY_AMT, "V_PAY_AMT")
   Call cls.SetValue(COL_DT.C_NEW_V_PAY_AMT, "NEW_V_PAY_AMT")
   Call cls.SetValue(COL_DT.C_INV_C_AMT, "INV_C_AMT")
   Call cls.SetValue(COL_DT.C_CORRECT_C_AMT, "CORRECT_C_AMT")
   Call cls.SetValue(COL_DT.C_DIF_C_AMT, "DIF_C_AMT")
   Call cls.SetValue(COL_DT.C_C_PAY_AMT, "C_PAY_AMT")
   Call cls.SetValue(COL_DT.C_NEW_C_PAY_AMT, "NEW_C_PAY_AMT")
   Call cls.SetValue(COL_DT.C_INV_O_AMT, "INV_O_AMT")
   Call cls.SetValue(COL_DT.C_CORRECT_O_AMT, "CORRECT_O_AMT")
   Call cls.SetValue(COL_DT.C_DIF_O_AMT, "DIF_O_AMT")
   Call cls.SetValue(COL_DT.C_O_PAY_AMT, "O_PAY_AMT")
   Call cls.SetValue(COL_DT.C_NEW_O_PAY_AMT, "NEW_O_PAY_AMT")
   Call cls.SetValue(COL_DT.C_INV_S_AMT, "INV_S_AMT")
   Call cls.SetValue(COL_DT.C_CORRECT_S_AMT, "CORRECT_S_AMT")
   Call cls.SetValue(COL_DT.C_DIF_S_AMT, "DIF_S_AMT")
   Call cls.SetValue(COL_DT.C_S_PAY_AMT, "S_PAY_AMT")
   Call cls.SetValue(COL_DT.C_NEW_S_PAY_AMT, "NEW_S_PAY_AMT")
   Call cls.SetValue(COL_DT.C_INV_VAT_AMT, "INV_VAT_AMT")
   Call cls.SetValue(COL_DT.C_CORRECT_VAT_AMT, "CORRECT_VAT_AMT")
   Call cls.SetValue(COL_DT.C_DIF_VAT_AMT, "DIF_VAT_AMT")
   Call cls.SetValue(COL_DT.C_VAT_PAY_AMT, "VAT_PAY_AMT")
   Call cls.SetValue(COL_DT.C_NEW_VAT_PAY_AMT, "NEW_VAT_PAY_AMT")
   Call cls.SetValue(COL_DT.C_TOT_INV_AMT, "TOT_INV_AMT")
   Call cls.SetValue(COL_DT.C_TOT_CORRECT_AMT, "TOT_CORRECT_AMT")
   Call cls.SetValue(COL_DT.C_TOT_DIF_AMT, "TOT_DIF_AMT")
   Call cls.SetValue(COL_DT.C_TOT_PAY_AMT, "TOT_PAY_AMT")
   Call cls.SetValue(COL_DT.C_TOT_NEW_PAY_AMT, "TOT_NEW_PAY_AMT")
   Call cls.SetValue(COL_DT.c_REF_INV_ID, "REF_INV_ID")
   Call cls.SetValue(COL_DT.c_REF_DCC_ID, "REF_DCC_ID")
      
   For i = 1 To RowCount
      
      ReDim pData(0 To COL_DT.C_COUNT) As String
      pData(COL_DT.C_REF_DOC_NO) = cls.GetValue(COL_DT.C_REF_DOC_NO)
      pData(COL_DT.C_REF_SK_NO) = cls.GetValue(COL_DT.C_REF_SK_NO)
      pData(COL_DT.C_REF_SK_DATE) = ThaiDate(cls.GetValue(COL_DT.C_REF_SK_DATE))
      pData(COL_DT.C_INV_W_AMT) = Format_Money(cls.GetValue(COL_DT.C_INV_W_AMT))
      pData(COL_DT.C_CORRECT_W_AMT) = Format_Money(cls.GetValue(COL_DT.C_CORRECT_W_AMT))
      pData(COL_DT.C_DIF_W_AMT) = Format_Money(cls.GetValue(COL_DT.C_DIF_W_AMT))
      pData(COL_DT.C_W_PAY_AMT) = Format_Money(cls.GetValue(COL_DT.C_W_PAY_AMT))
      pData(COL_DT.C_NEW_W_PAY_AMT) = Format_Money(cls.GetValue(COL_DT.C_NEW_W_PAY_AMT))
      pData(COL_DT.C_INV_V_AMT) = Format_Money(cls.GetValue(COL_DT.C_INV_V_AMT))
      pData(COL_DT.C_CORRECT_V_AMT) = Format_Money(cls.GetValue(COL_DT.C_CORRECT_V_AMT))
      pData(COL_DT.C_DIF_V_AMT) = Format_Money(cls.GetValue(COL_DT.C_DIF_V_AMT))
      pData(COL_DT.C_V_PAY_AMT) = Format_Money(cls.GetValue(COL_DT.C_V_PAY_AMT))
      pData(COL_DT.C_NEW_V_PAY_AMT) = Format_Money(cls.GetValue(COL_DT.C_NEW_V_PAY_AMT))
      pData(COL_DT.C_INV_C_AMT) = Format_Money(cls.GetValue(COL_DT.C_INV_C_AMT))
      pData(COL_DT.C_CORRECT_C_AMT) = Format_Money(cls.GetValue(COL_DT.C_CORRECT_C_AMT))
      pData(COL_DT.C_DIF_C_AMT) = Format_Money(cls.GetValue(COL_DT.C_DIF_C_AMT))
      pData(COL_DT.C_C_PAY_AMT) = Format_Money(cls.GetValue(COL_DT.C_C_PAY_AMT))
      pData(COL_DT.C_NEW_C_PAY_AMT) = Format_Money(cls.GetValue(COL_DT.C_NEW_C_PAY_AMT))
      pData(COL_DT.C_INV_O_AMT) = Format_Money(cls.GetValue(COL_DT.C_INV_O_AMT))
      pData(COL_DT.C_CORRECT_O_AMT) = Format_Money(cls.GetValue(COL_DT.C_CORRECT_O_AMT))
      pData(COL_DT.C_DIF_O_AMT) = Format_Money(cls.GetValue(COL_DT.C_DIF_O_AMT))
      pData(COL_DT.C_O_PAY_AMT) = Format_Money(cls.GetValue(COL_DT.C_O_PAY_AMT))
      pData(COL_DT.C_NEW_O_PAY_AMT) = Format_Money(cls.GetValue(COL_DT.C_NEW_O_PAY_AMT))
      pData(COL_DT.C_INV_S_AMT) = Format_Money(cls.GetValue(COL_DT.C_INV_S_AMT))
      pData(COL_DT.C_CORRECT_S_AMT) = Format_Money(cls.GetValue(COL_DT.C_CORRECT_S_AMT))
      pData(COL_DT.C_DIF_S_AMT) = Format_Money(cls.GetValue(COL_DT.C_DIF_S_AMT))
      pData(COL_DT.C_S_PAY_AMT) = Format_Money(cls.GetValue(COL_DT.C_S_PAY_AMT))
      pData(COL_DT.C_NEW_S_PAY_AMT) = Format_Money(cls.GetValue(COL_DT.C_NEW_S_PAY_AMT))
      pData(COL_DT.C_INV_VAT_AMT) = Format_Money(cls.GetValue(COL_DT.C_INV_VAT_AMT))
      pData(COL_DT.C_CORRECT_VAT_AMT) = Format_Money(cls.GetValue(COL_DT.C_CORRECT_VAT_AMT))
      pData(COL_DT.C_DIF_VAT_AMT) = Format_Money(cls.GetValue(COL_DT.C_DIF_VAT_AMT))
      pData(COL_DT.C_VAT_PAY_AMT) = Format_Money(cls.GetValue(COL_DT.C_VAT_PAY_AMT))
      pData(COL_DT.C_NEW_VAT_PAY_AMT) = Format_Money(cls.GetValue(COL_DT.C_NEW_VAT_PAY_AMT))
      pData(COL_DT.C_TOT_INV_AMT) = Format_Money(cls.GetValue(COL_DT.C_TOT_INV_AMT))
      pData(COL_DT.C_TOT_CORRECT_AMT) = Format_Money(cls.GetValue(COL_DT.C_TOT_CORRECT_AMT))
      pData(COL_DT.C_TOT_DIF_AMT) = Format_Money(cls.GetValue(COL_DT.C_TOT_DIF_AMT))
      pData(COL_DT.C_TOT_PAY_AMT) = Format_Money(cls.GetValue(COL_DT.C_TOT_PAY_AMT))
      pData(COL_DT.C_TOT_NEW_PAY_AMT) = Format_Money(cls.GetValue(COL_DT.C_TOT_NEW_PAY_AMT))
      pData(COL_DT.c_REF_INV_ID) = cls.GetValue(COL_DT.c_REF_INV_ID)
      pData(COL_DT.c_REF_DCC_ID) = cls.GetValue(COL_DT.c_REF_DCC_ID)
      mCArray.Add pData
      
   Next i
   
   Call CalculateTotal(False)
   
'   For i = 0 To COL.total
'      txtInvAmt(i).Text = Format_Money(gSaSc.SASDGetValue(rcode, "INV_" & mColName(i) & "_AMT"))
'      txtCorrectAmt(i).Text = Format_Money(gSaSc.SASDGetValue(rcode, "CORRECT_" & mColName(i) & "_AMT"))
'      txtDiffAmt(i).Text = Format_Money(gSaSc.SASDGetValue(rcode, "DIF_" & mColName(i) & "_AMT"))
'      txtSendAmt(i).Text = Format_Money(gSaSc.SASDGetValue(rcode, mColName(i) & "_PAY_AMT"))
'      txtAdjAmt(i).Locked = StrToDbl(txtCorrectAmt(i).Text) = 0
'   Next i
'   txtInvAmt(COL.total).Text = Format_Money(gSaSc.SASDGetValue(rcode, "TOT_INV_AMT"))
'   txtCorrectAmt(COL.total).Text = Format_Money(gSaSc.SASDGetValue(rcode, "TOT_CORRECT_AMT"))
'   txtDiffAmt(COL.total).Text = Format_Money(gSaSc.SASDGetValue(rcode, "TOT_DIF_AMT"))
'   txtSendAmt(COL.total).Text = Format_Money(gSaSc.SASDGetValue(rcode, "TOT_PAY_AMT"))

  
   A2_LstAdjRentReceipt = True
   
BEFORE_EXIT:
   mCGridEX.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_LstAdjRentReceipt")
   err.Raise gErrhandler.LastErrNo, "A2_LstAdjRentReceipt", gErrhandler.LastErrMsg
End Function

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "อ้างอิงใบแจ้งหนี้เลขที่", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่หนังสือ ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่หนังสือ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเช่าเดิม รหัส W", 4, jgexAlignRight, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเช่าที่ถูกต้อง รหัส W", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผลต่าง รหัส W", 4, jgexAlignRight, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ชำระ รหัส W", 5, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ปรับปรุง รหัส W", 5, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเช่าเดิม รหัส V", 4, jgexAlignRight, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเช่าที่ถูกต้อง รหัส V", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผลต่าง รหัส V", 4, jgexAlignRight, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ชำระ รหัส V", 5, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ปรับปรุง รหัส V", 5, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเช่าเดิม รหัส C", 4, jgexAlignRight, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเช่าที่ถูกต้อง รหัส C", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผลต่าง รหัส C", 4, jgexAlignRight, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ชำระ รหัส C", 5, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ปรับปรุง รหัส C", 5, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเช่าเดิม รหัส O", 4, jgexAlignRight, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเช่าที่ถูกต้อง รหัส O", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผลต่าง รหัส O", 4, jgexAlignRight, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ชำระ รหัส O", 5, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ปรับปรุง รหัส O", 5, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเช่าเดิม รหัส S", 4, jgexAlignRight, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเช่าที่ถูกต้อง รหัส S", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผลต่าง รหัส S", 4, jgexAlignRight, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ชำระ รหัส S", 5, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ปรับปรุง รหัส S", 5, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเช่าเดิม รหัส VAT", 4, jgexAlignRight, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเช่าที่ถูกต้อง รหัส VAT", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผลต่าง รหัส VAT", 4, jgexAlignRight, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ชำระ รหัส VAT", 5, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ปรับปรุง รหัส VAT", 5, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รวมค่าเช่าเดิม", 4, jgexAlignRight, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รวมค่าเช่าที่ถูกต้อง", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รวมผลต่าง", 0, jgexAlignRight, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รวมจำนวนเงินที่ชำระ", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รวมจำนวนเงินที่ปรับปรุง", 5, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสอ้างอิงใบแจ้งหนี้", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสอ้างอิงใบเพิ่มหนี้", 0, jgexAlignLeft, , , False)
   
   m_TotalWidth = 28
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)

   Call mCArray.Init(COL_DT.C_COUNT)
   Call mCGridEX.InitObject(grdData, mCArray, , False)

   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True
   
   '#!-----------------------
   '## Format TotalRow Color
   '#!-----------------------
   With grdData.FmtConditions
      With .Add(COL_DT.C_REF_SK_DATE + 1, jgexEqual, "รวมทั้งสิ้น")
         With .FormatStyle
            .BackColor = RGB(252, 227, 169)
            .FontBold = True
            .TextAlignment = jgexAlignRight
         End With
      End With
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function EditDetail() As Boolean
On Error GoTo ErrHandle
  
   Dim i As Long
   Dim dbl_adj_w As Double
   Dim dbl_adj_c As Double
   Dim dbl_adj_v As Double
   Dim dbl_adj_o As Double
   Dim dbl_adj_s As Double
   Dim dbl_adj_vat As Double
   Dim dbl_tot_adj As Double
   
   Dim dbl_inv_w As Double
   Dim dbl_inv_c As Double
   Dim dbl_inv_v As Double
   Dim dbl_inv_o As Double
   Dim dbl_inv_s As Double
   Dim dbl_inv_vat As Double
   Dim dbl_tot_inv As Double
   
   If Not mLock.LockUI Then Exit Function
     
   dbl_adj_w = val(Unformat_Money(txtAdjAmt(COL.w).Text))
   dbl_adj_c = val(Unformat_Money(txtAdjAmt(COL.c).Text))
   dbl_adj_v = val(Unformat_Money(txtAdjAmt(COL.v).Text))
   dbl_adj_o = val(Unformat_Money(txtAdjAmt(COL.O).Text))
   dbl_adj_s = val(Unformat_Money(txtAdjAmt(COL.s).Text))
   dbl_adj_vat = val(Unformat_Money(txtAdjAmt(COL.VAT).Text))
   dbl_tot_adj = (dbl_adj_w + dbl_adj_c + dbl_adj_v + dbl_adj_o + dbl_adj_s + dbl_adj_vat)
   
   dbl_inv_w = val(Unformat_Money(txtCorrectAmt(COL.w).Text))
   dbl_inv_c = val(Unformat_Money(txtCorrectAmt(COL.c).Text))
   dbl_inv_v = val(Unformat_Money(txtCorrectAmt(COL.v).Text))
   dbl_inv_o = val(Unformat_Money(txtCorrectAmt(COL.O).Text))
   dbl_inv_s = val(Unformat_Money(txtCorrectAmt(COL.s).Text))
   dbl_inv_vat = val(Unformat_Money(txtCorrectAmt(COL.VAT).Text))
   dbl_tot_inv = (dbl_inv_w + dbl_inv_c + dbl_inv_v + dbl_inv_o + dbl_inv_s + dbl_inv_vat)

   If (dbl_adj_w + dbl_adj_c + dbl_adj_v + dbl_adj_o + dbl_adj_s + dbl_adj_vat) = 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, "จำนวนเงินที่ต้องการปรับปรุง อย่างน้อย 1 รหัส", ""), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtAdjAmt(COL.w).Visible And txtAdjAmt(COL.w).Enabled Then txtAdjAmt(COL.w).SetFocus
      GoTo BEFORE_EXIT
   End If

'   ==== รหัส W
   If dbl_adj_w < 0 Then
      MsgBox "กรุณาใส่จำนวนเงินที่ปรับปรุง รหัส W ให้มากกว่าหรือเท่ากับศูนย์", vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtAdjAmt(COL.w).Visible And txtAdjAmt(COL.w).Enabled Then txtAdjAmt(COL.w).SetFocus
      GoTo BEFORE_EXIT
   End If

   If dbl_adj_w > dbl_inv_w Then
      MsgBox "จำนวนเงินที่ปรับปรุง รหัส W ต้องไม่มากกว่าค่าเช่าที่ถูกต้อง รหัส W", vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtAdjAmt(COL.w).Visible And txtAdjAmt(COL.w).Enabled Then txtAdjAmt(COL.w).SetFocus
      GoTo BEFORE_EXIT
   End If

'   ==== รหัส C
   If dbl_adj_c < 0 Then
      MsgBox "กรุณาใส่จำนวนเงินที่ปรับปรุง รหัส C ให้มากกว่าหรือเท่ากับศูนย์", vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtAdjAmt(COL.c).Visible And txtAdjAmt(COL.c).Enabled Then txtAdjAmt(COL.c).SetFocus
      GoTo BEFORE_EXIT
   End If

   If dbl_adj_c > dbl_inv_c Then
      MsgBox "จำนวนเงินที่ปรับปรุง รหัส C ต้องไม่มากกว่าค่าเช่าที่ถูกต้อง รหัส C", vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtAdjAmt(COL.c).Visible And txtAdjAmt(COL.c).Enabled Then txtAdjAmt(COL.c).SetFocus
      GoTo BEFORE_EXIT
   End If
'   ==== รหัส V
   If dbl_adj_v < 0 Then
      MsgBox "กรุณาใส่จำนวนเงินที่ปรับปรุง รหัส V ให้มากกว่าหรือเท่ากับศูนย์", vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtAdjAmt(COL.v).Visible And txtAdjAmt(COL.v).Enabled Then txtAdjAmt(COL.v).SetFocus
      GoTo BEFORE_EXIT
   End If

   If dbl_adj_v > dbl_inv_v Then
      MsgBox "จำนวนเงินที่ปรับปรุง รหัส V ต้องไม่มากกว่าค่าเช่าที่ถูกต้อง รหัส V", vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtAdjAmt(COL.v).Visible And txtAdjAmt(COL.v).Enabled Then txtAdjAmt(COL.v).SetFocus
      GoTo BEFORE_EXIT
   End If
   
'   ==== รหัส O
   If dbl_adj_o < 0 Then
      MsgBox "กรุณาใส่จำนวนเงินที่ปรับปรุง รหัส O ให้มากกว่าหรือเท่ากับศูนย์", vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtAdjAmt(COL.O).Visible And txtAdjAmt(COL.O).Enabled Then txtAdjAmt(COL.O).SetFocus
      GoTo BEFORE_EXIT
   End If

   If dbl_adj_o > dbl_inv_o Then
      MsgBox "จำนวนเงินที่ปรับปรุง รหัส O ต้องไม่มากกว่าค่าเช่าที่ถูกต้อง รหัส O", vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtAdjAmt(COL.O).Visible And txtAdjAmt(COL.O).Enabled Then txtAdjAmt(COL.O).SetFocus
      GoTo BEFORE_EXIT
   End If
   
'   ==== รหัส S
   If dbl_adj_s < 0 Then
      MsgBox "กรุณาใส่จำนวนเงินที่ปรับปรุง รหัส S ให้มากกว่าหรือเท่ากับศูนย์", vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtAdjAmt(COL.s).Visible And txtAdjAmt(COL.s).Enabled Then txtAdjAmt(COL.s).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If dbl_adj_s > dbl_inv_s Then
      MsgBox "จำนวนเงินที่ปรับปรุง รหัส S ต้องไม่มากกว่าค่าเช่าที่ถูกต้อง รหัส S", vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtAdjAmt(COL.s).Visible And txtAdjAmt(COL.s).Enabled Then txtAdjAmt(COL.s).SetFocus
      GoTo BEFORE_EXIT
   End If

'   ==== รหัส VAT
   If dbl_adj_vat < 0 Then
      MsgBox "กรุณาใส่จำนวนเงินที่ Map VAT ให้มากกว่าหรือเท่ากับศูนย์", vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtAdjAmt(COL.VAT).Visible And txtAdjAmt(COL.VAT).Enabled Then txtAdjAmt(COL.VAT).SetFocus
      GoTo BEFORE_EXIT
   End If

   If dbl_adj_vat > dbl_inv_vat Then
      MsgBox "จำนวนเงินที่ปรับปรุง VAT ต้องไม่มากกว่าค่าเช่าที่ถูกต้อง รหัส VAT", vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtAdjAmt(COL.VAT).Visible And txtAdjAmt(COL.VAT).Enabled Then txtAdjAmt(COL.VAT).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If dbl_tot_adj > val(Unformat_Money(txtCorrectAmt(COL.total).Text)) Then
      MsgBox "จำนวนเงินที่ปรับปรุงของทุกรหัสงานรวมกัน ต้องไม่เกินผลรวมของค่าเช่าที่ถูกต้อง", vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      GoTo BEFORE_EXIT
   End If

   mCArray(grdData.row, COL_DT.C_NEW_W_PAY_AMT) = Format_Money(str(dbl_adj_w))
   mCArray(grdData.row, COL_DT.C_NEW_C_PAY_AMT) = Format_Money(str(dbl_adj_c))
   mCArray(grdData.row, COL_DT.C_NEW_V_PAY_AMT) = Format_Money(str(dbl_adj_v))
   mCArray(grdData.row, COL_DT.C_NEW_O_PAY_AMT) = Format_Money(str(dbl_adj_o))
   mCArray(grdData.row, COL_DT.C_NEW_S_PAY_AMT) = Format_Money(str(dbl_adj_s))
   mCArray(grdData.row, COL_DT.C_NEW_VAT_PAY_AMT) = Format_Money(str(dbl_adj_vat))
   mCArray(grdData.row, COL_DT.C_TOT_NEW_PAY_AMT) = Format_Money(str(dbl_tot_adj))
   
   Call CalculateTotal(True)
   mCGridEX.Rebind
   

   EditDetail = True
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Function
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "EditDetail")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function


