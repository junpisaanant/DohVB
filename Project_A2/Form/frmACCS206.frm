VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmACCS206 
   BackColor       =   &H80000014&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7545
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   12180
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7545
   ScaleWidth      =   12180
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdCancelProcess 
      Caption         =   "ยกเลิกประมวลผล"
      Height          =   375
      Left            =   2160
      TabIndex        =   101
      Top             =   6630
      Width           =   1935
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9270
      TabIndex        =   78
      Top             =   6630
      Width           =   1185
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "ประมวลผลใบแจ้งหนี้ค่าเช่า"
      Height          =   375
      Left            =   0
      TabIndex        =   45
      Top             =   6630
      Width           =   2115
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   6360
      TabIndex        =   14
      Top             =   6630
      Width           =   1185
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไขชื่อผู้ลงนามในเอกสาร"
      Height          =   375
      Left            =   4140
      TabIndex        =   13
      Top             =   6630
      Width           =   2175
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   7590
      TabIndex        =   7
      Top             =   6630
      Width           =   1185
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6600
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Width           =   11720
      Begin VB.Frame FrameTab 
         BackColor       =   &H00C0FFFF&
         Height          =   3300
         Index           =   0
         Left            =   60
         TabIndex        =   12
         Top             =   2880
         Width           =   11550
         Begin VB.CommandButton cmdDetail 
            Caption         =   "รายละเอียดการลงบัญชี"
            Height          =   375
            Left            =   8760
            TabIndex        =   102
            Top             =   2700
            Width           =   2025
         End
         Begin EMS.SmartTextBox txtRentMonthName 
            Height          =   315
            Left            =   1425
            TabIndex        =   100
            TabStop         =   0   'False
            Top             =   570
            Width           =   1695
            _extentx        =   2990
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0   'False
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS206.frx":0000
            textfont        =   "frmACCS206.frx":002C
         End
         Begin EMS.SmartTextBox txtRentOrgName 
            Height          =   315
            Left            =   7065
            TabIndex        =   98
            TabStop         =   0   'False
            Top             =   225
            Width           =   4395
            _extentx        =   7752
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0   'False
            maxlength       =   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS206.frx":0058
            textfont        =   "frmACCS206.frx":0084
         End
         Begin EMS.SmartTextBox txtRenterDueDate 
            Height          =   315
            Left            =   7050
            TabIndex        =   17
            TabStop         =   0   'False
            Top             =   2690
            Width           =   1095
            _extentx        =   1931
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0   'False
            maxlength       =   0
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS206.frx":00B0
            textfont        =   "frmACCS206.frx":00DC
            alignment       =   2
            alignment       =   2
         End
         Begin EMS.SmartTextBox txtInvDate 
            Height          =   315
            Left            =   4305
            TabIndex        =   18
            TabStop         =   0   'False
            Top             =   225
            Width           =   1125
            _extentx        =   1984
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0   'False
            maxlength       =   0
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS206.frx":0108
            textfont        =   "frmACCS206.frx":0134
            alignment       =   2
            alignment       =   2
         End
         Begin EMS.SmartTextBox txtOrgFaxNo 
            Height          =   315
            Left            =   3930
            TabIndex        =   19
            TabStop         =   0   'False
            Top             =   2325
            Width           =   1500
            _extentx        =   2646
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0   'False
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS206.frx":0160
            textfont        =   "frmACCS206.frx":018C
         End
         Begin EMS.SmartTextBox txtInvOrgAddress 
            Height          =   990
            Left            =   1425
            TabIndex        =   20
            TabStop         =   0   'False
            Top             =   1290
            Width           =   4005
            _extentx        =   7064
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0   'False
            multiline       =   -1  'True
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS206.frx":01B8
            textfont        =   "frmACCS206.frx":01E4
         End
         Begin EMS.SmartTextBox txtInvOrgFullName 
            Height          =   315
            Left            =   1425
            TabIndex        =   21
            TabStop         =   0   'False
            Top             =   930
            Width           =   4005
            _extentx        =   7064
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0   'False
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS206.frx":0210
            textfont        =   "frmACCS206.frx":023C
         End
         Begin EMS.SmartTextBox txtInvDocNo 
            Height          =   315
            Left            =   1425
            TabIndex        =   22
            TabStop         =   0   'False
            Top             =   210
            Width           =   1695
            _extentx        =   2990
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0   'False
            maxlength       =   0
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS206.frx":0268
            textfont        =   "frmACCS206.frx":0294
            alignment       =   2
            alignment       =   2
         End
         Begin EMS.SmartTextBox txtRenterFullName 
            Height          =   315
            Left            =   7065
            TabIndex        =   23
            TabStop         =   0   'False
            Top             =   570
            Width           =   4395
            _extentx        =   7752
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0   'False
            maxlength       =   0
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS206.frx":02C0
            textfont        =   "frmACCS206.frx":02EC
         End
         Begin EMS.SmartTextBox txtRenterAddress 
            Height          =   990
            Left            =   7065
            TabIndex        =   24
            TabStop         =   0   'False
            Top             =   930
            Width           =   4395
            _extentx        =   7752
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0   'False
            multiline       =   -1  'True
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS206.frx":0318
            textfont        =   "frmACCS206.frx":0344
         End
         Begin EMS.SmartTextBox txtRenterFaxNo 
            Height          =   315
            Left            =   9750
            TabIndex        =   25
            TabStop         =   0   'False
            Top             =   1965
            Width           =   1710
            _extentx        =   3016
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0   'False
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS206.frx":0370
            textfont        =   "frmACCS206.frx":039C
         End
         Begin EMS.SmartTextBox txtRenterTelNo 
            Height          =   315
            Left            =   7065
            TabIndex        =   26
            TabStop         =   0   'False
            Top             =   1965
            Width           =   1710
            _extentx        =   3016
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0   'False
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS206.frx":03C8
            textfont        =   "frmACCS206.frx":03F4
         End
         Begin EMS.SmartTextBox txtInvOrgTelNo 
            Height          =   315
            Left            =   1425
            TabIndex        =   39
            TabStop         =   0   'False
            Top             =   2325
            Width           =   1500
            _extentx        =   2646
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0   'False
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS206.frx":0420
            textfont        =   "frmACCS206.frx":044C
         End
         Begin EMS.SmartTextBox txtInvOrgTax 
            Height          =   315
            Left            =   2190
            TabIndex        =   40
            TabStop         =   0   'False
            Top             =   2685
            Width           =   1815
            _extentx        =   3201
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0   'False
            maxlength       =   0
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS206.frx":0478
            textfont        =   "frmACCS206.frx":04A4
            alignment       =   2
            alignment       =   2
         End
         Begin EMS.SmartTextBox txtRenterDocDate 
            Height          =   315
            Left            =   9750
            TabIndex        =   41
            TabStop         =   0   'False
            Top             =   2330
            Width           =   1125
            _extentx        =   1984
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0   'False
            maxlength       =   0
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS206.frx":04D0
            textfont        =   "frmACCS206.frx":04FC
            alignment       =   2
            alignment       =   2
         End
         Begin EMS.SmartTextBox txtRenterDocNo 
            Height          =   315
            Left            =   7050
            TabIndex        =   43
            TabStop         =   0   'False
            Top             =   2330
            Width           =   1695
            _extentx        =   2990
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0   'False
            maxlength       =   0
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS206.frx":0528
            textfont        =   "frmACCS206.frx":0554
         End
         Begin EMS.SmartTextBox txtInvBgYear 
            Height          =   315
            Left            =   4665
            TabIndex        =   103
            TabStop         =   0   'False
            Top             =   570
            Width           =   765
            _extentx        =   1349
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0   'False
            maxlength       =   0
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS206.frx":0580
            textfont        =   "frmACCS206.frx":05AC
            alignment       =   2
            alignment       =   2
         End
         Begin VB.Label Label10 
            AutoSize        =   -1  'True
            BackColor       =   &H80000013&
            BackStyle       =   0  'Transparent
            Caption         =   "ประจำปีงบประมาณ"
            Height          =   195
            Left            =   3280
            TabIndex        =   104
            Top             =   630
            Width           =   1305
         End
         Begin VB.Label Label9 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ค่าเช่าของเดือน/ปี"
            Height          =   195
            Left            =   60
            TabIndex        =   99
            Top             =   570
            Width           =   1275
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "หน่วยงานผู้ให้เช่า"
            Height          =   195
            Left            =   5730
            TabIndex        =   97
            Top             =   225
            Width           =   1275
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            BackColor       =   &H80000013&
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่หนังสือ"
            Height          =   195
            Left            =   6165
            TabIndex        =   44
            Top             =   2330
            Width           =   840
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            BackColor       =   &H80000013&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่หนังสือ"
            Height          =   195
            Left            =   8895
            TabIndex        =   42
            Top             =   2330
            Width           =   795
         End
         Begin VB.Label lblInvoice 
            AutoSize        =   -1  'True
            BackColor       =   &H80000013&
            BackStyle       =   0  'Transparent
            Caption         =   "ใบแจ้งหนี้เลขที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   270
            TabIndex        =   38
            Top             =   270
            Width           =   1065
         End
         Begin VB.Label lblUser_1 
            AutoSize        =   -1  'True
            BackColor       =   &H80000013&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ออกใบแจ้งหนี้"
            Height          =   195
            Left            =   240
            TabIndex        =   37
            Top             =   930
            Width           =   1095
         End
         Begin VB.Label lblTaxID 
            AutoSize        =   -1  'True
            BackColor       =   &H80000013&
            BackStyle       =   0  'Transparent
            Caption         =   "เลขประจำตัวผู้เสียภาษีอากร"
            Height          =   195
            Left            =   210
            TabIndex        =   36
            Top             =   2685
            Width           =   1920
         End
         Begin VB.Label lblDate_1 
            AutoSize        =   -1  'True
            BackColor       =   &H80000013&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่แจ้งหนี้"
            Height          =   195
            Left            =   3390
            TabIndex        =   35
            Top             =   285
            Width           =   825
         End
         Begin VB.Label lblAddress_1 
            AutoSize        =   -1  'True
            BackColor       =   &H80000013&
            BackStyle       =   0  'Transparent
            Caption         =   "ที่อยู่ผู้แจ้งหนี้"
            Height          =   195
            Left            =   420
            TabIndex        =   34
            Top             =   1290
            Width           =   915
         End
         Begin VB.Label lblTel_1 
            AutoSize        =   -1  'True
            BackColor       =   &H80000013&
            BackStyle       =   0  'Transparent
            Caption         =   "โทรศัพท์"
            Height          =   195
            Left            =   720
            TabIndex        =   33
            Top             =   2325
            Width           =   615
         End
         Begin VB.Label lblFax_1 
            AutoSize        =   -1  'True
            BackColor       =   &H80000013&
            BackStyle       =   0  'Transparent
            Caption         =   "โทรสาร"
            Height          =   195
            Left            =   3315
            TabIndex        =   32
            Top             =   2325
            Width           =   525
         End
         Begin VB.Label lblUser_2 
            AutoSize        =   -1  'True
            BackColor       =   &H80000013&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้เช่า"
            Height          =   195
            Left            =   6645
            TabIndex        =   31
            Top             =   570
            Width           =   360
         End
         Begin VB.Label lblAddress_2 
            AutoSize        =   -1  'True
            BackColor       =   &H80000013&
            BackStyle       =   0  'Transparent
            Caption         =   "ที่อยู่ผู้เช่า"
            Height          =   195
            Left            =   6345
            TabIndex        =   30
            Top             =   930
            Width           =   660
         End
         Begin VB.Label lblFax_2 
            AutoSize        =   -1  'True
            BackColor       =   &H80000013&
            BackStyle       =   0  'Transparent
            Caption         =   "โทรสาร"
            Height          =   195
            Left            =   9165
            TabIndex        =   29
            Top             =   1965
            Width           =   525
         End
         Begin VB.Label lblTel_2 
            AutoSize        =   -1  'True
            BackColor       =   &H80000013&
            BackStyle       =   0  'Transparent
            Caption         =   "โทรศัพท์"
            Height          =   195
            Left            =   6390
            TabIndex        =   28
            Top             =   1965
            Width           =   615
         End
         Begin VB.Label lblDueDate 
            AutoSize        =   -1  'True
            BackColor       =   &H80000013&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ครบกำหนดชำระ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5505
            TabIndex        =   27
            Top             =   2690
            Width           =   1500
         End
      End
      Begin VB.Frame FrameTab 
         BackColor       =   &H00C0E0FF&
         ForeColor       =   &H00000000&
         Height          =   3345
         Index           =   1
         Left            =   870
         TabIndex        =   46
         Top             =   2850
         Width           =   10245
         Begin EMS.SmartTextBox txtSendDate 
            Height          =   315
            Left            =   3825
            TabIndex        =   70
            TabStop         =   0   'False
            Top             =   180
            Width           =   1170
            _extentx        =   2064
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0   'False
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS206.frx":05D8
            textfont        =   "frmACCS206.frx":0604
            alignment       =   2
            alignment       =   2
         End
         Begin VB.Frame Frame1 
            BackColor       =   &H00E8EFE0&
            Caption         =   "รายละเอียดค่าเช่าแต่ละรหัสงาน"
            Height          =   2685
            Left            =   210
            TabIndex        =   47
            Top             =   540
            Width           =   11175
            Begin EMS.SmartTextBox txtAllAmt 
               Height          =   315
               Left            =   7770
               TabIndex        =   48
               TabStop         =   0   'False
               Top             =   1140
               Width           =   1890
               _extentx        =   3334
               _extenty        =   556
               borderstyle     =   0
               bordercolor     =   0
               disableforecolor=   12582912
               enabled         =   0   'False
               maxlength       =   0
               maxvalue        =   0
               scrollbars      =   0
               tabonenter      =   0   'False
               text            =   ""
               id              =   ""
               fixlength       =   0
               forecolor       =   16711680
               textfont        =   "frmACCS206.frx":0630
               textfont        =   "frmACCS206.frx":065C
               alignment       =   1
               alignment       =   1
            End
            Begin EMS.SmartTextBox txtVatAmt 
               Height          =   315
               Left            =   7770
               TabIndex        =   49
               TabStop         =   0   'False
               Top             =   780
               Width           =   1890
               _extentx        =   3334
               _extenty        =   556
               borderstyle     =   0
               bordercolor     =   0
               disableforecolor=   0
               enabled         =   0   'False
               scrollbars      =   0
               tabonenter      =   0   'False
               text            =   ""
               id              =   ""
               fixlength       =   0
               textfont        =   "frmACCS206.frx":0688
               textfont        =   "frmACCS206.frx":06B4
               alignment       =   1
               alignment       =   1
            End
            Begin EMS.SmartTextBox txtSumAmt 
               Height          =   315
               Left            =   7770
               TabIndex        =   50
               TabStop         =   0   'False
               Top             =   405
               Width           =   1890
               _extentx        =   3334
               _extenty        =   556
               borderstyle     =   0
               bordercolor     =   0
               disableforecolor=   0
               enabled         =   0   'False
               scrollbars      =   0
               tabonenter      =   0   'False
               text            =   ""
               id              =   ""
               fixlength       =   -1
               textfont        =   "frmACCS206.frx":06E0
               textfont        =   "frmACCS206.frx":070C
               alignment       =   1
               alignment       =   1
            End
            Begin EMS.SmartTextBox txtWAmt 
               Height          =   315
               Left            =   2925
               TabIndex        =   51
               TabStop         =   0   'False
               Top             =   405
               Width           =   1890
               _extentx        =   3334
               _extenty        =   556
               borderstyle     =   0
               bordercolor     =   0
               disableforecolor=   0
               enabled         =   0   'False
               scrollbars      =   0
               tabonenter      =   0   'False
               text            =   ""
               id              =   ""
               fixlength       =   0
               textfont        =   "frmACCS206.frx":0738
               textfont        =   "frmACCS206.frx":0764
               alignment       =   1
               alignment       =   1
            End
            Begin EMS.SmartTextBox txtWSeqNo 
               Height          =   315
               Left            =   2175
               TabIndex        =   52
               TabStop         =   0   'False
               Top             =   405
               Width           =   690
               _extentx        =   1217
               _extenty        =   556
               borderstyle     =   0
               bordercolor     =   0
               disableforecolor=   0
               enabled         =   0   'False
               scrollbars      =   0
               tabonenter      =   0   'False
               text            =   ""
               id              =   ""
               fixlength       =   0
               textfont        =   "frmACCS206.frx":0790
               textfont        =   "frmACCS206.frx":07BC
               alignment       =   2
               alignment       =   2
            End
            Begin EMS.SmartTextBox txtCSeqNo 
               Height          =   315
               Left            =   2175
               TabIndex        =   53
               TabStop         =   0   'False
               Top             =   1140
               Width           =   690
               _extentx        =   1217
               _extenty        =   556
               borderstyle     =   0
               bordercolor     =   0
               disableforecolor=   0
               enabled         =   0   'False
               inputstyle      =   1
               scrollbars      =   0
               tabonenter      =   0   'False
               text            =   ""
               id              =   ""
               fixlength       =   0
               textfont        =   "frmACCS206.frx":07E8
               textfont        =   "frmACCS206.frx":0814
               alignment       =   2
               alignment       =   2
            End
            Begin EMS.SmartTextBox txtVAmt 
               Height          =   315
               Left            =   2925
               TabIndex        =   54
               TabStop         =   0   'False
               Top             =   780
               Width           =   1890
               _extentx        =   3334
               _extenty        =   556
               borderstyle     =   0
               bordercolor     =   0
               disableforecolor=   0
               enabled         =   0   'False
               scrollbars      =   0
               tabonenter      =   0   'False
               text            =   ""
               id              =   ""
               fixlength       =   0
               textfont        =   "frmACCS206.frx":0840
               textfont        =   "frmACCS206.frx":086C
               alignment       =   1
               alignment       =   1
            End
            Begin EMS.SmartTextBox txtVSeqNo 
               Height          =   315
               Left            =   2175
               TabIndex        =   55
               TabStop         =   0   'False
               Top             =   780
               Width           =   690
               _extentx        =   1217
               _extenty        =   556
               borderstyle     =   0
               bordercolor     =   0
               disableforecolor=   0
               enabled         =   0   'False
               inputstyle      =   1
               scrollbars      =   0
               tabonenter      =   0   'False
               text            =   ""
               id              =   ""
               fixlength       =   0
               textfont        =   "frmACCS206.frx":0898
               textfont        =   "frmACCS206.frx":08C4
               alignment       =   2
               alignment       =   2
            End
            Begin EMS.SmartTextBox txtCAmt 
               Height          =   315
               Left            =   2925
               TabIndex        =   56
               TabStop         =   0   'False
               Top             =   1140
               Width           =   1890
               _extentx        =   3334
               _extenty        =   556
               borderstyle     =   0
               bordercolor     =   0
               disableforecolor=   0
               enabled         =   0   'False
               scrollbars      =   0
               tabonenter      =   0   'False
               text            =   ""
               id              =   ""
               fixlength       =   0
               textfont        =   "frmACCS206.frx":08F0
               textfont        =   "frmACCS206.frx":091C
               alignment       =   1
               alignment       =   1
            End
            Begin EMS.SmartTextBox txtOSeqNo 
               Height          =   315
               Left            =   2190
               TabIndex        =   57
               TabStop         =   0   'False
               Top             =   1515
               Width           =   690
               _extentx        =   1217
               _extenty        =   556
               borderstyle     =   0
               bordercolor     =   0
               disableforecolor=   0
               enabled         =   0   'False
               inputstyle      =   1
               scrollbars      =   0
               tabonenter      =   0   'False
               text            =   ""
               id              =   ""
               fixlength       =   0
               textfont        =   "frmACCS206.frx":0948
               textfont        =   "frmACCS206.frx":0974
               alignment       =   2
               alignment       =   2
            End
            Begin EMS.SmartTextBox txtOAmt 
               Height          =   315
               Left            =   2925
               TabIndex        =   58
               TabStop         =   0   'False
               Top             =   1515
               Width           =   1890
               _extentx        =   3334
               _extenty        =   556
               borderstyle     =   0
               bordercolor     =   0
               disableforecolor=   0
               enabled         =   0   'False
               scrollbars      =   0
               tabonenter      =   0   'False
               text            =   ""
               id              =   ""
               fixlength       =   0
               textfont        =   "frmACCS206.frx":09A0
               textfont        =   "frmACCS206.frx":09CC
               alignment       =   1
               alignment       =   1
            End
            Begin EMS.SmartTextBox txtSSeqNo 
               Height          =   315
               Left            =   2175
               TabIndex        =   59
               TabStop         =   0   'False
               Top             =   1875
               Width           =   690
               _extentx        =   1217
               _extenty        =   556
               borderstyle     =   0
               bordercolor     =   0
               disableforecolor=   0
               enabled         =   0   'False
               inputstyle      =   1
               scrollbars      =   0
               tabonenter      =   0   'False
               text            =   ""
               id              =   ""
               fixlength       =   0
               textfont        =   "frmACCS206.frx":09F8
               textfont        =   "frmACCS206.frx":0A24
               alignment       =   2
               alignment       =   2
            End
            Begin EMS.SmartTextBox txtSAmt 
               Height          =   315
               Left            =   2925
               TabIndex        =   60
               TabStop         =   0   'False
               Top             =   1875
               Width           =   1890
               _extentx        =   3334
               _extenty        =   556
               borderstyle     =   0
               bordercolor     =   0
               disableforecolor=   0
               enabled         =   0   'False
               scrollbars      =   0
               tabonenter      =   0   'False
               text            =   ""
               id              =   ""
               fixlength       =   0
               textfont        =   "frmACCS206.frx":0A50
               textfont        =   "frmACCS206.frx":0A7C
               alignment       =   1
               alignment       =   1
            End
            Begin EMS.SmartTextBox txtFineSeqNo 
               Height          =   315
               Left            =   2175
               TabIndex        =   72
               TabStop         =   0   'False
               Top             =   2250
               Visible         =   0   'False
               Width           =   690
               _extentx        =   1217
               _extenty        =   556
               borderstyle     =   0
               bordercolor     =   0
               disableforecolor=   0
               enabled         =   0   'False
               scrollbars      =   0
               tabonenter      =   0   'False
               text            =   ""
               id              =   ""
               fixlength       =   0
               textfont        =   "frmACCS206.frx":0AA8
               textfont        =   "frmACCS206.frx":0AD4
               alignment       =   2
               alignment       =   2
            End
            Begin EMS.SmartTextBox txtFineAmt 
               Height          =   315
               Left            =   2925
               TabIndex        =   73
               TabStop         =   0   'False
               Top             =   2250
               Visible         =   0   'False
               Width           =   1890
               _extentx        =   3334
               _extenty        =   556
               borderstyle     =   0
               bordercolor     =   0
               disableforecolor=   0
               enabled         =   0   'False
               scrollbars      =   0
               tabonenter      =   0   'False
               text            =   ""
               id              =   ""
               fixlength       =   0
               textfont        =   "frmACCS206.frx":0B00
               textfont        =   "frmACCS206.frx":0B2C
               alignment       =   1
               alignment       =   1
            End
            Begin VB.Label lblVatPercent 
               Alignment       =   1  'Right Justify
               BackColor       =   &H80000013&
               BackStyle       =   0  'Transparent
               Height          =   195
               Left            =   5280
               TabIndex        =   80
               Top             =   795
               Width           =   2445
            End
            Begin VB.Label Label2 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H80000013&
               BackStyle       =   0  'Transparent
               Caption         =   "ค่าปรับ"
               Height          =   195
               Left            =   1620
               TabIndex        =   74
               Top             =   2310
               Visible         =   0   'False
               Width           =   480
            End
            Begin VB.Label Label11 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H80000013&
               BackStyle       =   0  'Transparent
               Caption         =   "งานตามหน้าที่ปกติ (W)"
               Height          =   195
               Left            =   525
               TabIndex        =   69
               Top             =   465
               Width           =   1575
            End
            Begin VB.Label Label12 
               AutoSize        =   -1  'True
               BackColor       =   &H80000013&
               BackStyle       =   0  'Transparent
               Caption         =   "จำนวนเงินค่าเช่า"
               Height          =   195
               Left            =   3090
               TabIndex        =   68
               Top             =   180
               Width           =   1320
            End
            Begin VB.Label Label13 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H80000013&
               BackStyle       =   0  'Transparent
               Caption         =   "งานอื่นๆ ของกรมฯ (V)"
               Height          =   195
               Left            =   570
               TabIndex        =   67
               Top             =   840
               Width           =   1530
            End
            Begin VB.Label Label14 
               AutoSize        =   -1  'True
               BackColor       =   &H80000013&
               BackStyle       =   0  'Transparent
               Caption         =   "งวดที่"
               Height          =   195
               Left            =   2325
               TabIndex        =   66
               Top             =   180
               Width           =   375
            End
            Begin VB.Label Label15 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H80000013&
               BackStyle       =   0  'Transparent
               Caption         =   "งานฉุกเฉิน/สาธารณะ (C)"
               Height          =   195
               Left            =   345
               TabIndex        =   65
               Top             =   1200
               Width           =   1755
            End
            Begin VB.Label Label17 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H80000013&
               BackStyle       =   0  'Transparent
               Caption         =   "งานนอกกรมฯ / เอกชน (O)"
               Height          =   195
               Left            =   210
               TabIndex        =   64
               Top             =   1575
               Width           =   1890
            End
            Begin VB.Label Label19 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H80000013&
               BackStyle       =   0  'Transparent
               Caption         =   "รองานทุกกรณี (S)"
               Height          =   195
               Left            =   870
               TabIndex        =   63
               Top             =   1935
               Width           =   1230
            End
            Begin VB.Label Label20 
               AutoSize        =   -1  'True
               BackColor       =   &H80000013&
               BackStyle       =   0  'Transparent
               Caption         =   "รวมจำนวนเงินไม่รวมภาษีมูลค่าเพิ่ม"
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
               Left            =   4980
               TabIndex        =   62
               Top             =   420
               Width           =   2730
            End
            Begin VB.Label Label22 
               AutoSize        =   -1  'True
               BackColor       =   &H80000013&
               BackStyle       =   0  'Transparent
               Caption         =   "รวมแจ้งหนี้ทั้งสิ้น"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   222
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00C00000&
               Height          =   195
               Left            =   6360
               TabIndex        =   61
               Top             =   1140
               Width           =   1350
            End
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            BackColor       =   &H80000013&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ได้รับค่าเช่าจากส่วนบริหารข้อมูลเครื่องจักรกล"
            Height          =   195
            Left            =   270
            TabIndex        =   71
            Top             =   240
            Width           =   3465
         End
      End
      Begin EMS_Control.SmartTab stbMainMenu 
         Height          =   450
         Left            =   90
         TabIndex        =   76
         Top             =   2550
         Width           =   11460
         _ExtentX        =   20214
         _ExtentY        =   794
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
      Begin VB.Frame FrameTab 
         BackColor       =   &H0000FF00&
         Height          =   3225
         Index           =   2
         Left            =   300
         TabIndex        =   75
         Top             =   2760
         Width           =   11670
         Begin EMS.SmartTextBox txtRecorePos 
            Height          =   315
            Left            =   1440
            TabIndex        =   81
            Top             =   750
            Width           =   3510
            _extentx        =   6191
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            maxlength       =   100
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   -1
            textfont        =   "frmACCS206.frx":0B58
            textfont        =   "frmACCS206.frx":0B84
         End
         Begin EMS.ComboSelect cboRecoreName 
            Height          =   315
            Left            =   1440
            TabIndex        =   82
            Top             =   360
            Width           =   3510
            _extentx        =   6191
            _extenty        =   556
            font            =   "frmACCS206.frx":0BB0
            rolename        =   "ผู้บันทึก"
         End
         Begin EMS.SmartTextBox txtExaminerPos 
            Height          =   315
            Left            =   1440
            TabIndex        =   85
            Top             =   1530
            Width           =   3510
            _extentx        =   6191
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   16777215
            maxlength       =   100
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   -1
            textfont        =   "frmACCS206.frx":0BDC
            textfont        =   "frmACCS206.frx":0C08
         End
         Begin EMS.ComboSelect cboExaminerName 
            Height          =   315
            Left            =   1440
            TabIndex        =   86
            Top             =   1140
            Width           =   3510
            _extentx        =   6191
            _extenty        =   556
            font            =   "frmACCS206.frx":0C34
            rolename        =   "ผู้ตรวจสอบ"
         End
         Begin EMS.SmartTextBox txtSignatoryPos3 
            Height          =   315
            Left            =   7500
            TabIndex        =   89
            Top             =   1500
            Width           =   3480
            _extentx        =   6138
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            maxlength       =   100
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   -1
            textfont        =   "frmACCS206.frx":0C60
            textfont        =   "frmACCS206.frx":0C8C
         End
         Begin EMS.SmartTextBox txtSignatoryPos1 
            Height          =   315
            Left            =   7500
            TabIndex        =   90
            Top             =   750
            Width           =   3480
            _extentx        =   6138
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   16777215
            maxlength       =   100
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   -1
            textfont        =   "frmACCS206.frx":0CB8
            textfont        =   "frmACCS206.frx":0CE4
         End
         Begin EMS.SmartTextBox txtSignatoryPos2 
            Height          =   315
            Left            =   7500
            TabIndex        =   91
            Top             =   1140
            Width           =   3480
            _extentx        =   6138
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   16777215
            maxlength       =   100
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   -1
            textfont        =   "frmACCS206.frx":0D10
            textfont        =   "frmACCS206.frx":0D3C
         End
         Begin EMS.ComboSelect cboSignatoryName 
            Height          =   315
            Left            =   7500
            TabIndex        =   92
            Top             =   390
            Width           =   3480
            _extentx        =   6138
            _extenty        =   556
            font            =   "frmACCS206.frx":0D68
            rolename        =   "ผู้ลงนาม"
         End
         Begin VB.Label Label8 
            AutoSize        =   -1  'True
            BackColor       =   &H80000013&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่งบรรทัด 3"
            Height          =   195
            Left            =   6240
            TabIndex        =   96
            Top             =   1560
            Width           =   1230
         End
         Begin VB.Label lblSaveUser 
            AutoSize        =   -1  'True
            BackColor       =   &H80000013&
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อผู้ลงนาม"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   6690
            TabIndex        =   95
            Top             =   450
            Width           =   765
         End
         Begin VB.Label lblSavePosition1 
            AutoSize        =   -1  'True
            BackColor       =   &H80000013&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่งบรรทัด 1"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   6240
            TabIndex        =   94
            Top             =   810
            Width           =   1215
         End
         Begin VB.Label lblSavePosition2 
            AutoSize        =   -1  'True
            BackColor       =   &H80000013&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่งบรรทัด 2"
            Height          =   195
            Left            =   6240
            TabIndex        =   93
            Top             =   1200
            Width           =   1230
         End
         Begin VB.Label lblAuditPosition 
            AutoSize        =   -1  'True
            BackColor       =   &H80000013&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   780
            TabIndex        =   88
            Top             =   1590
            Width           =   600
         End
         Begin VB.Label lblAuditUser 
            AutoSize        =   -1  'True
            BackColor       =   &H80000013&
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อผู้ตรวจสอบ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   420
            TabIndex        =   87
            Top             =   1200
            Width           =   960
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            BackColor       =   &H80000013&
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อผู้บันทึก"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   660
            TabIndex        =   84
            Top             =   420
            Width           =   735
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            BackColor       =   &H80000013&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   780
            TabIndex        =   83
            Top             =   810
            Width           =   600
         End
      End
      Begin VB.CheckBox ChkAll 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลือกทั้งหมด"
         Height          =   240
         Left            =   105
         TabIndex        =   15
         Top             =   180
         Width           =   1230
      End
      Begin GridEX20.GridEX grdData 
         Height          =   1995
         Left            =   90
         TabIndex        =   16
         Top             =   510
         Width           =   11520
         _ExtentX        =   20320
         _ExtentY        =   3519
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         MethodHoldFields=   -1  'True
         ForeColorInfoText=   255
         BackColorInfoText=   15649962
         GroupByBoxInfoText=   "ลากหัวคอลัมน์มาวางที่นี่ เพื่อจัดแสดงข้อมูลเป็นกลุ่ม"
         GroupByBoxVisible=   0   'False
         BackColorGBBox  =   15649962
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmACCS206.frx":0D94
         FormatStyle(2)  =   "frmACCS206.frx":0E74
         FormatStyle(3)  =   "frmACCS206.frx":0FD0
         FormatStyle(4)  =   "frmACCS206.frx":1080
         FormatStyle(5)  =   "frmACCS206.frx":1134
         FormatStyle(6)  =   "frmACCS206.frx":120C
         ImageCount      =   0
         PrinterProperties=   "frmACCS206.frx":12C4
      End
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   375
         Left            =   120
         TabIndex        =   2
         Top             =   6165
         Width           =   11535
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9480
            TabIndex        =   8
            TabStop         =   0   'False
            Top             =   60
            Width           =   1935
            _extentx        =   3413
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   16777215
            disableforecolor=   0
            enabled         =   0   'False
            maxlength       =   0
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS206.frx":149C
            textfont        =   "frmACCS206.frx":14C8
            alignment       =   2
            alignment       =   2
         End
         Begin EMS.SmartTextBox txtUpdateUser 
            Height          =   315
            Left            =   6360
            TabIndex        =   9
            TabStop         =   0   'False
            Top             =   60
            Width           =   1935
            _extentx        =   3413
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   16777215
            disableforecolor=   0
            enabled         =   0   'False
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS206.frx":14F4
            textfont        =   "frmACCS206.frx":1520
         End
         Begin EMS.SmartTextBox txtCreateDate 
            Height          =   315
            Left            =   3480
            TabIndex        =   10
            TabStop         =   0   'False
            Top             =   60
            Width           =   1935
            _extentx        =   3413
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   16777215
            disableforecolor=   0
            enabled         =   0   'False
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS206.frx":154C
            textfont        =   "frmACCS206.frx":1578
            alignment       =   2
            alignment       =   2
         End
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   600
            TabIndex        =   11
            TabStop         =   0   'False
            Top             =   60
            Width           =   1935
            _extentx        =   3413
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   16777215
            disableforecolor=   0
            enabled         =   0   'False
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS206.frx":15A4
            textfont        =   "frmACCS206.frx":15D0
         End
         Begin VB.Label lblCreateUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   195
            Index           =   0
            Left            =   60
            TabIndex        =   6
            Top             =   60
            Width           =   435
         End
         Begin VB.Label lblCreateDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   195
            Index           =   1
            Left            =   2760
            TabIndex        =   5
            Top             =   60
            Width           =   645
         End
         Begin VB.Label lblUpdateDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   195
            Left            =   8520
            TabIndex        =   4
            Top             =   60
            Width           =   885
         End
         Begin VB.Label lblUpdateUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   195
            Left            =   5640
            TabIndex        =   3
            Top             =   60
            Width           =   675
         End
      End
      Begin VB.Label lblBudgetYear 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   14.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   360
         Left            =   8490
         TabIndex        =   77
         Top             =   120
         Width           =   3120
      End
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10520
      TabIndex        =   79
      Top             =   6630
      Width           =   1185
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10520
      TabIndex        =   0
      Top             =   6630
      Width           =   1185
   End
End
Attribute VB_Name = "frmACCS206"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As ClsLockUI
Private Const MODULE_NAME = "frmACCS206"
Private Const SCREEN_ID = "ACCS206"
Private Const TITLE_NAME = "การแจ้งหนี้ค่าเช่าเครื่องจักรกล"

Private Const MENU_NAME_0 = " ข้อมูลใบแจ้งหนี้ค่าเช่า "
Private Const MENU_NAME_1 = "รายละเอียดค่าเช่า"
Private Const MENU_NAME_2 = "ผู้ลงนาม"

Private Const C_SUM_RECORD_FLAG As String = "Y"

Private Enum COL
   CHK = 0
   INV_DOC_DATE
   DUE_DATE
   RENT_MONTH_NAME
   INV_DOC_NO
   RENTER_FULLNAME
   TASK_NAME
   ALL_AMT
   STEP_FLAG_NAME
   SUM_RECORD_FLAG
   INV_ID
   SEND_RENT_ID
   ORG_ID
   Org_FullName
   ORG_ADDR
   org_addr_no
   org_addr_moo
   org_addr_building
   org_addr_road
   org_addr_tumbon
   org_addr_amphur
   org_addr_postcode
   org_prv_name
   org_prv_code
   Org_Tel
   ORG_FAX
   ORG_TAX_ID
   renter_id
   RENTER_ADDR
   RENTER_TEL
   RENTER_FAX
   doc_date
   doc_no
   REC_NAME
   REC_POS
   examiner_name
   examiner_pos
   signatory_name
   signatory_pos1
   signatory_pos2
   signatory_pos3
   SEND_DATE
   RENT_MONEY_NAME
   W_SEQ_NO
   V_SEQ_NO
   C_SEQ_NO
   O_SEQ_NO
   S_SEQ_NO
   FINE_SEQ_NO
   W_AMT
   V_AMT
   C_AMT
   O_AMT
   S_AMT
   FINE_AMT
   VAT_PERCENT
   VAT_AMT
   SUM_AMT
   STEP_FLAG
   create_user
   create_datetime
   update_user
   update_datetime
   to_name
   RENT_ORG_ID
   RENT_ORG_NAME
   RENT_YEAR
   RENT_BG_YEAR
   count
End Enum

Private Enum Date_ACCS201
   STARTDATE = 0
   endDate = 1
End Enum

Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Private iMode As Enum_ScrMode
Private bFromLoad As Boolean

Private sINV_DOC_DATE_FR As String
Private sINV_DOC_DATE_TO As String
Private sINV_DOC_NO As String
Private sDOC_NO As String
Private sDOC_DATE_FR As String
Private sDOC_DATE_TO As String
Private sINV_ID As String
Private sORG_ID As String
Private sORG_TASK As String
Private sRENT_ORG_ID As String
Private sRENTER_ID As String
Private sSTEP_FLAG As String
Private sBUDGET_YEAR As String
Private sRENT_MONTH As String
Private sRENT_YEAR As String
Private countChkGrid As Long
Private bFromS215 As Boolean
Private bFromS251 As Boolean
Private bFromM201 As Boolean

Public Property Let pFrom201(val As Boolean)
   bFromM201 = val
End Property

Public Property Let pFrom251(val As Boolean)
   bFromS251 = val
End Property

Public Property Let pFrom215(val As Boolean)
   bFromS215 = val
End Property

Public Property Let INV_DOC_DATE_FR(val As String)
   sINV_DOC_DATE_FR = val
End Property

Public Property Let INV_DOC_DATE_TO(val As String)
   sINV_DOC_DATE_TO = val
End Property

Public Property Let pDOC_DATE_FR(val As String)
   sINV_DOC_DATE_FR = val
End Property

Public Property Let pDOC_DATE_TO(val As String)
   sINV_DOC_DATE_TO = val
End Property

Public Property Let pINV_ID(val As String)
   sINV_ID = val
End Property

Public Property Let pINV_DOC_NO(val As String)
   sINV_DOC_NO = val
End Property

Public Property Let pDOC_NO(val As String)
   sDOC_NO = val
End Property

Public Property Let pORG_ID(val As String)
   sORG_ID = val
End Property

Public Property Let pRENT_ORG_ID(val As String)
   sRENT_ORG_ID = val
End Property

Public Property Let pRENTER_ID(val As String)
   sRENTER_ID = val
End Property

Public Property Let pSTEP_FLAG(val As String)
   sSTEP_FLAG = val
End Property

Public Property Let pBUDGET_YEAR(val As String)
   sBUDGET_YEAR = val
End Property

Public Property Let pORG_TASK(val As String)
   sORG_TASK = val
End Property

Public Property Let pRENT_MONTH(val As String)
   sRENT_MONTH = val
End Property

Public Property Let pRENT_YEAR(val As String)
   sRENT_YEAR = val
End Property

Private Sub DoExit()
On Error GoTo ErrHandle
   
   If bFromS251 Then
      frmACCS251.FrmMainMenu = bFromM201
      Call Openform_Child(frmACCS251)
   End If
   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub ListCheckBox(ByVal mCase As Integer)
On Error GoTo ErrHandle

  
  mCGridEX.Rebind
  
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ListCheckBox")
   err.Raise gErrhandler.LastErrNo, "ListCheckBox", gErrhandler.LastErrMsg
End Sub

Private Sub Set_TabMenu()
On Error GoTo ErrHandle

   Dim iX As Integer
   
   With stbMainMenu
      Call .AddMenu(MENU_NAME_0)
      Call .AddMenu(MENU_NAME_1)
      Call .AddMenu(MENU_NAME_2)

   End With
   stbMainMenu.Left = 100
   
   stbMainMenu.ZOrder (1)
   For iX = 0 To FrameTab.count - 1
      FrameTab(iX).Visible = False
      FrameTab(iX).Left = 100
      FrameTab(iX).Top = 2900
      FrameTab(iX).Width = 11550
      FrameTab(iX).Height = 3300
      FrameTab(iX).BackColor = &HE8EFE0
   Next
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Set_TabMenu")
   err.Raise gErrhandler.LastErrNo, "Set_TabMenu", gErrhandler.LastErrMsg
End Sub

Private Sub SetTab()
On Error GoTo ErrHandle

   stbMainMenu.DrawImage
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTab")
   err.Raise gErrhandler.LastErrNo, "SetTab", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid()
   On Error GoTo ErrHandle
   Dim m_ColCount    As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth  As Long
   Dim mFmtCondi As JSFmtCondition

   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, False)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditCheckBox, "", 8, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่แจ้งหนี้", 20, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ครบกำหนดชำระ", 30, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเช่าของเดือน/ปี", 30, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ใบแจ้งหนี้เลขที่", 30, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้เช่า", 50, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทงาน", 20, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่แจ้งหนี้", 30, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นตอน", 30, jgexAlignLeft)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "SUM_RECORD_FLAG", 0, jgexAlignLeft, , , False)
   
   m_TotalWidth = 200
   
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)

   Call mCArray.Init(COL.count)
   Call mCGridEX.InitObject(grdData, mCArray, , False)

   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True
   grdData.AllowEdit = False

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

Private Sub cboExaminerName_Change()
On Error GoTo ErrHandle

   txtExaminerPos.Text = cboExaminerName.Text2
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboExaminerName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboExaminerName_Click()
On Error GoTo ErrHandle

   txtExaminerPos.Text = cboExaminerName.Text2
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboExaminerName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboRecoreName_Change()
On Error GoTo ErrHandle
   
   txtRecorePos.Text = cboRecoreName.Text2
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboRecoreName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboRecoreName_Click()
On Error GoTo ErrHandle

   txtRecorePos.Text = cboRecoreName.Text2
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboRecoreName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboSignatoryName_Change()
On Error GoTo ErrHandle

   txtSignatoryPos1.Text = cboSignatoryName.Text2
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboSignatoryName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboSignatoryName_Click()
On Error GoTo ErrHandle

   txtSignatoryPos1.Text = cboSignatoryName.Text2
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboSignatoryName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ChkAll_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If mLock.IsFilling Then GoTo BEFORE_EXIT
   
   
   Dim i As Long
   Dim Row As Long
   Row = grdData.Row
   For i = 1 To mCArray.ItemCount - 1
      mCArray(i, COL.CHK) = ChkAll.value
   Next i
   mCGridEX.Rebind
   grdData.Row = Row
   Call FocusGrid_ModeEdit(False)
   

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "ChkAll_Click")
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
   Dim Row As Long
   
   Row = grdData.Row
   Call ClearData
   If Not A2_LstInvoice Then GoTo BEFORE_EXIT
   Call SetButton(Ready)
   grdData.Row = Row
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

Private Sub cmdCancelProcess_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If MsgBox(GetMsg(Confirmation, "ยกเลิกประมวลผลใบแจ้งหนี้"), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) <> vbYes Then
      GoTo BEFORE_EXIT
   End If
   
   If Not A2_CancelProcess Then
      GoTo BEFORE_EXIT
   Else
      Call ClearData
      Call SetButton(Initial)
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelProcess_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDetail_Click()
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
         frm2.P_DOC_TYPE = "A200"
         frm2.P_DOC_ID = mCArray(grdData.Row, COL.INV_ID)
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
   Call gErrhandler.LogError(MODULE_NAME, "cmdDetail_Click")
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

   countChkGrid = 0
   Call SetButton(edit)
   mLock.UnlockUI
   Call stbMainMenu.Click_Tab(2)
   If cboRecoreName.Enabled And cboRecoreName.Visible Then cboRecoreName.SetFocus
   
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

Private Function AddVar_Upd(pSASD As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim sInvId As String
Dim count As Long

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REC_NAME", Trim$(cboRecoreName.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REC_POS", Trim$(txtRecorePos.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EXAMINER_NAME", Trim$(cboExaminerName.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EXAMINER_POS", Trim$(txtExaminerPos.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SIGNATORY_NAME", Trim$(cboSignatoryName.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SIGNATORY_POS1", Trim$(txtSignatoryPos1.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SIGNATORY_POS2", Trim$(txtSignatoryPos2.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SIGNATORY_POS3", Trim$(txtSignatoryPos3.Text)) Then GoTo BEFORE_EXIT
   count = 0
   For i = 0 To mCArray.ItemCount - 1
      If val(mCArray(i + 1, COL.CHK)) <> 0 Then
         sInvId = mCArray(i + 1, COL.INV_ID)
         If Not SASDAddVar_Array(gSaSc, pSASD, "INV_ID", sInvId, count) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "ORG_ID", mCArray(i + 1, COL.ORG_ID), count) Then GoTo BEFORE_EXIT
         count = count + 1
         
         
         If mCArray(i + 1, COL.ORG_ID) <> gUser.ORG_ID And iMode = edit Then
            Call GetResMsg(0, "ไม่สามารถแก้ไขรายการของหน่วยงานอื่นได้ ", , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If grdData.Enabled Then grdData.SetFocus
            grdData.COL = 1
            grdData.Row = i + 1
            GoTo BEFORE_EXIT
         End If
         
         
      End If
   Next i
   
   If Not SASDAddVar(gSaSc, pSASD, "RECORD_COUNT", count) Then GoTo BEFORE_EXIT
   
   
   If count = 0 Then
      If iMode = edit Then
         Call GetResMsg(0, "กรุณาเลือกรายการที่ต้องการแก้ไข อย่างน้อย 1 รายการ", , vbExclamation, MSG_TITLE_EXCLAMATION)
      Else
         Call GetResMsg(0, "กรุณาเลือกรายการที่ต้องการพิมพ์ อย่างน้อย 1 รายการ", , vbExclamation, MSG_TITLE_EXCLAMATION)
      End If
      mLock.UnlockUI
      If grdData.Enabled Then grdData.SetFocus
      grdData.COL = 1
      GoTo BEFORE_EXIT
   End If
   
   
   AddVar_Upd = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVar_Upd")
   err.Raise gErrhandler.LastErrNo, "AddVar_Upd", gErrhandler.LastErrMsg
End Function

Private Function AddVar_Cancel(pSASD As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim sInvId As String
Dim count As Long

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUserName) Then GoTo BEFORE_EXIT
  
   count = 0
   For i = 0 To mCArray.ItemCount - 1
      If val(mCArray(i + 1, COL.CHK)) <> 0 Then
         sInvId = mCArray(i + 1, COL.INV_ID)
         If Not SASDAddVar_Array(gSaSc, pSASD, "INV_ID", sInvId, count) Then GoTo BEFORE_EXIT
         count = count + 1
                  
         If mCArray(i + 1, COL.ORG_ID) <> gUser.ORG_ID And iMode = edit Then
            Call GetResMsg(0, "ไม่สามารถยกเลิกประมวลผลรายการของหน่วยงานอื่นได้ ", , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If grdData.Enabled Then grdData.SetFocus
            grdData.COL = 1
            grdData.Row = i + 1
            GoTo BEFORE_EXIT
         End If
      End If
   Next i
   
   If Not SASDAddVar(gSaSc, pSASD, "RECORD_COUNT", count) Then GoTo BEFORE_EXIT
   
   
   If count = 0 Then
      Call GetResMsg(0, "กรุณาเลือกรายการที่ต้องการยกเลิกประมวลผล อย่างน้อย 1 รายการ", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If grdData.Enabled Then grdData.SetFocus
      grdData.COL = 1
      GoTo BEFORE_EXIT
   End If
   
   
   AddVar_Cancel = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVar_Cancel")
   err.Raise gErrhandler.LastErrNo, "AddVar_Cancel", gErrhandler.LastErrMsg
End Function

Private Function A2_UpdInvoice() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long

   pSASD = gSaSc.SASDAlloc
   If Not AddVar_Upd(pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A2_UpdInvoice", pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSaSc, rcode, , , False) Then GoTo BEFORE_EXIT
   Call GetResMsg(0, GetMsg(Edit_Data_Ready), , vbInformation, MSG_TITLE_INFORMATION)
   A2_UpdInvoice = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_UpdInvoice")
   err.Raise gErrhandler.LastErrNo, "A2_UpdInvoice", gErrhandler.LastErrMsg
End Function
Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim Row As Long
   Row = grdData.Row
   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not A2_UpdInvoice Then GoTo BEFORE_EXIT
   If Not A2_LstInvoice Then GoTo BEFORE_EXIT
   Call SetButton(Ready)
   grdData.Row = Row
   Call FocusGrid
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

   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim frm As frmACCS206s


   Set frm = New frmACCS206s
   
'   frm.pINV_DOC_DATE_FR = sINV_DOC_DATE_FR
'   frm.pINV_DOC_DATE_TO = sINV_DOC_DATE_TO
'   frm.pINV_DOC_NO = sINV_DOC_NO
'   frm.pDOC_NO = sDOC_NO
'   frm.pDOC_DATE_FR = sDOC_DATE_FR
'   frm.pDOC_DATE_TO = sDOC_DATE_TO
'   frm.pORG_ID = sORG_ID
'   frm.pRENTER_ID = sRENTER_ID
'   frm.pSTEP_FLAG = sSTEP_FLAG
   
   Load frm
   frm.Show vbModal
   
   If frm.Cancel Then GoTo BEFORE_EXIT
   
   
   sINV_DOC_DATE_FR = frm.pINV_DOC_DATE_FR
   sINV_DOC_DATE_TO = frm.pINV_DOC_DATE_TO
   sINV_DOC_NO = frm.pINV_DOC_NO
   sDOC_NO = frm.pDOC_NO
   sDOC_DATE_FR = frm.pDOC_DATE_FR
   sDOC_DATE_TO = frm.pDOC_DATE_TO
   sORG_ID = frm.pORG_ID
   sRENTER_ID = frm.pRENTER_ID
   sSTEP_FLAG = frm.pSTEP_FLAG
   sBUDGET_YEAR = frm.pBUDGET_YEAR
   sRENT_MONTH = frm.pRENT_MONTH
   sRENT_YEAR = frm.pRENT_YEAR
   sRENT_ORG_ID = frm.pRENT_ORG_ID
   sORG_TASK = frm.pORG_TASK
   
   If Not A2_LstInvoice Then
      Call SetButton(Initial)
      GoTo BEFORE_EXIT
   End If
   Call SetButton(Ready)
   Call FocusGrid
   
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
Private Sub SetTabIndex()
On Error GoTo ErrHandle
Dim i As Long
   
   lblBudgetYear.Caption = "ปีงบประมาณปัจจุบัน " & gUser.Default_Budget_Year
   
   cmdAdd.TabIndex = i
   i = i + 1
   cmdEdit.TabIndex = i
   i = i + 1
   cmdSearch.TabIndex = i
   i = i + 1
   cmdPrint.TabIndex = i
   i = i + 1
   cmdSave.TabIndex = i
   i = i + 1
   cmdCancel.TabIndex = i
   i = i + 1
   cmdExit.TabIndex = i
   i = i + 1
   
   ChkAll.TabIndex = i
   i = i + 1
   grdData.TabIndex = i
   i = i + 1
   cboRecoreName.TabIndex = i
   i = i + 1
   txtRecorePos.TabIndex = i
   i = i + 1
   cboExaminerName.TabIndex = i
   i = i + 1
   txtExaminerPos.TabIndex = i
   i = i + 1
   cboSignatoryName.TabIndex = i
   i = i + 1
   txtSignatoryPos1.TabIndex = i
   i = i + 1
   txtSignatoryPos2.TabIndex = i
   i = i + 1
   txtSignatoryPos3.TabIndex = i
   i = i + 1
   
   lblVatPercent.Caption = "ภาษีมูลค่าเพิ่ม"
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New ClsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   
   Me.tag = SCREEN_ID
   cmdAdd.tag = "PROCESS"
   cmdEdit.tag = "EDIT"
   cmdSearch.tag = "SEARCH"
   cmdPrint.tag = "PRINT"
   cmdCancelProcess.tag = "CANCEL_PROCESS"
   
   Call InitForm_Style(Me, True, True)
   Call initGrid
   bFromLoad = True
   Call InitCboOffice
   Call Set_TabMenu
   stbMainMenu.ShowMenu
   Call mLock.UnlockUI
   stbMainMenu.Selected(0) = True
   Call SetTabIndex
   Call SetButton(Initial)
   
   If bFromS215 Then
      If Not A2_LstInvoice Then GoTo BEFORE_EXIT
      iMode = Ready
      Call FocusGrid
      Call SetButton(Ready)
      cmdAdd.Visible = False
      cmdEdit.Visible = False
      cmdCancelProcess.Visible = False
      cmdSearch.Visible = False
   ElseIf sINV_DOC_DATE_FR <> "" Then
      sORG_ID = gUser.ORG_ID
      If Not A2_LstInvoice Then GoTo BEFORE_EXIT
      Call SetButton(Ready)
      Call FocusGrid
   End If
   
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
Private Sub InitCboOffice()
On Error GoTo ErrHandle

   cboExaminerName.Clone = gCboOfficer
   cboExaminerName.LockLevel = cbsOffice
   cboRecoreName.Clone = gCboOfficer
   cboRecoreName.LockLevel = cbsOffice
   cboSignatoryName.Clone = gCboOfficer
   cboSignatoryName.LockLevel = cbsOffice
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitCboOffice")
   err.Raise gErrhandler.LastErrNo, "InitCboOffice", gErrhandler.LastErrMsg
End Sub
Private Sub Form_Activate()
On Error GoTo ErrHandle


   Call SetTab
   Call Refresh_Tab_Control(Me)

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


Private Function CountChkbox() As Long
On Error GoTo ErrHandle
   
   Dim i As Long
   Dim count As Long
   count = 0
   For i = 0 To mCArray.ItemCount
      
      If val(mCArray(i, COL.CHK)) <> 0 Then
         count = count + 1
      End If
   Next i
   CountChkbox = count
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CountChkbox")
   err.Raise gErrhandler.LastErrNo, "CountChkbox", gErrhandler.LastErrMsg
End Function

Private Sub FocusGrid_ModeEdit(Optional bChkMode As Boolean = True)
On Error GoTo ErrHandle
   Dim Row As Long
   If bChkMode Then
      If (iMode <> edit Or CountChkbox > 1) Then GoTo BEFORE_EXIT
   End If
   
   Row = grdData.Row
   cboRecoreName.Text = mCArray(Row, COL.REC_NAME)
   txtRecorePos.Text = mCArray(Row, COL.REC_POS)
   cboExaminerName.Text = mCArray(Row, COL.examiner_name)
   txtExaminerPos.Text = mCArray(Row, COL.examiner_pos)
   cboSignatoryName.Text = mCArray(Row, COL.signatory_name)
   txtSignatoryPos1.Text = mCArray(Row, COL.signatory_pos1)
   txtSignatoryPos2.Text = mCArray(Row, COL.signatory_pos2)
   txtSignatoryPos3.Text = mCArray(Row, COL.signatory_pos3)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FocusGrid_ModeEdit")
   err.Raise gErrhandler.LastErrNo, "FocusGrid_ModeEdit", gErrhandler.LastErrMsg
End Sub

Private Sub FocusGrid()
On Error GoTo ErrHandle
   
   Dim Row As Long
   Row = grdData.Row
   If iMode <> Ready Then GoTo BEFORE_EXIT
   If mCArray.ItemCount <= 0 Or Row < 1 Then GoTo BEFORE_EXIT
   If grdData.Row = grdData.ItemCount Then GoTo BEFORE_EXIT
   
   txtInvDocNo.Text = mCArray(Row, COL.INV_DOC_NO)
   txtInvDate.Text = mCArray(Row, COL.INV_DOC_DATE)
   txtRentMonthName.Text = mCArray(Row, COL.RENT_MONTH_NAME)
   txtInvBgYear.Text = mCArray(Row, COL.RENT_BG_YEAR)
   txtInvOrgFullName.Text = mCArray(Row, COL.Org_FullName)
   txtInvOrgAddress.Text = mCArray(Row, COL.ORG_ADDR)
   txtInvOrgTelNo.Text = mCArray(Row, COL.Org_Tel)
   txtOrgFaxNo.Text = mCArray(Row, COL.ORG_FAX)
   txtInvOrgTax.Text = Format_TaxId(mCArray(Row, COL.ORG_TAX_ID))
   txtRenterFullName.Text = mCArray(Row, COL.RENTER_FULLNAME)
   txtRenterAddress.Text = mCArray(Row, COL.RENTER_ADDR)
   txtRenterTelNo.Text = mCArray(Row, COL.RENTER_TEL)
   txtRenterFaxNo.Text = mCArray(Row, COL.RENTER_FAX)
   txtRenterDocNo.Text = mCArray(Row, COL.doc_no)
   txtRenterDocDate.Text = mCArray(Row, COL.doc_date)
   txtRenterDueDate.Text = mCArray(Row, COL.DUE_DATE)
   txtWSeqNo.Text = mCArray(Row, COL.W_SEQ_NO)
   txtWAmt.Text = mCArray(Row, COL.W_AMT)
   txtVSeqNo.Text = mCArray(Row, COL.V_SEQ_NO)
   txtVAmt.Text = mCArray(Row, COL.V_AMT)
   txtCSeqNo.Text = mCArray(Row, COL.C_SEQ_NO)
   txtCAmt.Text = mCArray(Row, COL.C_AMT)
   txtOSeqNo.Text = mCArray(Row, COL.O_SEQ_NO)
   txtOAmt.Text = mCArray(Row, COL.O_AMT)
   txtSSeqNo.Text = mCArray(Row, COL.S_SEQ_NO)
   txtSAmt.Text = mCArray(Row, COL.S_AMT)
   txtFineSeqNo.Text = mCArray(Row, COL.FINE_SEQ_NO)
   txtFineAmt.Text = mCArray(Row, COL.FINE_AMT)
   txtSumAmt.Text = mCArray(Row, COL.SUM_AMT)
   txtSendDate.Text = mCArray(Row, COL.SEND_DATE)
   lblVatPercent.Caption = "ภาษีมูลค่าเพิ่ม"
   If StrToDbl(mCArray(Row, COL.VAT_PERCENT)) > 0 Then
      lblVatPercent.Caption = lblVatPercent.Caption & " " & mCArray(Row, COL.VAT_PERCENT) & " %"
   End If
   
   txtVatAmt.Text = mCArray(Row, COL.VAT_AMT)
   txtAllAmt.Text = Format_Money(mCArray(Row, COL.SUM_AMT) + StrToDbl(txtVatAmt.Text))
   cboRecoreName.Text = mCArray(Row, COL.REC_NAME)
   txtRecorePos.Text = mCArray(Row, COL.REC_POS)
   cboExaminerName.Text = mCArray(Row, COL.examiner_name)
   txtExaminerPos.Text = mCArray(Row, COL.examiner_pos)
   cboSignatoryName.Text = mCArray(Row, COL.signatory_name)
   txtSignatoryPos1.Text = mCArray(Row, COL.signatory_pos1)
   txtSignatoryPos2.Text = mCArray(Row, COL.signatory_pos2)
   txtSignatoryPos3.Text = mCArray(Row, COL.signatory_pos3)

   txtCreateUser.Text = mCArray(Row, COL.create_user)
   txtCreateDate.Text = mCArray(Row, COL.create_datetime)
   txtUpdateUser.Text = mCArray(Row, COL.update_user)
   txtUpdateDate.Text = mCArray(Row, COL.update_datetime)
   txtRentOrgName.Text = mCArray(Row, COL.RENT_ORG_NAME)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FocusGrid")
   err.Raise gErrhandler.LastErrNo, "FocusGrid", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   
   Set mCArray = Nothing
   Set mCGridEX = Nothing
   Set frmACCS206 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If grdData.Row = grdData.ItemCount Then
      GoTo BEFORE_EXIT
   End If
   
   If Not ChkAll.Enabled Then GoTo BEFORE_EXIT
   If grdData.COL <> COL.CHK + 1 Then GoTo BEFORE_EXIT
   Call mCGridEX.RefreshRowIndex(grdData.Row)
   
   If val(grdData.value(COL.CHK + 1)) <> 0 Then
      Call FocusGrid_ModeEdit
      If CountChkbox = mCArray.ItemCount Then ChkAll.value = vbChecked
   Else
      ChkAll.value = vbUnchecked
   End If
   
BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_Click")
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

Private Sub grdData_SelectionChange()
If mCArray(grdData.Row, COL.STEP_FLAG) = "A" Then
      cmdDetail.Visible = True
      cmdDetail.Enabled = True
   Else
    cmdDetail.Visible = False
      cmdDetail.Enabled = False
   End If
End Sub

Private Sub stbMainMenu_Click(Index As Integer)
On Error GoTo ErrHandle
Dim iX As Integer
    
    If Not mLock.LockUI Then
        Exit Sub
    End If
   
   For iX = 0 To FrameTab.count - 1
      FrameTab(iX).Visible = False
   Next
   
   FrameTab(Index).Visible = True

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "stbMainMenu_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


'=================================== Button ===================================
Private Sub OnCmdProcessClick()
On Error GoTo ErrHandle

   Dim frm As frmACCS207
   If Not mLock.LockUI Then
      Exit Sub
   End If

   sINV_DOC_DATE_FR = ""
   sINV_DOC_DATE_TO = ""
   sINV_DOC_NO = ""
   sDOC_NO = ""
   sDOC_DATE_FR = ""
   sDOC_DATE_TO = ""
   sORG_ID = ""
   sRENTER_ID = ""
   sSTEP_FLAG = ""
   sBUDGET_YEAR = ""
   sRENT_MONTH = ""
   sRENT_YEAR = ""
   sRENT_ORG_ID = ""
   sORG_TASK = ""
   sINV_ID = ""
   
   cmdAdd.Enabled = False
   Set frm = New frmACCS207
   Call Openform_Child(frm, frmMain.hwnd, True)
   cmdAdd.Enabled = cBoolTag(cmdAdd.tag)
   Unload Me
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnCmdProcessClick")
   err.Raise gErrhandler.LastErrNo, "OnCmdProcessClick", gErrhandler.LastErrMsg
End Sub

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle

  Call OnCmdProcessClick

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

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim errCode As Long
   Dim mclsRep As clsReport
   Dim frm As frmACCS206p
   Dim bFormal As Boolean
   Dim bThaiNumber As Boolean
   Dim mPrintRefDocNo As String
   Set frm = New frmACCS206p

   Dim pSASD As Long
   Dim rcode As Long


   pSASD = gSaSc.SASDAlloc
      
   If Not AddVar_Upd(pSASD) Then GoTo BEFORE_EXIT
   
    If MsgBox("ต้องการให้แสดงข้อความ อ้างอิงสัญญาเช่าเลขที่ ด้วยหรือไม่", vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
      mPrintRefDocNo = "N"
   Else
       mPrintRefDocNo = "Y"
   End If
   
   'Load frm
   'frm.Show vbModal

   'If frm.pCancel Then GoTo BEFORE_EXIT
   'bFormal = frm.pFormal
   'bThaiNumber = frm.pFontThai
   bFormal = False
   bThaiNumber = False
   
   Load frmPreview
   Set mclsRep = New clsRptACCF202
   Set mclsRep.VSPrinter = frmPreview.mSVSP
   Call mclsRep.AddParam(pSASD, "PSASD")
   Call mclsRep.AddParam(bThaiNumber, "THAI_NUMBER")
   Call mclsRep.AddParam(bFormal, "FORMAL")
   Call mclsRep.AddParam(mPrintRefDocNo, "PRINT_REF_DOC_NO")
   If Not mclsRep.Previews(errCode) Then GoTo BEFORE_EXIT
   Call Openform_Child(frmPreview, frmMain.hwnd, True)
   
   

BEFORE_EXIT:
   Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrint_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub cmdEditUser_Click()
On Error GoTo ErrHandle
'Dim frm As frmACCS203
'   If Not mLock.LockUI Then
'      Exit Sub
'   End If
'
'   Set frm = New frmACCS203
'   frm.gOPTION_STATUS = True
'
'   Load frm
'   frm.Show vbModal
'
'   Unload frm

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
Private Sub EnableControl(value As Boolean)
On Error GoTo ErrHandle
   
   ChkAll.Enabled = value
   cboExaminerName.Enabled = value
   cboRecoreName.Enabled = value
   cboSignatoryName.Enabled = value
   txtRecorePos.Locked = Not value
   txtExaminerPos.Locked = Not value
   txtSignatoryPos1.Locked = Not value
   txtSignatoryPos2.Locked = Not value
   txtSignatoryPos3.Locked = Not value
   grdData.AllowEdit = value
   grdData.Enabled = value
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EnableControl")
   err.Raise gErrhandler.LastErrNo, "EnableControl", gErrhandler.LastErrMsg
End Sub

Private Sub SetButton(sMode As Enum_ScrMode)
On Error GoTo ErrHandle
      
   If sMode = Ready And mCArray.ItemCount <= 0 Then sMode = Initial
      
   Call SetMode(Me, sMode)
   Select Case sMode
      
      Case Initial
            If Not bFromS215 Then Call ClearData
            Call EnableControl(False)
            grdData.Enabled = True
            cmdCancelProcess.Visible = False
            cmdDetail.Visible = False
            cmdDetail.Enabled = False
            
            
      Case Add, edit
         cmdCancelProcess.Visible = False
         cmdDetail.Visible = False
         cmdDetail.Enabled = False
         If sMode = edit Then
               Call EnableControl(True)
         Else
               Call EnableControl(False)
         End If
         
      Case Ready
         Call EnableControl(False)
         cmdCancelProcess.Visible = True
         
         grdData.Enabled = True
         grdData.AllowEdit = True
         
         Call mCGridEX.Prompt_Clear
         Call mCGridEX.Prompt_Add(COL.CHK + 1)
         
         ChkAll.Enabled = True
         ChkAll.value = Unchecked
         
   End Select
   iMode = sMode
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "setBUtton")
   err.Raise gErrhandler.LastErrNo, "setBUtton", gErrhandler.LastErrMsg
End Sub


Private Function A2_CancelProcess() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   
  
   A2_CancelProcess = False
pSASD = gSaSc.SASDAlloc
   If Not AddVar_Cancel(pSASD) Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSaSc, "A2_CancelProcessInvoice", pSASD, rcode, CALL_SERVICE_TIMEOUT, Delete_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Delete(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   A2_CancelProcess = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_CancelProcess")
   err.Raise gErrhandler.LastErrNo, "A2_CancelProcess", gErrhandler.LastErrMsg
End Function

Private Function A2_LstInvoice() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim sData As String
   Dim i As Long
   Dim pCode As String
   Dim cls As clsPipeData
   Dim pData() As String
   Dim orgAddr As OrgAddressType
   
   Dim dblSumAllAmt As Double
   Dim wAmt As String
   Dim cAmt As String
   Dim vAmt As String
   Dim oAmt As String
   Dim sAmt As String
   Dim vatAmt As String
   
   mCArray.Clear
   pSASD = gSaSc.SASDAlloc
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A2_LstInvoice", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   RowCount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))
   Set cls = New clsPipeData
   Call cls.Init(gSaSc, ColumnPipe, RowCount, COL.count, rcode)

   Call cls.SetValue(COL.INV_ID, "INV_ID")
   Call cls.SetValue(COL.RENT_MONTH_NAME, "RENT_MONTH_NAME")
   Call cls.SetValue(COL.INV_DOC_NO, "INV_DOC_NO")
   Call cls.SetValue(COL.INV_DOC_DATE, "INV_DOC_DATE")
   Call cls.SetValue(COL.SEND_RENT_ID, "SEND_RENT_ID")
   Call cls.SetValue(COL.ORG_ID, "ORG_ID")
   Call cls.SetValue(COL.Org_FullName, "ORG_FULLNAME")
   
   Call cls.SetValue(COL.org_addr_no, "ORG_ADDR_NO")
   Call cls.SetValue(COL.org_addr_moo, "ORG_ADDR_MOO")
   Call cls.SetValue(COL.org_addr_building, "ORG_ADDR_BUILDING")
   Call cls.SetValue(COL.org_addr_road, "ORG_ADDR_ROAD")
   Call cls.SetValue(COL.org_addr_tumbon, "ORG_ADDR_TUMBON")
   Call cls.SetValue(COL.org_addr_amphur, "ORG_ADDR_AMPHUR")
   Call cls.SetValue(COL.org_addr_postcode, "ORG_ADDR_POSTCODE")
   Call cls.SetValue(COL.org_prv_name, "ORG_PRV_NAME")
   Call cls.SetValue(COL.org_prv_code, "ORG_PRV_CODE")

   Call cls.SetValue(COL.Org_Tel, "ORG_TEL")
   Call cls.SetValue(COL.ORG_FAX, "ORG_FAX")
   Call cls.SetValue(COL.ORG_TAX_ID, "ORG_TAX_ID")
   Call cls.SetValue(COL.renter_id, "RENTER_ID")
   Call cls.SetValue(COL.RENTER_FULLNAME, "RENTER_FULLNAME")
   Call cls.SetValue(COL.RENTER_ADDR, "RENTER_ADDR")
   Call cls.SetValue(COL.RENTER_TEL, "RENTER_TEL")
   Call cls.SetValue(COL.RENTER_FAX, "RENTER_FAX")
   Call cls.SetValue(COL.DUE_DATE, "DUE_DATE")
   Call cls.SetValue(COL.doc_date, "DOC_DATE")
   Call cls.SetValue(COL.doc_no, "DOC_NO")
   Call cls.SetValue(COL.TASK_NAME, "TASK_NAME")
   Call cls.SetValue(COL.STEP_FLAG, "STEP_FLAG")
   Call cls.SetValue(COL.examiner_name, "EXAMINER_NAME")
   Call cls.SetValue(COL.examiner_pos, "EXAMINER_POS")
   Call cls.SetValue(COL.signatory_name, "SIGNATORY_NAME")
   Call cls.SetValue(COL.signatory_pos1, "SIGNATORY_POS1")
   Call cls.SetValue(COL.signatory_pos2, "SIGNATORY_POS2")
   Call cls.SetValue(COL.signatory_pos3, "SIGNATORY_POS3")
   Call cls.SetValue(COL.SEND_DATE, "SEND_DATE")
   Call cls.SetValue(COL.RENT_MONEY_NAME, "RENT_MONEY_NAME")
   Call cls.SetValue(COL.W_SEQ_NO, "W_SEQ_NO")
   Call cls.SetValue(COL.V_SEQ_NO, "V_SEQ_NO")
   Call cls.SetValue(COL.C_SEQ_NO, "C_SEQ_NO")
   Call cls.SetValue(COL.O_SEQ_NO, "O_SEQ_NO")
   Call cls.SetValue(COL.S_SEQ_NO, "S_SEQ_NO")
   Call cls.SetValue(COL.FINE_SEQ_NO, "FINE_SEQ_NO")
   Call cls.SetValue(COL.W_AMT, "W_AMT")
   Call cls.SetValue(COL.V_AMT, "V_AMT")
   Call cls.SetValue(COL.C_AMT, "C_AMT")
   Call cls.SetValue(COL.O_AMT, "O_AMT")
   Call cls.SetValue(COL.S_AMT, "S_AMT")
   Call cls.SetValue(COL.FINE_AMT, "FINE_AMT")
   Call cls.SetValue(COL.VAT_PERCENT, "VAT_PERCENT")
   Call cls.SetValue(COL.VAT_AMT, "VAT_AMT")
   Call cls.SetValue(COL.REC_NAME, "REC_NAME")
   Call cls.SetValue(COL.to_name, "TO_NAME")
   Call cls.SetValue(COL.REC_POS, "REC_POS")
   Call cls.SetValue(COL.create_user, "CREATE_USER")
   Call cls.SetValue(COL.create_datetime, "CREATE_DATETIME")
   Call cls.SetValue(COL.update_user, "UPDATE_USER")
   Call cls.SetValue(COL.update_datetime, "UPDATE_DATETIME")
   Call cls.SetValue(COL.RENT_ORG_ID, "RENT_ORG_ID")
   Call cls.SetValue(COL.RENT_ORG_NAME, "RENT_ORG_NAME")
   Call cls.SetValue(COL.RENT_YEAR, "RENT_YEAR")
   Call cls.SetValue(COL.RENT_BG_YEAR, "RENT_BG_YEAR")
   
   For i = 1 To RowCount
      ReDim pData(COL.count) As String
      pData(COL.INV_ID) = cls.GetValue(COL.INV_ID)
      pData(COL.INV_DOC_NO) = cls.GetValue(COL.INV_DOC_NO)
      pData(COL.INV_DOC_DATE) = ThaiDate(cls.GetValue(COL.INV_DOC_DATE))
      pData(COL.SEND_RENT_ID) = cls.GetValue(COL.SEND_RENT_ID)
      pData(COL.ORG_ID) = cls.GetValue(COL.ORG_ID)
      pData(COL.Org_FullName) = cls.GetValue(COL.Org_FullName)
      pData(COL.RENT_ORG_ID) = cls.GetValue(COL.RENT_ORG_ID)
      pData(COL.RENT_ORG_NAME) = cls.GetValue(COL.RENT_ORG_NAME)
      
      orgAddr.addrNo = cls.GetValue(COL.org_addr_no)
      orgAddr.addrMoo = cls.GetValue(COL.org_addr_moo)
      orgAddr.addrBuilding = cls.GetValue(COL.org_addr_building)
      orgAddr.addrRoad = cls.GetValue(COL.org_addr_road)
      orgAddr.addrTumbon = cls.GetValue(COL.org_addr_tumbon)
      orgAddr.addrAmphur = cls.GetValue(COL.org_addr_amphur)
      orgAddr.addrPostCode = cls.GetValue(COL.org_addr_postcode)
      orgAddr.addrPrvName = cls.GetValue(COL.org_prv_name)
      orgAddr.addrPrvCode = cls.GetValue(COL.org_prv_code)
      
      pData(COL.ORG_ADDR) = Format_Address(orgAddr, SHORT_ADDR)
      
      pData(COL.Org_Tel) = cls.GetValue(COL.Org_Tel)
      pData(COL.ORG_FAX) = cls.GetValue(COL.ORG_FAX)
      pData(COL.ORG_TAX_ID) = cls.GetValue(COL.ORG_TAX_ID)
      pData(COL.renter_id) = cls.GetValue(COL.renter_id)
      pData(COL.RENTER_FULLNAME) = cls.GetValue(COL.RENTER_FULLNAME)
      pData(COL.RENTER_ADDR) = cls.GetValue(COL.RENTER_ADDR)
      pData(COL.RENTER_TEL) = cls.GetValue(COL.RENTER_TEL)
      pData(COL.RENTER_FAX) = cls.GetValue(COL.RENTER_FAX)
      pData(COL.DUE_DATE) = ThaiDate(cls.GetValue(COL.DUE_DATE))
      pData(COL.doc_date) = ThaiDate(cls.GetValue(COL.doc_date))
      pData(COL.doc_no) = cls.GetValue(COL.doc_no)
      pData(COL.TASK_NAME) = cls.GetValue(COL.TASK_NAME)
      pData(COL.STEP_FLAG) = cls.GetValue(COL.STEP_FLAG)
      
      pData(COL.STEP_FLAG_NAME) = IIf(pData(COL.STEP_FLAG) = "M", "จัดทำเอกสาร", "ออกเลขแล้ว")
      
      pData(COL.REC_NAME) = cls.GetValue(COL.REC_NAME)
      pData(COL.REC_POS) = cls.GetValue(COL.REC_POS)
      pData(COL.create_user) = cls.GetValue(COL.create_user)
      pData(COL.create_datetime) = ThaiDate(cls.GetValue(COL.create_datetime))
      pData(COL.update_user) = cls.GetValue(COL.update_user)
      pData(COL.update_datetime) = ThaiDate(cls.GetValue(COL.update_datetime))
      
      
      wAmt = cls.GetValue(COL.W_AMT)
      cAmt = cls.GetValue(COL.C_AMT)
      vAmt = cls.GetValue(COL.V_AMT)
      oAmt = cls.GetValue(COL.O_AMT)
      sAmt = cls.GetValue(COL.S_AMT)
      vatAmt = cls.GetValue(COL.VAT_AMT)
      
      pData(COL.to_name) = cls.GetValue(COL.to_name)
      pData(COL.examiner_name) = cls.GetValue(COL.examiner_name)
      pData(COL.examiner_pos) = cls.GetValue(COL.examiner_pos)
      pData(COL.signatory_name) = cls.GetValue(COL.signatory_name)
      pData(COL.signatory_pos1) = cls.GetValue(COL.signatory_pos1)
      pData(COL.signatory_pos2) = cls.GetValue(COL.signatory_pos2)
      pData(COL.signatory_pos3) = cls.GetValue(COL.signatory_pos3)
      pData(COL.SEND_DATE) = ThaiDate(cls.GetValue(COL.SEND_DATE))
      pData(COL.RENT_MONEY_NAME) = cls.GetValue(COL.RENT_MONEY_NAME)
      pData(COL.W_SEQ_NO) = cls.GetValue(COL.W_SEQ_NO)
      pData(COL.V_SEQ_NO) = cls.GetValue(COL.V_SEQ_NO)
      pData(COL.C_SEQ_NO) = cls.GetValue(COL.C_SEQ_NO)
      pData(COL.O_SEQ_NO) = cls.GetValue(COL.O_SEQ_NO)
      pData(COL.S_SEQ_NO) = cls.GetValue(COL.S_SEQ_NO)
      pData(COL.FINE_SEQ_NO) = cls.GetValue(COL.FINE_SEQ_NO)
      pData(COL.W_AMT) = Format_Money(wAmt)
      pData(COL.V_AMT) = Format_Money(vAmt)
      pData(COL.C_AMT) = Format_Money(cAmt)
      pData(COL.O_AMT) = Format_Money(oAmt)
      pData(COL.S_AMT) = Format_Money(sAmt)
      pData(COL.FINE_AMT) = Format_Money(cls.GetValue(COL.FINE_AMT))
      pData(COL.VAT_PERCENT) = cls.GetValue(COL.VAT_PERCENT)
      pData(COL.VAT_AMT) = Format_Money(vatAmt)
      pData(COL.SUM_AMT) = Format_Money(CDbl(wAmt) + CDbl(cAmt) + CDbl(vAmt) + CDbl(oAmt) + CDbl(sAmt))
      pData(COL.ALL_AMT) = Format_Money(CDbl(wAmt) + CDbl(cAmt) + CDbl(vAmt) + CDbl(oAmt) + CDbl(sAmt) + CDbl(vatAmt))
      pData(COL.RENT_MONTH_NAME) = cls.GetValue(COL.RENT_MONTH_NAME)
      pData(COL.RENT_BG_YEAR) = cls.GetValue(COL.RENT_BG_YEAR)
      
      dblSumAllAmt = dblSumAllAmt + (CDbl(wAmt) + CDbl(cAmt) + CDbl(vAmt) + CDbl(oAmt) + CDbl(sAmt) + CDbl(vatAmt))
      
      mCArray.Add pData
   Next i
   
   ReDim pData(COL.count) As String
   pData(COL.TASK_NAME) = "รวม"
   pData(COL.ALL_AMT) = Format_Number(dblSumAllAmt)
   pData(COL.SUM_RECORD_FLAG) = "Y"
   
   mCArray.Add pData
   
   A2_LstInvoice = True
BEFORE_EXIT:
   mCGridEX.Rebind

   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_LstInvoice")
   err.Raise gErrhandler.LastErrNo, "A2_LstInvoice", gErrhandler.LastErrMsg
End Function

Private Function AddVar(pSASD As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim sSendRentId As String
Dim count As Long

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If sRENT_ORG_ID <> "" Then
         If Not SASDAddVar(gSaSc, pSASD, "RENT_ORG_ID", sRENT_ORG_ID) Then GoTo BEFORE_EXIT
   Else
         If Not SASDAddVar(gSaSc, pSASD, "ORG_LOG_IN", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSaSc, pSASD, "ORG_TASK", sORG_TASK) Then GoTo BEFORE_EXIT
   
   If sINV_ID <> "" Then
       If Not SASDAddVar(gSaSc, pSASD, "FS_INV_ID", sINV_ID) Then GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", sORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBUDGET_YEAR) Then GoTo BEFORE_EXIT
   
   If sRENT_MONTH <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "RENT_MONTH", sRENT_MONTH) Then GoTo BEFORE_EXIT
   End If
   
  If sRENT_YEAR <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "RENT_YEAR", sRENT_YEAR) Then GoTo BEFORE_EXIT
   End If
   
   If sINV_DOC_DATE_FR <> "" Then
         If Not SASDAddVar(gSaSc, pSASD, "INV_DOC_DATE_FR", sINV_DOC_DATE_FR) Then GoTo BEFORE_EXIT
   End If
   
   If sINV_DOC_DATE_TO = "" And sINV_DOC_DATE_FR <> "" Then sINV_DOC_DATE_TO = sINV_DOC_DATE_FR
   If sINV_DOC_DATE_TO <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "INV_DOC_DATE_TO", sINV_DOC_DATE_TO) Then GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSaSc, pSASD, "DOC_DATE_FR", sDOC_DATE_FR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_DATE_TO", sDOC_DATE_TO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "INV_DOC_NO", sINV_DOC_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", sDOC_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENTER_ID", sRENTER_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "STEP_FLAG", sSTEP_FLAG) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "ORG_CENTER", gUser.ORG_CENTER) Then GoTo BEFORE_EXIT
   
   AddVar = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVar")
   err.Raise gErrhandler.LastErrNo, "AddVar", gErrhandler.LastErrMsg
End Function


Private Sub ClearData()
On Error GoTo ErrHandle
   
   Dim ctrl As control
   
   For Each ctrl In Me.Controls
      
      Call ClearControlData(ctrl)
   Next ctrl
   
   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
          
          
          
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearData")
   err.Raise gErrhandler.LastErrNo, "ClearData", gErrhandler.LastErrMsg
End Sub



Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
Dim cls As clsValidateCboOfficer
ValidateData = False
   
   If cboRecoreName.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ชื่อผู้บันทึก"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call stbMainMenu.Click_Tab(2)
      If cboRecoreName.Enabled Then cboRecoreName.SetFocus
      GoTo BEFORE_EXIT
   End If

   If txtRecorePos.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ตำแหน่งผู้บันทึก"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call stbMainMenu.Click_Tab(2)
      If txtRecorePos.Enabled Then txtRecorePos.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If cboExaminerName.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ชื่อผู้ตรวจสอบ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call stbMainMenu.Click_Tab(2)
      If cboExaminerName.Enabled Then cboExaminerName.SetFocus
      GoTo BEFORE_EXIT
   End If

   If txtExaminerPos.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ตำแหน่งผู้ตรวจสอบ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call stbMainMenu.Click_Tab(2)
      If txtExaminerPos.Enabled Then txtExaminerPos.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If cboSignatoryName.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ชื่อผู้ลงนาม"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call stbMainMenu.Click_Tab(2)
      If cboSignatoryName.Enabled Then cboSignatoryName.SetFocus
      GoTo BEFORE_EXIT
   End If

   If txtSignatoryPos1.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ตำแหน่งผู้ลงนาม 1"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call stbMainMenu.Click_Tab(2)
      If txtSignatoryPos1.Enabled Then txtSignatoryPos1.SetFocus
      GoTo BEFORE_EXIT
   End If
   Set cls = New clsValidateCboOfficer
   
   If Not cls.AddCombo(cboRecoreName, True) Then
      mLock.UnlockUI
      Call stbMainMenu.Click_Tab(2)
      If cboRecoreName.Enabled Then cboRecoreName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not cls.AddCombo(cboExaminerName, True) Then
      mLock.UnlockUI
      Call stbMainMenu.Click_Tab(2)
      If cboExaminerName.Enabled Then cboExaminerName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not cls.AddCombo(cboSignatoryName, True) Then
      mLock.UnlockUI
      Call stbMainMenu.Click_Tab(2)
      If cboSignatoryName.Enabled Then cboSignatoryName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not cls.Validate Then GoTo BEFORE_EXIT
      
      
ValidateData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function


