VERSION 5.00
Object = "{8FF4C5A0-1A0C-11D4-9A1F-EF40A7BBFB28}#1.0#0"; "VSVPort7.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMask32.ocx"
Object = "{0357D97A-FA53-484E-8B28-3B1BDAD37129}#5.2#0"; "SMTISC5.ocx"
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmEMSS803 
   Appearance      =   0  'Flat
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7095
   ClientLeft      =   -570
   ClientTop       =   2685
   ClientWidth     =   14895
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7095
   ScaleWidth      =   14895
   ShowInTaskbar   =   0   'False
   Begin SMTISC5.SmarTISc SmartTisC 
      Height          =   435
      Left            =   11940
      TabIndex        =   187
      Top             =   5940
      Visible         =   0   'False
      Width           =   615
      _ExtentX        =   1085
      _ExtentY        =   767
   End
   Begin VB.Frame fraButtom 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "Frame4"
      Height          =   360
      Left            =   90
      TabIndex        =   57
      Top             =   6660
      Width           =   11355
      Begin VB.CommandButton cmdPrint 
         Caption         =   "พิมพ์"
         Height          =   375
         Left            =   5760
         TabIndex        =   40
         Top             =   -15
         Width           =   1335
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   375
         Left            =   4320
         TabIndex        =   39
         Top             =   -15
         Width           =   1335
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ยกเลิก"
         Height          =   375
         Left            =   9990
         TabIndex        =   42
         Top             =   -15
         Width           =   1335
      End
      Begin VB.CommandButton cmdSave 
         Caption         =   "บันทึก"
         Height          =   375
         Left            =   8550
         TabIndex        =   41
         Top             =   -15
         Width           =   1335
      End
      Begin VB.CommandButton cmdDelete 
         Caption         =   "ลบ"
         Height          =   375
         Left            =   2880
         TabIndex        =   38
         Top             =   -15
         Width           =   1335
      End
      Begin VB.CommandButton cmdEdit 
         Caption         =   "แก้ไข"
         Height          =   375
         Left            =   1440
         TabIndex        =   37
         Top             =   -15
         Width           =   1335
      End
      Begin VB.CommandButton cmdAdd 
         Caption         =   "เพิ่ม"
         Height          =   375
         Left            =   0
         TabIndex        =   36
         Top             =   -15
         Width           =   1335
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "ออก"
         Height          =   375
         Left            =   9990
         TabIndex        =   43
         Top             =   -15
         Width           =   1335
      End
   End
   Begin VB.Frame fraMain 
      BackColor       =   &H00FFFFFF&
      Height          =   6765
      Left            =   60
      TabIndex        =   45
      Top             =   -150
      Width           =   11550
      Begin VB.Frame fraUserDate 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   330
         Left            =   135
         TabIndex        =   115
         Top             =   6390
         Width           =   11310
         Begin EMS.SmartTextBox txtUsrDate 
            Height          =   315
            Left            =   3960
            TabIndex        =   116
            Top             =   0
            Width           =   1635
            _ExtentX        =   2884
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "31/12/2546   23:59:59"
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
         Begin EMS.SmartTextBox txtUsrUpdateDate 
            Height          =   315
            Left            =   9675
            TabIndex        =   117
            Top             =   0
            Width           =   1635
            _ExtentX        =   2884
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "31/12/2546  23:59:59"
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
         Begin EMS.SmartTextBox txtUsrCreate 
            Height          =   315
            Left            =   1080
            TabIndex        =   118
            Top             =   0
            Width           =   1635
            _ExtentX        =   2884
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "USER LOGIN"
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
         Begin EMS.SmartTextBox txtUsrUpdate 
            Height          =   315
            Left            =   6705
            TabIndex        =   119
            Top             =   0
            Width           =   1635
            _ExtentX        =   2884
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "USER LOGIN"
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
         Begin VB.Label Label11 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่แก้ไข "
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   8280
            TabIndex        =   123
            Top             =   45
            Width           =   1365
         End
         Begin VB.Label Label10 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้แก้ไข "
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   5625
            TabIndex        =   122
            Top             =   45
            Width           =   1050
         End
         Begin VB.Label Label9 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง "
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   0
            TabIndex        =   121
            Top             =   45
            Width           =   1050
         End
         Begin VB.Label Label8 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง "
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   2790
            TabIndex        =   120
            Top             =   45
            Width           =   1140
         End
      End
      Begin VB.Frame fraBackGround 
         BackColor       =   &H00FFFFFF&
         Height          =   4785
         Left            =   90
         TabIndex        =   54
         Top             =   1590
         Width           =   11355
         Begin EMS_Control.SmartTab stbDetail 
            Height          =   330
            Left            =   45
            TabIndex        =   17
            Top             =   60
            Width           =   2670
            _ExtentX        =   4710
            _ExtentY        =   582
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
         Begin VB.Frame fra2 
            BackColor       =   &H00F6CB8E&
            Caption         =   "ประเมิน"
            Height          =   4305
            Left            =   2790
            TabIndex        =   56
            Top             =   570
            Width           =   11220
            Begin VSViewPort7LibCtl.VSViewPort VSViewPort1 
               Height          =   4095
               Left            =   90
               Negotiate       =   -1  'True
               TabIndex        =   73
               Top             =   135
               Width           =   10995
               _cx             =   19403
               _cy             =   7232
               Appearance      =   0
               BorderStyle     =   1
               Enabled         =   -1  'True
               MousePointer    =   0
               BackColor       =   -2147483633
               AutoScroll      =   -1  'True
               VirtualWidth    =   1000
               VirtualHeight   =   1000
               LargeChangeHorz =   600
               LargeChangeVert =   600
               SmallChangeHorz =   100
               SmallChangeVert =   100
               Track           =   0   'False
               MouseScroll     =   -1  'True
               ProportionalBars=   -1  'True
               FocusTrack      =   -1  'True
               FocusMarginLeft =   0
               FocusMarginTop  =   0
               Begin VB.Frame fra2_1 
                  BackColor       =   &H00FFFFFF&
                  Caption         =   "fra2_1"
                  Height          =   5085
                  Left            =   5730
                  TabIndex        =   74
                  Top             =   -780
                  Width           =   11070
                  Begin VB.Frame fraCaption 
                     BackColor       =   &H00FFFFFF&
                     Height          =   3675
                     Left            =   1110
                     TabIndex        =   152
                     Top             =   1350
                     Width           =   8925
                     Begin EMS.SmartTextBox txtCapPricePersent_1 
                        Height          =   315
                        Left            =   6540
                        TabIndex        =   172
                        Top             =   720
                        Width           =   1500
                        _ExtentX        =   2646
                        _ExtentY        =   556
                        Alignment       =   1
                        BackColor       =   14737632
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
                     Begin EMS.SmartTextBox txtCapValYear_1 
                        Height          =   315
                        Left            =   6540
                        TabIndex        =   173
                        Top             =   1710
                        Width           =   1500
                        _ExtentX        =   2646
                        _ExtentY        =   556
                        Alignment       =   1
                        BackColor       =   14737632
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
                     Begin EMS.SmartTextBox txtCapValSum_1 
                        Height          =   315
                        Left            =   6540
                        TabIndex        =   174
                        Top             =   2460
                        Width           =   1500
                        _ExtentX        =   2646
                        _ExtentY        =   556
                        Alignment       =   1
                        BackColor       =   14737632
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
                     Begin EMS.SmartTextBox txtCapVal_Kg_1 
                        Height          =   315
                        Left            =   6540
                        TabIndex        =   175
                        Top             =   3240
                        Width           =   1500
                        _ExtentX        =   2646
                        _ExtentY        =   556
                        Alignment       =   1
                        BackColor       =   14737632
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
                     Begin VB.Label lblCap 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H00FFFFFF&
                        Caption         =   "บาท"
                        Height          =   315
                        Index           =   21
                        Left            =   8070
                        TabIndex        =   171
                        Top             =   1740
                        Width           =   315
                     End
                     Begin VB.Label lblCap 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H00FFFFFF&
                        Caption         =   "บาท"
                        Height          =   315
                        Index           =   20
                        Left            =   8070
                        TabIndex        =   178
                        Top             =   2490
                        Width           =   315
                     End
                     Begin VB.Label lblCap 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H00FFFFFF&
                        Caption         =   "บาท"
                        Height          =   315
                        Index           =   19
                        Left            =   8070
                        TabIndex        =   177
                        Top             =   3240
                        Width           =   315
                     End
                     Begin VB.Label lblCap 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H00FFFFFF&
                        Caption         =   "บาท"
                        Height          =   315
                        Index           =   18
                        Left            =   8070
                        TabIndex        =   176
                        Top             =   750
                        Width           =   315
                     End
                     Begin VB.Line Line2 
                        X1              =   5070
                        X2              =   6660
                        Y1              =   1440
                        Y2              =   1440
                     End
                     Begin VB.Line Line1 
                        X1              =   4650
                        X2              =   7350
                        Y1              =   420
                        Y2              =   420
                     End
                     Begin VB.Label lblCap 
                        BackColor       =   &H00FFFFFF&
                        Caption         =   "ราคาปัจจุบัน"
                        Height          =   315
                        Index           =   0
                        Left            =   330
                        TabIndex        =   170
                        Top             =   150
                        Width           =   2655
                     End
                     Begin VB.Label lblCap 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H00FFFFFF&
                        Caption         =   "="
                        Height          =   315
                        Index           =   1
                        Left            =   3360
                        TabIndex        =   169
                        Top             =   150
                        Width           =   315
                     End
                     Begin VB.Label lblCap 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H00FFFFFF&
                        Caption         =   "ราคาซื้อ  *  ดัชนีราคาผู้บริโภคปีที่รายงาน"
                        Height          =   315
                        Index           =   2
                        Left            =   4200
                        TabIndex        =   168
                        Top             =   150
                        Width           =   3195
                     End
                     Begin VB.Label lblCap 
                        Alignment       =   2  'Center
                        BackColor       =   &H00FFFFFF&
                        Caption         =   " ดัชนีราคาผู้บริโภคปีที่ซื้อ"
                        Height          =   315
                        Index           =   3
                        Left            =   4200
                        TabIndex        =   167
                        Top             =   480
                        Width           =   3195
                     End
                     Begin VB.Label lblCap 
                        BackColor       =   &H00FFFFFF&
                        Caption         =   "ค่าเสื่อมราคาในแต่ละปี"
                        Height          =   315
                        Index           =   4
                        Left            =   330
                        TabIndex        =   166
                        Top             =   1200
                        Width           =   2655
                     End
                     Begin VB.Label lblCap 
                        Alignment       =   2  'Center
                        BackColor       =   &H00FFFFFF&
                        Caption         =   "ราคาปัจจุบัน  -  ค่าซาก"
                        Height          =   315
                        Index           =   5
                        Left            =   4230
                        TabIndex        =   165
                        Top             =   1170
                        Width           =   3195
                     End
                     Begin VB.Label lblCap 
                        Alignment       =   2  'Center
                        BackColor       =   &H00FFFFFF&
                        Caption         =   " กำหนดอายุการใช้งาน"
                        Height          =   315
                        Index           =   6
                        Left            =   4230
                        TabIndex        =   164
                        Top             =   1500
                        Width           =   3195
                     End
                     Begin VB.Label lblCap 
                        BackColor       =   &H00FFFFFF&
                        Caption         =   "ค่าเสื่อมราคารวม"
                        Height          =   315
                        Index           =   7
                        Left            =   330
                        TabIndex        =   163
                        Top             =   2190
                        Width           =   2655
                     End
                     Begin VB.Label lblCap 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H00FFFFFF&
                        Caption         =   "ค่าเสื่อมราคาในแต่ละปี  *  อายุใช้งานจริง"
                        Height          =   315
                        Index           =   8
                        Left            =   4140
                        TabIndex        =   162
                        Top             =   2160
                        Width           =   3195
                     End
                     Begin VB.Label lblCap 
                        BackColor       =   &H00FFFFFF&
                        Caption         =   "มูลค่าตามวิธีการของกระทรวงการคลัง"
                        Height          =   315
                        Index           =   9
                        Left            =   330
                        TabIndex        =   161
                        Top             =   2940
                        Width           =   2655
                     End
                     Begin VB.Label lblCap 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H00FFFFFF&
                        Caption         =   "ราคาปัจจุบัน  -  ค่าเสื่อมราคารวม"
                        Height          =   315
                        Index           =   10
                        Left            =   4230
                        TabIndex        =   160
                        Top             =   2940
                        Width           =   3195
                     End
                     Begin VB.Label lblCap 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H00FFFFFF&
                        Caption         =   "="
                        Height          =   315
                        Index           =   11
                        Left            =   3360
                        TabIndex        =   159
                        Top             =   750
                        Width           =   315
                     End
                     Begin VB.Label lblCap 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H00FFFFFF&
                        Caption         =   "="
                        Height          =   315
                        Index           =   12
                        Left            =   3360
                        TabIndex        =   158
                        Top             =   1200
                        Width           =   315
                     End
                     Begin VB.Label lblCap 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H00FFFFFF&
                        Caption         =   "="
                        Height          =   315
                        Index           =   13
                        Left            =   3360
                        TabIndex        =   157
                        Top             =   1740
                        Width           =   315
                     End
                     Begin VB.Label lblCap 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H00FFFFFF&
                        Caption         =   "="
                        Height          =   315
                        Index           =   14
                        Left            =   3360
                        TabIndex        =   156
                        Top             =   2160
                        Width           =   315
                     End
                     Begin VB.Label lblCap 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H00FFFFFF&
                        Caption         =   "="
                        Height          =   315
                        Index           =   15
                        Left            =   3360
                        TabIndex        =   155
                        Top             =   2520
                        Width           =   315
                     End
                     Begin VB.Label lblCap 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H00FFFFFF&
                        Caption         =   "="
                        Height          =   315
                        Index           =   16
                        Left            =   3360
                        TabIndex        =   154
                        Top             =   2940
                        Width           =   315
                     End
                     Begin VB.Label lblCap 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H00FFFFFF&
                        Caption         =   "="
                        Height          =   315
                        Index           =   17
                        Left            =   3360
                        TabIndex        =   153
                        Top             =   3270
                        Width           =   315
                     End
                  End
                  Begin EMS.SmartTextBox txtCapPurchase_1 
                     Height          =   315
                     Left            =   1125
                     TabIndex        =   75
                     Top             =   990
                     Width           =   1050
                     _ExtentX        =   1852
                     _ExtentY        =   556
                     Alignment       =   2
                     BackColor       =   14737632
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
                  Begin EMS.SmartTextBox txtCapYear_1 
                     Height          =   315
                     Left            =   2160
                     TabIndex        =   76
                     Top             =   990
                     Width           =   1005
                     _ExtentX        =   1773
                     _ExtentY        =   556
                     Alignment       =   2
                     BackColor       =   14737632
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
                  Begin EMS.SmartTextBox txtCapYearReport_1 
                     Height          =   315
                     Left            =   3150
                     TabIndex        =   77
                     Top             =   990
                     Width           =   960
                     _ExtentX        =   1693
                     _ExtentY        =   556
                     Alignment       =   2
                     BackColor       =   14737632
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
                  Begin EMS.SmartTextBox txtCapPrice_1 
                     Height          =   315
                     Left            =   4095
                     TabIndex        =   78
                     Top             =   990
                     Width           =   1635
                     _ExtentX        =   2884
                     _ExtentY        =   556
                     Alignment       =   1
                     BackColor       =   14737632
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
                  Begin EMS.SmartTextBox txtCapExp_1 
                     Height          =   315
                     Left            =   5715
                     TabIndex        =   79
                     Top             =   990
                     Width           =   1275
                     _ExtentX        =   2249
                     _ExtentY        =   556
                     Alignment       =   2
                     BackColor       =   14737632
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
                  Begin EMS.SmartTextBox txtCapReal_1 
                     Height          =   315
                     Left            =   6975
                     TabIndex        =   80
                     Top             =   990
                     Width           =   1185
                     _ExtentX        =   2090
                     _ExtentY        =   556
                     Alignment       =   2
                     BackColor       =   14737632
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
                  Begin EMS.SmartTextBox txtCapValNotUse_1 
                     Height          =   315
                     Left            =   8145
                     TabIndex        =   25
                     Top             =   990
                     Width           =   1185
                     _ExtentX        =   2090
                     _ExtentY        =   556
                     Alignment       =   1
                     BorderStyle     =   0
                     BorderColor     =   0
                     DisableForeColor=   0
                     InputStyle      =   3
                     MaxValue        =   0
                     MaxLength       =   21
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
                  Begin VB.Label Label18 
                     BackStyle       =   0  'Transparent
                     Caption         =   "1. ราคาประเมินมูลค่าตามวิธีของกระทรวงการคลัง "
                     BeginProperty Font 
                        Name            =   "MS Sans Serif"
                        Size            =   8.25
                        Charset         =   222
                        Weight          =   700
                        Underline       =   0   'False
                        Italic          =   0   'False
                        Strikethrough   =   0   'False
                     EndProperty
                     ForeColor       =   &H00000000&
                     Height          =   330
                     Left            =   315
                     TabIndex        =   89
                     Top             =   135
                     Width           =   4335
                  End
                  Begin VB.Label Label19 
                     Alignment       =   2  'Center
                     Appearance      =   0  'Flat
                     BackColor       =   &H00FFFFFF&
                     BackStyle       =   0  'Transparent
                     BorderStyle     =   1  'Fixed Single
                     Caption         =   "       ปี พ.ศ.         ที่ซื้อ   "
                     ForeColor       =   &H00000000&
                     Height          =   465
                     Left            =   1125
                     TabIndex        =   88
                     Top             =   540
                     Width           =   1050
                  End
                  Begin VB.Label Label20 
                     Alignment       =   2  'Center
                     Appearance      =   0  'Flat
                     BackColor       =   &H00FFFFFF&
                     BackStyle       =   0  'Transparent
                     BorderStyle     =   1  'Fixed Single
                     Caption         =   "ดัชนีราคาผู้บริโภค"
                     ForeColor       =   &H00000000&
                     Height          =   240
                     Left            =   2160
                     TabIndex        =   87
                     Top             =   540
                     Width           =   1950
                  End
                  Begin VB.Label Label21 
                     Alignment       =   2  'Center
                     Appearance      =   0  'Flat
                     BackColor       =   &H00FFFFFF&
                     BackStyle       =   0  'Transparent
                     BorderStyle     =   1  'Fixed Single
                     Caption         =   "ปีที่ซื้อ"
                     ForeColor       =   &H00000000&
                     Height          =   240
                     Left            =   2160
                     TabIndex        =   86
                     Top             =   765
                     Width           =   1005
                  End
                  Begin VB.Label Label22 
                     Alignment       =   2  'Center
                     Appearance      =   0  'Flat
                     BackColor       =   &H00FFFFFF&
                     BackStyle       =   0  'Transparent
                     BorderStyle     =   1  'Fixed Single
                     Caption         =   "ปีที่รายงาน"
                     ForeColor       =   &H00000000&
                     Height          =   240
                     Left            =   3150
                     TabIndex        =   85
                     Top             =   765
                     Width           =   960
                  End
                  Begin VB.Label Label23 
                     Alignment       =   2  'Center
                     Appearance      =   0  'Flat
                     BackColor       =   &H00FFFFFF&
                     BackStyle       =   0  'Transparent
                     BorderStyle     =   1  'Fixed Single
                     Caption         =   "ราคาซื้อ"
                     ForeColor       =   &H00000000&
                     Height          =   465
                     Left            =   4095
                     TabIndex        =   84
                     Top             =   540
                     Width           =   1635
                  End
                  Begin VB.Label Label25 
                     Alignment       =   2  'Center
                     Appearance      =   0  'Flat
                     BackColor       =   &H00FFFFFF&
                     BackStyle       =   0  'Transparent
                     BorderStyle     =   1  'Fixed Single
                     Caption         =   "กำหนด อายุใช้งาน"
                     ForeColor       =   &H00000000&
                     Height          =   465
                     Left            =   5715
                     TabIndex        =   83
                     Top             =   540
                     Width           =   1275
                  End
                  Begin VB.Label Label24 
                     Alignment       =   2  'Center
                     Appearance      =   0  'Flat
                     BackColor       =   &H00FFFFFF&
                     BackStyle       =   0  'Transparent
                     BorderStyle     =   1  'Fixed Single
                     Caption         =   "   อายุใช้งาน จริง"
                     ForeColor       =   &H00000000&
                     Height          =   465
                     Left            =   6975
                     TabIndex        =   82
                     Top             =   540
                     Width           =   1185
                  End
                  Begin VB.Label Label26 
                     Alignment       =   2  'Center
                     Appearance      =   0  'Flat
                     BackColor       =   &H00FFFFFF&
                     BackStyle       =   0  'Transparent
                     BorderStyle     =   1  'Fixed Single
                     Caption         =   "ค่าซาก"
                     ForeColor       =   &H00C00000&
                     Height          =   465
                     Left            =   8145
                     TabIndex        =   81
                     Top             =   540
                     Width           =   1185
                  End
               End
               Begin VB.Frame fra2_2 
                  BackColor       =   &H00FFFFFF&
                  Caption         =   "fra2_2"
                  Height          =   4050
                  Left            =   3690
                  TabIndex        =   90
                  Top             =   2460
                  Width           =   11160
                  Begin EMS.SmartTextBox txtCapMachine_2 
                     Height          =   315
                     Left            =   7695
                     TabIndex        =   26
                     Top             =   450
                     Width           =   1455
                     _ExtentX        =   2566
                     _ExtentY        =   556
                     Alignment       =   1
                     BorderStyle     =   0
                     BorderColor     =   0
                     DisableForeColor=   0
                     InputStyle      =   3
                     MaxValue        =   0
                     MaxLength       =   21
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
                  Begin EMS.SmartTextBox txtCapMachineUnder_2 
                     Height          =   315
                     Left            =   7695
                     TabIndex        =   27
                     Top             =   810
                     Width           =   1455
                     _ExtentX        =   2566
                     _ExtentY        =   556
                     Alignment       =   1
                     BorderStyle     =   0
                     BorderColor     =   0
                     DisableForeColor=   0
                     InputStyle      =   3
                     MaxValue        =   0
                     MaxLength       =   21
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
                  Begin EMS.SmartTextBox txtCapNum_2 
                     Height          =   315
                     Left            =   7695
                     TabIndex        =   28
                     Top             =   1170
                     Width           =   1455
                     _ExtentX        =   2566
                     _ExtentY        =   556
                     Alignment       =   1
                     BorderStyle     =   0
                     BorderColor     =   0
                     DisableForeColor=   0
                     InputStyle      =   3
                     MaxValue        =   0
                     MaxLength       =   21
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
                  Begin EMS.SmartTextBox txtCapInputOther_2 
                     Height          =   315
                     Left            =   7695
                     TabIndex        =   29
                     Top             =   1530
                     Width           =   1455
                     _ExtentX        =   2566
                     _ExtentY        =   556
                     Alignment       =   1
                     BorderStyle     =   0
                     BorderColor     =   0
                     DisableForeColor=   0
                     InputStyle      =   3
                     MaxValue        =   0
                     MaxLength       =   21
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
                  Begin EMS.SmartTextBox txtCapSum_2 
                     Height          =   315
                     Left            =   7695
                     TabIndex        =   91
                     Top             =   1905
                     Width           =   1455
                     _ExtentX        =   2566
                     _ExtentY        =   556
                     Alignment       =   1
                     BackColor       =   14737632
                     BorderStyle     =   0
                     BorderColor     =   0
                     DisableForeColor=   0
                     InputStyle      =   3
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
                  Begin EMS.SmartTextBox txtCapVal_2 
                     Height          =   315
                     Left            =   7695
                     TabIndex        =   31
                     Top             =   2460
                     Width           =   1455
                     _ExtentX        =   2566
                     _ExtentY        =   556
                     Alignment       =   1
                     BorderStyle     =   0
                     BorderColor     =   0
                     DisableForeColor=   0
                     InputStyle      =   3
                     MaxValue        =   0
                     MaxLength       =   21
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
                  Begin EMS.SmartTextBox txtCapVal_Sum_2 
                     Height          =   315
                     Left            =   7470
                     TabIndex        =   92
                     Top             =   2970
                     Width           =   1680
                     _ExtentX        =   2963
                     _ExtentY        =   556
                     Alignment       =   1
                     BackColor       =   14737632
                     BorderStyle     =   0
                     BorderColor     =   0
                     DisableForeColor=   0
                     InputStyle      =   3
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
                  Begin EMS.SmartTextBox txtCapValUnit_2 
                     Height          =   315
                     Left            =   7470
                     TabIndex        =   112
                     Top             =   3510
                     Width           =   1680
                     _ExtentX        =   2963
                     _ExtentY        =   556
                     Alignment       =   1
                     BackColor       =   14737632
                     BorderStyle     =   0
                     BorderColor     =   0
                     DisableForeColor=   0
                     InputStyle      =   3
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
                  Begin EMS.SmartTextBox txtCapOther_2 
                     Height          =   315
                     Left            =   1125
                     TabIndex        =   30
                     Top             =   2460
                     Width           =   5190
                     _ExtentX        =   9155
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
                  Begin VB.Label lblCap 
                     Alignment       =   1  'Right Justify
                     BackColor       =   &H00FFFFFF&
                     Caption         =   "บาท"
                     BeginProperty Font 
                        Name            =   "MS Sans Serif"
                        Size            =   8.25
                        Charset         =   222
                        Weight          =   700
                        Underline       =   0   'False
                        Italic          =   0   'False
                        Strikethrough   =   0   'False
                     EndProperty
                     Height          =   315
                     Index           =   29
                     Left            =   9240
                     TabIndex        =   186
                     Top             =   2490
                     Width           =   315
                  End
                  Begin VB.Label lblCap 
                     Alignment       =   1  'Right Justify
                     BackColor       =   &H00FFFFFF&
                     Caption         =   "บาท"
                     BeginProperty Font 
                        Name            =   "MS Sans Serif"
                        Size            =   8.25
                        Charset         =   222
                        Weight          =   700
                        Underline       =   0   'False
                        Italic          =   0   'False
                        Strikethrough   =   0   'False
                     EndProperty
                     Height          =   315
                     Index           =   28
                     Left            =   9240
                     TabIndex        =   185
                     Top             =   3000
                     Width           =   315
                  End
                  Begin VB.Label lblCap 
                     Alignment       =   1  'Right Justify
                     BackColor       =   &H00FFFFFF&
                     Caption         =   "บาท"
                     BeginProperty Font 
                        Name            =   "MS Sans Serif"
                        Size            =   8.25
                        Charset         =   222
                        Weight          =   700
                        Underline       =   0   'False
                        Italic          =   0   'False
                        Strikethrough   =   0   'False
                     EndProperty
                     Height          =   315
                     Index           =   27
                     Left            =   9240
                     TabIndex        =   184
                     Top             =   3540
                     Width           =   315
                  End
                  Begin VB.Label lblCap 
                     Alignment       =   1  'Right Justify
                     BackColor       =   &H00FFFFFF&
                     Caption         =   "บาท"
                     Height          =   315
                     Index           =   26
                     Left            =   9210
                     TabIndex        =   183
                     Top             =   840
                     Width           =   315
                  End
                  Begin VB.Label lblCap 
                     Alignment       =   1  'Right Justify
                     BackColor       =   &H00FFFFFF&
                     Caption         =   "บาท"
                     Height          =   315
                     Index           =   25
                     Left            =   9210
                     TabIndex        =   182
                     Top             =   1200
                     Width           =   315
                  End
                  Begin VB.Label lblCap 
                     Alignment       =   1  'Right Justify
                     BackColor       =   &H00FFFFFF&
                     Caption         =   "บาท"
                     Height          =   315
                     Index           =   24
                     Left            =   9210
                     TabIndex        =   181
                     Top             =   1560
                     Width           =   315
                  End
                  Begin VB.Label lblCap 
                     Alignment       =   1  'Right Justify
                     BackColor       =   &H00FFFFFF&
                     Caption         =   "บาท"
                     Height          =   315
                     Index           =   23
                     Left            =   9210
                     TabIndex        =   180
                     Top             =   1950
                     Width           =   315
                  End
                  Begin VB.Label lblCap 
                     Alignment       =   1  'Right Justify
                     BackColor       =   &H00FFFFFF&
                     Caption         =   "บาท"
                     Height          =   315
                     Index           =   22
                     Left            =   9210
                     TabIndex        =   179
                     Top             =   480
                     Width           =   315
                  End
                  Begin VB.Label Label70 
                     BackStyle       =   0  'Transparent
                     Caption         =   $"frmEMSS803.frx":0000
                     ForeColor       =   &H000000FF&
                     Height          =   330
                     Left            =   315
                     TabIndex        =   150
                     Top             =   3870
                     Visible         =   0   'False
                     Width           =   9510
                  End
                  Begin VB.Label Label47 
                     BackStyle       =   0  'Transparent
                     Caption         =   "2. ประเมินมูลค่าตามสภาพที่เป็นจริง"
                     BeginProperty Font 
                        Name            =   "MS Sans Serif"
                        Size            =   8.25
                        Charset         =   222
                        Weight          =   700
                        Underline       =   0   'False
                        Italic          =   0   'False
                        Strikethrough   =   0   'False
                     EndProperty
                     ForeColor       =   &H00000000&
                     Height          =   330
                     Left            =   360
                     TabIndex        =   101
                     Top             =   135
                     Width           =   4335
                  End
                  Begin VB.Label Label38 
                     BackStyle       =   0  'Transparent
                     Caption         =   $"frmEMSS803.frx":00CE
                     ForeColor       =   &H00000000&
                     Height          =   240
                     Left            =   1170
                     TabIndex        =   100
                     Top             =   495
                     Width           =   8655
                  End
                  Begin VB.Label Label31 
                     BackStyle       =   0  'Transparent
                     Caption         =   $"frmEMSS803.frx":017D
                     ForeColor       =   &H00000000&
                     Height          =   240
                     Left            =   1170
                     TabIndex        =   99
                     Top             =   855
                     Width           =   8700
                  End
                  Begin VB.Label Label34 
                     BackStyle       =   0  'Transparent
                     Caption         =   $"frmEMSS803.frx":022E
                     ForeColor       =   &H00000000&
                     Height          =   240
                     Left            =   1170
                     TabIndex        =   98
                     Top             =   1230
                     Width           =   8520
                  End
                  Begin VB.Label Label35 
                     BackStyle       =   0  'Transparent
                     Caption         =   $"frmEMSS803.frx":02D8
                     ForeColor       =   &H00000000&
                     Height          =   240
                     Left            =   1170
                     TabIndex        =   97
                     Top             =   1575
                     Width           =   8520
                  End
                  Begin VB.Label Label36 
                     BackStyle       =   0  'Transparent
                     Caption         =   $"frmEMSS803.frx":0387
                     ForeColor       =   &H00000000&
                     Height          =   240
                     Left            =   1125
                     TabIndex        =   96
                     Top             =   1935
                     Width           =   8700
                  End
                  Begin VB.Label Label37 
                     BackStyle       =   0  'Transparent
                     Caption         =   $"frmEMSS803.frx":042D
                     BeginProperty Font 
                        Name            =   "MS Sans Serif"
                        Size            =   8.25
                        Charset         =   222
                        Weight          =   700
                        Underline       =   0   'False
                        Italic          =   0   'False
                        Strikethrough   =   0   'False
                     EndProperty
                     ForeColor       =   &H00000000&
                     Height          =   330
                     Left            =   405
                     TabIndex        =   95
                     Top             =   2505
                     Width           =   9195
                  End
                  Begin VB.Label Label39 
                     BackStyle       =   0  'Transparent
                     Caption         =   $"frmEMSS803.frx":04C2
                     BeginProperty Font 
                        Name            =   "MS Sans Serif"
                        Size            =   9.75
                        Charset         =   222
                        Weight          =   700
                        Underline       =   0   'False
                        Italic          =   0   'False
                        Strikethrough   =   0   'False
                     EndProperty
                     ForeColor       =   &H00000000&
                     Height          =   330
                     Left            =   405
                     TabIndex        =   94
                     Top             =   3060
                     Width           =   9375
                  End
                  Begin VB.Label Label40 
                     BackStyle       =   0  'Transparent
                     Caption         =   $"frmEMSS803.frx":0555
                     BeginProperty Font 
                        Name            =   "MS Sans Serif"
                        Size            =   9.75
                        Charset         =   222
                        Weight          =   700
                        Underline       =   0   'False
                        Italic          =   0   'False
                        Strikethrough   =   0   'False
                     EndProperty
                     ForeColor       =   &H00000000&
                     Height          =   330
                     Left            =   270
                     TabIndex        =   93
                     Top             =   3555
                     Width           =   9510
                  End
               End
               Begin VB.Frame fra2_3 
                  BackColor       =   &H00FFFFFF&
                  Caption         =   "fra2_3"
                  Height          =   5820
                  Left            =   -15
                  TabIndex        =   102
                  Top             =   -1695
                  Width           =   11025
                  Begin MSMask.MaskEdBox mskDate 
                     Height          =   285
                     Index           =   3
                     Left            =   3370
                     TabIndex        =   35
                     Top             =   3930
                     Width           =   1170
                     _ExtentX        =   2064
                     _ExtentY        =   503
                     _Version        =   393216
                     Appearance      =   0
                     MaxLength       =   10
                     Mask            =   "##/##/####"
                     PromptChar      =   "_"
                  End
                  Begin VB.OptionButton OptSale 
                     BackColor       =   &H00FFFFFF&
                     Caption         =   "ควรระงับ"
                     Height          =   285
                     Index           =   1
                     Left            =   5445
                     TabIndex        =   33
                     Top             =   3240
                     Width           =   2220
                  End
                  Begin VB.OptionButton OptSale 
                     BackColor       =   &H00FFFFFF&
                     Caption         =   "ควรจำหน่าย"
                     Height          =   285
                     Index           =   0
                     Left            =   3375
                     TabIndex        =   32
                     Top             =   3240
                     Value           =   -1  'True
                     Width           =   2220
                  End
                  Begin VB.CommandButton cmdImage 
                     Caption         =   "บันทึกรูปภาพ"
                     Height          =   375
                     Left            =   4095
                     TabIndex        =   143
                     TabStop         =   0   'False
                     Top             =   2700
                     Width           =   1335
                  End
                  Begin VB.CommandButton cmdDate 
                     Height          =   315
                     Index           =   3
                     Left            =   4590
                     Picture         =   "frmEMSS803.frx":05E6
                     Style           =   1  'Graphical
                     TabIndex        =   114
                     Top             =   3900
                     Width           =   390
                  End
                  Begin VB.CommandButton cmdShowImage 
                     Caption         =   "แสดงรูปภาพ"
                     Height          =   375
                     Left            =   5445
                     TabIndex        =   113
                     TabStop         =   0   'False
                     Top             =   2700
                     Width           =   1335
                  End
                  Begin EMS.SmartTextBox txtComment_3 
                     Height          =   315
                     Left            =   3375
                     TabIndex        =   34
                     Top             =   3555
                     Width           =   5910
                     _ExtentX        =   10425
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
                  Begin EMS.SmartTextBox txtCommitt_1 
                     Height          =   315
                     Left            =   3375
                     TabIndex        =   103
                     Top             =   4275
                     Width           =   3390
                     _ExtentX        =   5980
                     _ExtentY        =   556
                     BackColor       =   14737632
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
                  Begin EMS.SmartTextBox txtCommitt_2 
                     Height          =   315
                     Left            =   3375
                     TabIndex        =   104
                     Top             =   4635
                     Width           =   3390
                     _ExtentX        =   5980
                     _ExtentY        =   556
                     BackColor       =   14737632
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
                  Begin EMS.SmartTextBox txtCommitt_3 
                     Height          =   315
                     Left            =   3375
                     TabIndex        =   105
                     Top             =   4995
                     Width           =   3390
                     _ExtentX        =   5980
                     _ExtentY        =   556
                     BackColor       =   14737632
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
                  Begin VSViewPort7LibCtl.VSViewPort VSVPortImage 
                     Height          =   2250
                     Left            =   1800
                     TabIndex        =   188
                     Top             =   360
                     Width           =   6795
                     _cx             =   11986
                     _cy             =   3969
                     Appearance      =   0
                     BorderStyle     =   1
                     Enabled         =   -1  'True
                     MousePointer    =   0
                     BackColor       =   -2147483643
                     AutoScroll      =   -1  'True
                     VirtualWidth    =   1000
                     VirtualHeight   =   1000
                     LargeChangeHorz =   300
                     LargeChangeVert =   300
                     SmallChangeHorz =   30
                     SmallChangeVert =   30
                     Track           =   0   'False
                     MouseScroll     =   -1  'True
                     ProportionalBars=   -1  'True
                     FocusTrack      =   0   'False
                     FocusMarginLeft =   0
                     FocusMarginTop  =   0
                     Begin VB.Image ImgShow 
                        Height          =   2220
                        Left            =   0
                        Top             =   0
                        Width           =   2385
                     End
                  End
                  Begin VB.Label Label2 
                     BackStyle       =   0  'Transparent
                     Caption         =   "หมายเหตุ"
                     ForeColor       =   &H00000000&
                     Height          =   240
                     Left            =   405
                     TabIndex        =   190
                     Top             =   3585
                     Width           =   1995
                  End
                  Begin VB.Label Label44 
                     BackStyle       =   0  'Transparent
                     Caption         =   $"frmEMSS803.frx":0CE6
                     ForeColor       =   &H00000000&
                     Height          =   240
                     Left            =   405
                     TabIndex        =   111
                     Top             =   4320
                     Width           =   9915
                  End
                  Begin VB.Label Label45 
                     BackStyle       =   0  'Transparent
                     Caption         =   "ตรวจสภาพวันที่ "
                     ForeColor       =   &H00C00000&
                     Height          =   240
                     Left            =   405
                     TabIndex        =   110
                     Top             =   3960
                     Width           =   8115
                  End
                  Begin VB.Label Label46 
                     BackStyle       =   0  'Transparent
                     Caption         =   "ความเห็นของคณะกรรมการ"
                     ForeColor       =   &H00000000&
                     Height          =   240
                     Left            =   405
                     TabIndex        =   109
                     Top             =   3225
                     Width           =   1995
                  End
                  Begin VB.Label Label50 
                     BackStyle       =   0  'Transparent
                     Caption         =   "4. ภาพถ่ายของเครื่องจักรฯ"
                     BeginProperty Font 
                        Name            =   "MS Sans Serif"
                        Size            =   8.25
                        Charset         =   222
                        Weight          =   700
                        Underline       =   0   'False
                        Italic          =   0   'False
                        Strikethrough   =   0   'False
                     EndProperty
                     ForeColor       =   &H00000000&
                     Height          =   330
                     Left            =   405
                     TabIndex        =   108
                     Top             =   90
                     Width           =   4335
                  End
                  Begin VB.Label Label41 
                     BackStyle       =   0  'Transparent
                     Caption         =   $"frmEMSS803.frx":0D99
                     ForeColor       =   &H00000000&
                     Height          =   240
                     Left            =   405
                     TabIndex        =   107
                     Top             =   4680
                     Width           =   9240
                  End
                  Begin VB.Label Label42 
                     BackStyle       =   0  'Transparent
                     Caption         =   $"frmEMSS803.frx":0E42
                     ForeColor       =   &H00000000&
                     Height          =   240
                     Left            =   405
                     TabIndex        =   106
                     Top             =   5040
                     Width           =   9240
                  End
                  Begin VB.Shape ShpShow 
                     BackColor       =   &H00FFFFFF&
                     BackStyle       =   1  'Opaque
                     Height          =   1170
                     Left            =   2160
                     Top             =   360
                     Width           =   3705
                  End
               End
            End
         End
         Begin VB.Frame fra1 
            BackColor       =   &H00F6CB8E&
            Caption         =   "ข้อมูลการตรวจสภาพเครื่องจักรฯ ทั่วไป"
            Height          =   4290
            Left            =   690
            TabIndex        =   55
            Top             =   510
            Width           =   11220
            Begin VB.CommandButton cmdFind 
               Caption         =   "..."
               Height          =   345
               Index           =   3
               Left            =   10785
               TabIndex        =   151
               TabStop         =   0   'False
               Top             =   3645
               Width           =   375
            End
            Begin VB.ComboBox CboSelect 
               Height          =   315
               Index           =   1
               ItemData        =   "frmEMSS803.frx":0EEB
               Left            =   9210
               List            =   "frmEMSS803.frx":0EF8
               Style           =   2  'Dropdown List
               TabIndex        =   22
               Top             =   2040
               Width           =   1575
            End
            Begin VB.ComboBox CboSelect 
               Height          =   315
               Index           =   0
               ItemData        =   "frmEMSS803.frx":0F0C
               Left            =   9210
               List            =   "frmEMSS803.frx":0F16
               Style           =   2  'Dropdown List
               TabIndex        =   20
               Top             =   465
               Width           =   1575
            End
            Begin VB.CommandButton cmdDate 
               Height          =   315
               Index           =   2
               Left            =   10785
               Picture         =   "frmEMSS803.frx":0F27
               Style           =   1  'Graphical
               TabIndex        =   69
               TabStop         =   0   'False
               Top             =   2820
               Width           =   390
            End
            Begin VB.CommandButton cmdDate 
               Height          =   315
               Index           =   1
               Left            =   10785
               Picture         =   "frmEMSS803.frx":1627
               Style           =   1  'Graphical
               TabIndex        =   67
               TabStop         =   0   'False
               Top             =   1215
               Width           =   390
            End
            Begin VB.CommandButton cmdState 
               Caption         =   "คำนวณดัชนีสภาพ"
               Height          =   375
               Left            =   75
               TabIndex        =   44
               TabStop         =   0   'False
               Top             =   3915
               Width           =   1395
            End
            Begin GridEX20.GridEX grdSystem 
               Height          =   3750
               Left            =   75
               TabIndex        =   18
               Top             =   150
               Width           =   4275
               _ExtentX        =   7541
               _ExtentY        =   6615
               Version         =   "2.0"
               BoundColumnIndex=   ""
               ReplaceColumnIndex=   ""
               EmptyRows       =   -1  'True
               HeaderStyle     =   3
               MethodHoldFields=   -1  'True
               BorderStyle     =   3
               GroupByBoxVisible=   0   'False
               DataMode        =   99
               ColumnHeaderHeight=   285
               IntProp1        =   0
               IntProp2        =   0
               IntProp7        =   0
               FormatStylesCount=   6
               FormatStyle(1)  =   "frmEMSS803.frx":1D27
               FormatStyle(2)  =   "frmEMSS803.frx":1E83
               FormatStyle(3)  =   "frmEMSS803.frx":1F33
               FormatStyle(4)  =   "frmEMSS803.frx":1FE7
               FormatStyle(5)  =   "frmEMSS803.frx":20BF
               FormatStyle(6)  =   "frmEMSS803.frx":2177
               ImageCount      =   0
               PrinterProperties=   "frmEMSS803.frx":2257
            End
            Begin GridEX20.GridEX grdSummary 
               Height          =   3750
               Left            =   4440
               TabIndex        =   19
               Top             =   135
               Width           =   4695
               _ExtentX        =   8281
               _ExtentY        =   6615
               Version         =   "2.0"
               BoundColumnIndex=   ""
               ReplaceColumnIndex=   ""
               EmptyRows       =   -1  'True
               HeaderStyle     =   3
               MethodHoldFields=   -1  'True
               BorderStyle     =   3
               GroupByBoxVisible=   0   'False
               DataMode        =   99
               ColumnHeaderHeight=   285
               IntProp1        =   0
               IntProp2        =   0
               IntProp7        =   0
               FormatStylesCount=   6
               FormatStyle(1)  =   "frmEMSS803.frx":242F
               FormatStyle(2)  =   "frmEMSS803.frx":258B
               FormatStyle(3)  =   "frmEMSS803.frx":263B
               FormatStyle(4)  =   "frmEMSS803.frx":26EF
               FormatStyle(5)  =   "frmEMSS803.frx":27C7
               FormatStyle(6)  =   "frmEMSS803.frx":287F
               ImageCount      =   0
               PrinterProperties=   "frmEMSS803.frx":295F
            End
            Begin EMS.SmartTextBox txtIndex 
               Height          =   315
               Index           =   0
               Left            =   6960
               TabIndex        =   125
               Top             =   3915
               Width           =   600
               _ExtentX        =   1058
               _ExtentY        =   556
               Alignment       =   2
               BackColor       =   14737632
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
            Begin EMS.SmartTextBox txtIndex 
               Height          =   315
               Index           =   1
               Left            =   7590
               TabIndex        =   126
               Top             =   3915
               Width           =   1545
               _ExtentX        =   2725
               _ExtentY        =   556
               Alignment       =   2
               BackColor       =   14737632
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
               Height          =   285
               Index           =   1
               Left            =   9210
               TabIndex        =   21
               Top             =   1230
               Width           =   1545
               _ExtentX        =   2725
               _ExtentY        =   503
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox mskDate 
               Height          =   285
               Index           =   2
               Left            =   9210
               TabIndex        =   23
               Top             =   2850
               Width           =   1545
               _ExtentX        =   2725
               _ExtentY        =   503
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox MskRepairAt 
               Height          =   285
               Left            =   9210
               TabIndex        =   24
               Top             =   3660
               Width           =   1545
               _ExtentX        =   2725
               _ExtentY        =   503
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   6
               Mask            =   "###-##"
               PromptChar      =   "_"
            End
            Begin VB.Label Label51 
               Alignment       =   2  'Center
               Appearance      =   0  'Flat
               BackColor       =   &H00F6BB8E&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "สามารถซ่อมได้"
               ForeColor       =   &H00000000&
               Height          =   285
               Left            =   9210
               TabIndex        =   142
               Top             =   1725
               Width           =   1545
            End
            Begin VB.Label Label59 
               Alignment       =   2  'Center
               Appearance      =   0  'Flat
               BackColor       =   &H00F6BB8E&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "สรุปดัชนีสภาพเครื่องจักรกล"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00000000&
               Height          =   300
               Left            =   5010
               TabIndex        =   124
               Top             =   3915
               Width           =   1920
            End
            Begin VB.Label Label54 
               Alignment       =   2  'Center
               Appearance      =   0  'Flat
               AutoSize        =   -1  'True
               BackColor       =   &H00F6BB8E&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "สามารถปฏิบัติงานได้"
               ForeColor       =   &H00C00000&
               Height          =   225
               Left            =   9240
               TabIndex        =   72
               Top             =   195
               Width           =   1485
            End
            Begin VB.Label Label53 
               Alignment       =   2  'Center
               Appearance      =   0  'Flat
               BackColor       =   &H00F6BB8E&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "ควรซ่อมที่"
               ForeColor       =   &H00000000&
               Height          =   285
               Left            =   9210
               TabIndex        =   71
               Top             =   3390
               Width           =   1545
            End
            Begin VB.Label Label52 
               Alignment       =   2  'Center
               Appearance      =   0  'Flat
               BackColor       =   &H00F6BB8E&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "ควรจะเตรียมการซ่อม"
               ForeColor       =   &H00000000&
               Height          =   330
               Left            =   9210
               TabIndex        =   70
               Top             =   2535
               Width           =   1545
            End
            Begin VB.Label Label49 
               Alignment       =   2  'Center
               Appearance      =   0  'Flat
               BackColor       =   &H00F6BB8E&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "หยุดปฏิบัติงานตั้งแต่"
               ForeColor       =   &H00000000&
               Height          =   285
               Left            =   9210
               TabIndex        =   68
               Top             =   960
               Width           =   1545
            End
         End
         Begin VB.Frame fra3 
            BackColor       =   &H00F6CB8E&
            Caption         =   "อนุมัติ"
            Height          =   4245
            Left            =   840
            TabIndex        =   59
            Top             =   1230
            Width           =   11220
            Begin VB.Frame fra3_1 
               BackColor       =   &H00F6CB8E&
               Caption         =   "ข้อมูลเสนออนุมัติ"
               Height          =   2625
               Left            =   225
               TabIndex        =   60
               Top             =   45
               Width           =   10695
               Begin EMS.SmartTextBox txtDataCen 
                  Height          =   315
                  Index           =   2
                  Left            =   3840
                  TabIndex        =   63
                  Top             =   1005
                  Width           =   5700
                  _ExtentX        =   10054
                  _ExtentY        =   556
                  BackColor       =   14737632
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   0
                  MaxValue        =   0
                  MaxLength       =   0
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
               Begin EMS.SmartTextBox txtDataCen 
                  Height          =   315
                  Index           =   3
                  Left            =   3840
                  TabIndex        =   64
                  Top             =   1410
                  Width           =   2535
                  _ExtentX        =   4471
                  _ExtentY        =   556
                  BackColor       =   14737632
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
               Begin EMS.SmartTextBox txtDataCen 
                  Height          =   315
                  Index           =   4
                  Left            =   3840
                  TabIndex        =   129
                  Top             =   1815
                  Width           =   2550
                  _ExtentX        =   4498
                  _ExtentY        =   556
                  BackColor       =   14737632
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   0
                  MaxValue        =   0
                  MaxLength       =   0
                  ScrollBars      =   0
                  TabOnEnter      =   0   'False
                  Text            =   "User ID."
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
               Begin EMS.SmartTextBox txtDataCen 
                  Height          =   315
                  Index           =   6
                  Left            =   7980
                  TabIndex        =   131
                  Top             =   1815
                  Width           =   1560
                  _ExtentX        =   2752
                  _ExtentY        =   556
                  BackColor       =   14737632
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   0
                  MaxValue        =   0
                  MaxLength       =   0
                  ScrollBars      =   0
                  TabOnEnter      =   0   'False
                  Text            =   "31/12/2546"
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
               Begin EMS.SmartTextBox txtDataCen 
                  Height          =   315
                  Index           =   0
                  Left            =   3840
                  TabIndex        =   139
                  Top             =   195
                  Width           =   2535
                  _ExtentX        =   4471
                  _ExtentY        =   556
                  BackColor       =   14737632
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
               Begin EMS.SmartTextBox txtDataCen 
                  Height          =   315
                  Index           =   1
                  Left            =   3840
                  TabIndex        =   144
                  Top             =   600
                  Width           =   2535
                  _ExtentX        =   4471
                  _ExtentY        =   556
                  BackColor       =   14737632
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
               Begin EMS.SmartTextBox txtDataCen 
                  Height          =   315
                  Index           =   5
                  Left            =   7980
                  TabIndex        =   146
                  Top             =   195
                  Width           =   1560
                  _ExtentX        =   2752
                  _ExtentY        =   556
                  BackColor       =   14737632
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   0
                  MaxValue        =   0
                  MaxLength       =   0
                  ScrollBars      =   0
                  TabOnEnter      =   0   'False
                  Text            =   "31/12/2546"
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
               Begin EMS.SmartTextBox txtOfficer_aft 
                  Height          =   315
                  Left            =   3840
                  TabIndex        =   192
                  Top             =   2220
                  Width           =   2550
                  _ExtentX        =   4498
                  _ExtentY        =   556
                  BackColor       =   14737632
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
               Begin VB.Label Label27 
                  BackStyle       =   0  'Transparent
                  Caption         =   "ความเห็นคณะอนุกรรมการ"
                  ForeColor       =   &H00000000&
                  Height          =   285
                  Left            =   1860
                  TabIndex        =   191
                  Top             =   2280
                  Width           =   1890
               End
               Begin VB.Label Label69 
                  Alignment       =   1  'Right Justify
                  BackStyle       =   0  'Transparent
                  Caption         =   "วันที่พิจารณา "
                  ForeColor       =   &H00000000&
                  Height          =   285
                  Left            =   6540
                  TabIndex        =   147
                  Top             =   240
                  Width           =   1410
               End
               Begin VB.Label Label68 
                  Alignment       =   1  'Right Justify
                  BackStyle       =   0  'Transparent
                  Caption         =   "เหตุผลการพิจารณา "
                  ForeColor       =   &H00000000&
                  Height          =   285
                  Left            =   975
                  TabIndex        =   145
                  Top             =   645
                  Width           =   2850
               End
               Begin VB.Label Label66 
                  Alignment       =   1  'Right Justify
                  BackStyle       =   0  'Transparent
                  Caption         =   "พิจารณาเสนอ "
                  ForeColor       =   &H00000000&
                  Height          =   285
                  Left            =   930
                  TabIndex        =   138
                  Top             =   195
                  Width           =   2850
               End
               Begin VB.Label Label61 
                  Alignment       =   1  'Right Justify
                  BackStyle       =   0  'Transparent
                  Caption         =   "วันที่บันทึกเสนอ  "
                  ForeColor       =   &H00000000&
                  Height          =   285
                  Left            =   6630
                  TabIndex        =   130
                  Top             =   1830
                  Width           =   1350
               End
               Begin VB.Label Label48 
                  Alignment       =   1  'Right Justify
                  BackStyle       =   0  'Transparent
                  Caption         =   "ผู้บันทึกเสนอ "
                  ForeColor       =   &H00000000&
                  Height          =   285
                  Left            =   2460
                  TabIndex        =   128
                  Top             =   1830
                  Width           =   1320
               End
               Begin VB.Label Label60 
                  BackStyle       =   0  'Transparent
                  Caption         =   "เจ้าหน้าที่สำนักเครื่องกลฯ "
                  ForeColor       =   &H00000000&
                  Height          =   285
                  Left            =   2010
                  TabIndex        =   127
                  Top             =   1455
                  Width           =   1770
               End
               Begin VB.Label Label43 
                  Alignment       =   1  'Right Justify
                  BackStyle       =   0  'Transparent
                  Caption         =   "ความเห็นเพิ่มเติมของเจ้าหน้าที่สำนักเครื่องกลฯ "
                  ForeColor       =   &H00000000&
                  Height          =   285
                  Left            =   255
                  TabIndex        =   62
                  Top             =   1095
                  Width           =   3570
               End
            End
            Begin VB.Frame fra3_2 
               BackColor       =   &H00F6CB8E&
               Caption         =   "ข้อมูลการอนุมัติ"
               Height          =   1425
               Left            =   225
               TabIndex        =   61
               Top             =   2760
               Width           =   10695
               Begin EMS.SmartTextBox txtDataPass 
                  Height          =   315
                  Index           =   2
                  Left            =   3870
                  TabIndex        =   133
                  Top             =   990
                  Width           =   2490
                  _ExtentX        =   4392
                  _ExtentY        =   556
                  BackColor       =   14737632
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   0
                  MaxValue        =   0
                  MaxLength       =   0
                  ScrollBars      =   0
                  TabOnEnter      =   0   'False
                  Text            =   "User ID."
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
               Begin EMS.SmartTextBox txtDataPass 
                  Height          =   315
                  Index           =   3
                  Left            =   8010
                  TabIndex        =   135
                  Top             =   990
                  Width           =   1560
                  _ExtentX        =   2752
                  _ExtentY        =   556
                  BackColor       =   14737632
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   0
                  MaxValue        =   0
                  MaxLength       =   0
                  ScrollBars      =   0
                  TabOnEnter      =   0   'False
                  Text            =   "31/12/2546"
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
               Begin EMS.SmartTextBox txtDataPass 
                  Height          =   315
                  Index           =   0
                  Left            =   3870
                  TabIndex        =   141
                  Top             =   180
                  Width           =   2535
                  _ExtentX        =   4471
                  _ExtentY        =   556
                  BackColor       =   14737632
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
               Begin EMS.SmartTextBox txtDataPass 
                  Height          =   315
                  Index           =   1
                  Left            =   3870
                  TabIndex        =   148
                  Top             =   585
                  Width           =   1500
                  _ExtentX        =   2646
                  _ExtentY        =   556
                  BackColor       =   14737632
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   0
                  MaxValue        =   0
                  MaxLength       =   0
                  ScrollBars      =   0
                  TabOnEnter      =   0   'False
                  Text            =   "31/12/2546"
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
               Begin VB.Label Label62 
                  Alignment       =   1  'Right Justify
                  BackStyle       =   0  'Transparent
                  Caption         =   "วันที่อนุมัติ "
                  ForeColor       =   &H00000000&
                  Height          =   285
                  Left            =   2430
                  TabIndex        =   149
                  Top             =   630
                  Width           =   1410
               End
               Begin VB.Label Label67 
                  Alignment       =   1  'Right Justify
                  BackStyle       =   0  'Transparent
                  Caption         =   "พิจารณาอนุมัติ "
                  ForeColor       =   &H00000000&
                  Height          =   285
                  Left            =   990
                  TabIndex        =   140
                  Top             =   225
                  Width           =   2850
               End
               Begin VB.Label Label64 
                  Alignment       =   1  'Right Justify
                  BackStyle       =   0  'Transparent
                  Caption         =   "วันที่บันทึกอนุมัติ "
                  ForeColor       =   &H00000000&
                  Height          =   285
                  Left            =   6570
                  TabIndex        =   134
                  Top             =   1035
                  Width           =   1410
               End
               Begin VB.Label Label63 
                  Alignment       =   1  'Right Justify
                  BackStyle       =   0  'Transparent
                  Caption         =   "ผู้บันทึกอนุมัติ "
                  ForeColor       =   &H00000000&
                  Height          =   285
                  Left            =   2430
                  TabIndex        =   132
                  Top             =   1035
                  Width           =   1410
               End
            End
         End
         Begin VB.Shape Shape 
            BackColor       =   &H00E0E0E0&
            BackStyle       =   1  'Opaque
            BorderColor     =   &H00000000&
            FillColor       =   &H00F6CB8E&
            FillStyle       =   0  'Solid
            Height          =   4335
            Left            =   45
            Top             =   465
            Width           =   11310
         End
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   1455
         Left            =   135
         TabIndex        =   46
         Top             =   150
         Width           =   11310
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   0
            Left            =   10830
            Picture         =   "frmEMSS803.frx":2B37
            Style           =   1  'Graphical
            TabIndex        =   6
            TabStop         =   0   'False
            Top             =   375
            Width           =   375
         End
         Begin VB.CheckBox ChkOpt 
            BackColor       =   &H00FFFFFF&
            Height          =   330
            Left            =   11010
            TabIndex        =   11
            TabStop         =   0   'False
            Top             =   735
            Width           =   285
         End
         Begin EMS.SmartTextBox txtMile 
            Height          =   315
            Left            =   9375
            TabIndex        =   10
            Top             =   720
            Width           =   1170
            _ExtentX        =   2064
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   7
            MaxValue        =   0
            MaxLength       =   9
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
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   315
            Index           =   2
            Left            =   7365
            TabIndex        =   15
            TabStop         =   0   'False
            Top             =   1095
            Width           =   375
         End
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   315
            Index           =   0
            Left            =   10830
            TabIndex        =   1
            TabStop         =   0   'False
            Top             =   30
            Width           =   375
         End
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   315
            Index           =   1
            Left            =   8100
            TabIndex        =   4
            TabStop         =   0   'False
            Top             =   375
            Width           =   375
         End
         Begin EMS.SmartTextBox txtTypeMachine 
            Height          =   315
            Left            =   3015
            TabIndex        =   8
            Top             =   720
            Width           =   2880
            _ExtentX        =   5080
            _ExtentY        =   556
            BackColor       =   14737632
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
         Begin EMS.SmartTextBox txtBrand 
            Height          =   315
            Left            =   6600
            TabIndex        =   9
            Top             =   720
            Width           =   1890
            _ExtentX        =   3334
            _ExtentY        =   556
            BackColor       =   14737632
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
         Begin EMS.SmartTextBox txtCasscic 
            Height          =   315
            Left            =   4275
            TabIndex        =   13
            Top             =   1095
            Width           =   1620
            _ExtentX        =   2858
            _ExtentY        =   556
            BackColor       =   14737632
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
         Begin EMS.SmartTextBox txtMotor 
            Height          =   315
            Left            =   1695
            TabIndex        =   12
            Top             =   1095
            Width           =   1335
            _ExtentX        =   2355
            _ExtentY        =   556
            BackColor       =   14737632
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
         Begin EMS.SmartTextBox txtDocNo1 
            Height          =   315
            Left            =   5775
            TabIndex        =   3
            TabStop         =   0   'False
            Top             =   375
            Width           =   2280
            _ExtentX        =   4022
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
         Begin EMS.SmartTextBox txtYear 
            Height          =   315
            Left            =   1695
            TabIndex        =   2
            TabStop         =   0   'False
            Top             =   375
            Width           =   735
            _ExtentX        =   1296
            _ExtentY        =   556
            Alignment       =   2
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
         Begin MSMask.MaskEdBox MskMachine 
            Height          =   330
            Left            =   1695
            TabIndex        =   7
            TabStop         =   0   'False
            Top             =   720
            Width           =   1230
            _ExtentX        =   2170
            _ExtentY        =   582
            _Version        =   393216
            Enabled         =   0   'False
            MaxLength       =   12
            Mask            =   "##-####-##-#"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   0
            Left            =   9375
            TabIndex        =   5
            Top             =   375
            Width           =   1410
            _ExtentX        =   2487
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox MskAddress 
            Height          =   315
            Left            =   6600
            TabIndex        =   14
            Top             =   1095
            Width           =   720
            _ExtentX        =   1270
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin EMS.ComboSelect cboDriver 
            Height          =   315
            Left            =   8730
            TabIndex        =   16
            Top             =   1095
            Width           =   2505
            _ExtentX        =   4419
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
         Begin EMS.SmartTextBox txtDocNo 
            Height          =   315
            Left            =   8535
            TabIndex        =   0
            Top             =   30
            Width           =   2250
            _ExtentX        =   3969
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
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
         End
         Begin VB.Label lblUnitMeter 
            BackStyle       =   0  'Transparent
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   10260
            TabIndex        =   189
            Top             =   750
            Width           =   465
         End
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "เสีย "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   10680
            TabIndex        =   58
            Top             =   780
            Width           =   315
         End
         Begin VB.Label Label16 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "เลขมิเตอร์"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   8595
            TabIndex        =   53
            Top             =   780
            Width           =   720
         End
         Begin VB.Label Label14 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "พนักงานขับ "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   7890
            TabIndex        =   52
            Top             =   1140
            Width           =   855
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่ จน.2 "
            ForeColor       =   &H000000FF&
            Height          =   195
            Left            =   5070
            TabIndex        =   137
            Top             =   90
            Width           =   3435
         End
         Begin VB.Label Label15 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่จัดทำ"
            ForeColor       =   &H00C00000&
            Height          =   195
            Left            =   8625
            TabIndex        =   136
            Top             =   405
            Width           =   690
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "อ้างถึงเลขที่บันทึกจน.1  "
            ForeColor       =   &H00C00000&
            Height          =   195
            Left            =   2430
            TabIndex        =   66
            Top             =   405
            Width           =   3345
         End
         Begin VB.Label Label17 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ประจำปีงบประมาณ"
            ForeColor       =   &H00C00000&
            Height          =   195
            Left            =   285
            TabIndex        =   65
            Top             =   405
            Width           =   1335
         End
         Begin VB.Label Label12 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเลขเครื่องยนต์"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   195
            TabIndex        =   51
            Top             =   1140
            Width           =   1410
         End
         Begin VB.Label Label13 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "อยู่ที่ "
            ForeColor       =   &H00C00000&
            Height          =   195
            Left            =   6225
            TabIndex        =   50
            Top             =   1140
            Width           =   345
         End
         Begin VB.Label Label6 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเลขคัชซีส์ "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3105
            TabIndex        =   49
            Top             =   1140
            Width           =   1095
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเลขเครื่องจักรกล "
            ForeColor       =   &H00C00000&
            Height          =   195
            Left            =   30
            TabIndex        =   48
            Top             =   780
            Width           =   1605
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ยี่ห้อ-รุ่น "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5970
            TabIndex        =   47
            Top             =   780
            Width           =   600
         End
      End
   End
End
Attribute VB_Name = "frmEMSS803"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS803"
Private Const SCREEN_ID = "EMSS803"
Private Const TITLE_NAME = "การตรวจสภาพเครื่องจักรกล เพื่อจำหน่าย (จน.2)"

Private Const F_WIDTH = 11220
Private Const F_HEIGHT = 4290
Private Const F_TOP = 390
Private Const F_LEFT = 90

Private Const MAIN_WIDTH = 11560
Private Const MAIN_HEIGHT = 6765
Private Const MAIN_TOP = -60
Private Const MAIN_LEFT = 90

Private Const FBUTTOM_WIDTH = 11445
Private Const FBUTTOM_HEIGHT = 360
Private Const FBUTTOM_TOP = 6740
Private Const FBUTTOM_LEFT = 210

Private Const FUSR_WIDTH = 11310
Private Const FUSR_HEIGHT = 360
Private Const FUSR_TOP = 6375
Private Const FUSR_LEFT = 35

Private Const VIEW_WIDTH = 10995
Private Const VIEW_HEIGHT = 4095
Private Const VIEW_TOP = 135
Private Const VIEW_LEFT = 90

Private Const FRA2_1_WIDTH = 11070
Private Const FRA2_1_HEIGHT = 5085
Private Const FRA2_1_TOP = 0
Private Const FRA2_1_LEFT = 0

Private Const FRA2_2_WIDTH = 11160
Private Const FRA2_2_HEIGHT = 4110
Private Const FRA2_2_TOP = 0
Private Const FRA2_2_LEFT = 0

Private Const FRA2_3_WIDTH = 11025
Private Const FRA2_3_HEIGHT = 5820
Private Const FRA2_3_TOP = 0
Private Const FRA2_3_LEFT = 0

Private Const SHAPE_WIDTH = 11310
Private Const SHAPE_HEIGHT = 4335
Private Const SHAPE_TOP = 375
Private Const SHAPE_LEFT = 45

Private Const FRA_BACK_WIDTH = 11355
Private Const FRA_BACK_HEIGHT = 4785
Private Const FRA_BACK_TOP = 1590
Private Const FRA_BACK_LEFT = 90


Private Type TypeMode
   Mode As Enum_ScrMode
End Type

Private mScreenMode As TypeMode

Private mCGridExSystem As CGridEX
Private mCArraySystem As CgrdArray

Private mCGridExSum As CGridEX
Private mCArraySum As CgrdArray
'##########################################

Private Const CONST_COUNT_SYSTEM_GRD_SYS = 11
Private Const CONST_SYSTEM_GRD_SYS = 0   'รหัสระบบ
Private Const CONST_DETAIL_GRD_SYS = 1  'ชื่ระบบ
Private Const CONST_INDEX_GRD_SYS = 2   'ดัชนี
Private Const CONST_REPAIR_GRD_SYS = 3  'การซ่อม
Private Const CONST_HIDE_SYSTEM_ID_SYS = 4  'ID ระบบ
Private Const CONST_HIDE_REPAIR_ID_SYS = 5  'ID การซ่อม
Private Const CONST_HIDE_REPAIR_CODE_GRD_SYS = 6  'ซ่อนการซ่อม
Private Const CONST_HIDE_INDEX_GRD_SYS = 7  'ซ่อน ดัชนี
Private Const CONST_HIDE_SUM_REPAIR_GRD_SYS = 8  'ซ่อน ประเมินการซ่อม
Private Const CONST_HIDE_SYSTEM_LEVEL_GRD_SYS = 9  'ซ่อน  1=ระบบใหญ่ 2= ระบบย่อย
Private Const CONST_HIDE_REF_SYSTEM_ID_GRD_SYS = 10  'ซ่อน  Reference system Id

'#####################################################
Private Const CONST_COUNT_SUM_GRD_SUM = 7
Private Const CONST_SYSTEM_CODE_GRD_SUM = 0  'รหัสระบบ
Private Const CONST_DETAIL_GRD_SUM = 1  'ชื่ระบบ
Private Const CONST_INDEX_GRD_SUM = 2  'ดัชนี
Private Const CONST_REPAIR_CODE_GRD_SUM = 3  'การซ่อม
Private Const CONST_SUM_REPAIR_GRD_SUM = 4  'ประเมินการซ่อม
Private Const CONST_HIDE_REPAIR_ID_SUM = 5  'ID การซ่อม
Private Const CONST_HIDE_SYSTEM_ID_GRD_SUM = 6  'รหัสระบบ

'#################################################
Private Const CONST_COUNT_WEIGHT = 2
Private Const CONST_SYSTEM_ID_WEI = 0  'รหัสระบบ
Private Const CONST_WEIGHT_WEI = 1  ' ถ่วงน้ำหนัก

'#################################################
Private Const CONST_COUNT_INDICATOR = 4
Private Const CONST_EQ_IND_ID_INDICATOR = 0  'ดัชนีสภาพ
Private Const CONST_EFFICIENCY_FROM_INDICATOR = 1  ' ประสิทธิภาพจาก
Private Const CONST_EFFICIENCY_TO_INDICATOR = 2  ' ประสิทธิภาพถึง
Private Const CONST_EFFICIENCY_AVG_INDICATOR = 3  ' ประสิทธิภาพเฉลี่ย

Private mEDocNo As String
Private mJN1DocDate As String
Private Type Repair_Type
   REPAIR_TYPE_ID As String
   REPAIR_TYPE_CODE As String
   REPAIR_TYPE_NAME As String
End Type

Private Enum enumTypeEditType
   EditNone = 1
   EditText = 2
End Enum

Private mArRepairType() As Repair_Type

'/* For print Report
Private mServiceOptionE8_GetJN2 As String
Private mJN2_ID_DOC_NO As String
Private mJN2_DOC_NO As String
'*/
Private mOBJECT_CODE As String
Private mCheckLockMeter As Boolean

Private mCusIndicatorYear As String
Private mCusIndicatorAmt As String

Public Property Let gOBJECT_CODE(pData As String)
      mOBJECT_CODE = pData
End Property

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim ErrCode As Long

   mScreenMode.Mode = Add
   CboSelect(0).listindex = 0
   Call bSetUI(mScreenMode.Mode)
   mCArraySystem.Clear
   mCArraySum.Clear
   Call Change_EditType(EditText)
   mCGridExSum.Rebind
   mCGridExSystem.Rebind
'   If mCheckLockMeter Then
'      txtMile.Locked = True
'      txtMile.TabStop = False
'   End If
   mLock.UnlockUI
   If txtDocNo.enabled Then txtDocNo.SetFocus
   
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
   Dim blnEdit As Boolean
   Dim ErrCode As Long
   
   If mScreenMode.Mode = edit Then blnEdit = True Else blnEdit = False
      mScreenMode.Mode = Initial
      Call bSetUI(mScreenMode.Mode)
      Call mCArraySystem.Clear
      Call mCGridExSystem.DataClear
      Call mCGridExSystem.Rebind
      Call mCArraySum.Clear
      Call mCGridExSum.DataClear
      Call mCGridExSum.Rebind
   If blnEdit Then
      txtDocNo.Text = mEDocNo
      If Not LoadData(ErrCode, "E", mEDocNo) Then GoTo BEFORE_EXIT
      Call Enable_Master(ErrCode)
   Else
      txtDocNo.Text = ""
   End If
   mLock.UnlockUI
   If txtDocNo.enabled Then txtDocNo.SetFocus
   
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

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
Call ClickCalendar(mskDate(Index))
If mskDate(Index).Text <> gConstMskDate Then
   If Not mLock Is Nothing Then mLock.UnlockUI
   mskDate(Index).SetFocus
End If
   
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

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
'การตรวจสภาพเครื่องจักรกล เพื่อจำหน่าย
If gCurrBudgetEquipType = gConst_IN_BUDGET Then
   If MsgBox(GetMsg(Delete_Data_Confirm, "การตรวจสภาพเครื่องจักรกล เพื่อจำหน่าย"), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
Else
   If MsgBox(GetMsg(Delete_Data_Confirm, TITLE_NAME), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
End If

If Not Delete_ToDB Then GoTo BEFORE_EXIT
mScreenMode.Mode = Initial
Call bSetUI(mScreenMode.Mode)
Call mCArraySystem.Clear
Call mCGridExSystem.DataClear
Call mCGridExSystem.Rebind
Call mCArraySum.Clear
Call mCGridExSum.DataClear
Call mCGridExSum.Rebind
txtDocNo.Text = ""
mLock.UnlockUI
If txtDocNo.enabled Then txtDocNo.SetFocus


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
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   mScreenMode.Mode = edit
   Call bSetUI(mScreenMode.Mode)
   mEDocNo = txtDocNo.Text
   If mCheckLockMeter Then
      txtMile.Locked = True
      txtMile.TabStop = False
   End If
   Call Change_EditType(EditText)
   mCGridExSystem.Rebind
   mCGridExSum.Rebind
   mLock.UnlockUI
   If txtDocNo.enabled Then txtDocNo.SetFocus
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

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

    Unload frmEMSS803
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdFind_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Index = 0 Then
      Call ShowPopUpDocNo(Index)   ' เลขที่ จน 2
   ElseIf Index = 1 Then
      Call ShowPopUpDocNo(Index) ' เลขที่ จน 1
   ElseIf Index = 2 Then
      Call ShowPopUpOrg_Addresss(MskAddress)
   ElseIf Index = 3 Then
      Call ShowPopUpOrg_Addresss(MskRepairAt)
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFind_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ShowPopUpOrg_Addresss(mskAd As MaskEdBox)
On Error GoTo ErrHandle
Dim frm As frmEMSS815
Dim sOrgCode As String
Set frm = New frmEMSS815

If mskAd.Name = MskAddress.Name Then  ' ที่อยู่
   frm.gAMPHUR_LEVEL = "Y"
Else ' ซ่อมที่
   frm.gAMPHUR_LEVEL = "N"
End If
frm.gService_Type = gUser.Org_Level
frm.gService_Option = gOrgIntType.Internal
frm.gWITH_IN_ORG_LOGIN = FLAG_N
frm.gINCLUDE_SUB_ORG = FLAG_Y
frm.gCase = gConstCaseE8_EMSS803
frm.gSTATUS = FLAG_Y
frm.gSCREEN_ID = "EMSS815"
frm.gTITLE_NAME = "ค้นหาหน่วยงาน"
frm.show vbModal
If Not frm.SelectCancel Then
   sOrgCode = frm.gORG_CODE
   sOrgCode = sOrgCode & "-" & frm.gORG_SUBCODE
   mskAd.Text = sOrgCode
   mskAd.tag = frm.gORG_ID
   mLock.UnlockUI
   If mskAd.enabled Then mskAd.SetFocus
End If

Unload frm

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpOrg_Addresss")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpOrg_Addresss", gErrhandler.LastErrMsg
End Sub

Private Function Validate_Data() As Boolean
On Error GoTo ErrHandle
Validate_Data = False
Dim sOrgCode As String, sOrgSubCode As String
Dim befDate As String
Dim toDate As String
Dim cls As clsValidateCboOfficer
Set cls = New clsValidateCboOfficer
If Trim$(txtDocNo.Text) = "" Then
   If gCurrBudgetEquipType = gConst_IN_BUDGET Then
      Call GetResMsg(0, GetMsg(Missing_Data, "เลขที่ตรวจสภาพเครื่องจักรกล เพื่อจำหน่าย"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   Else
      Call GetResMsg(0, GetMsg(Missing_Data, "เลขที่ จน.2"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   End If
   mLock.UnlockUI
   txtDocNo.SetFocus
   GoTo BEFORE_EXIT
End If

If mskDate(0).Text = gConstMskDate Then
   Call GetResMsg(0, GetMsg(Missing_Data, "วันที่จัดทำ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   mskDate(0).SetFocus
   GoTo BEFORE_EXIT
Else
   If Not Validate_Date_MaskEd(mskDate(0), "วันที่จัดทำ", True) Then
      mLock.UnlockUI
      mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date_InBudgetYear(mskDate.Item(0), txtYear.Text) Then
      mLock.UnlockUI
      mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
End If

If mJN1DocDate <> "" Then
   befDate = DateDMY2YMD(mJN1DocDate)
   toDate = DateDMY2YMD(mskDate(0).Text)
   befDate = Replace(befDate, "-", "")
   toDate = Replace(toDate, "-", "")
End If

If val(befDate) > val(toDate) Then
If gCurrBudgetEquipType = gConst_IN_BUDGET Then
   Call GetResMsg(0, "วันที่จัดทำตรวจสภาพเครื่องจักรกล เพื่อจำหน่าย ต้องไม่น้อยกว่าวันที่จัดทำบัญชีเครื่องจักรกลที่ควรจำหน่าย(" & mJN1DocDate & ")", , vbExclamation, MSG_TITLE_EXCLAMATION)
Else
   Call GetResMsg(0, "วันที่จัดทำ จน.2 ต้องไม่น้อยกว่าวันที่จัดทำ จน.1(" & mJN1DocDate & ")", , vbExclamation, MSG_TITLE_EXCLAMATION)
End If
   mLock.UnlockUI
   If mskDate(0).enabled Then mskDate(0).SetFocus
   GoTo BEFORE_EXIT
End If

If Trim$(txtDocNo1.Text) = "" Then
If gCurrBudgetEquipType = gConst_IN_BUDGET Then
   Call GetResMsg(0, GetMsg(Reguire_OptionButton, "อ้างถึงเลขที่บัญชีเครื่องจักรกลที่ควรจำหน่าย"), , vbExclamation, MSG_TITLE_EXCLAMATION)
Else
   Call GetResMsg(0, GetMsg(Reguire_OptionButton, "อ้างถึงเลขที่บันทึก จน.1"), , vbExclamation, MSG_TITLE_EXCLAMATION)
End If
   mLock.UnlockUI
   If cmdFind(1).enabled Then cmdFind(1).SetFocus
   GoTo BEFORE_EXIT
End If

If Trim$(txtYear.Text) = "" Then
   Call GetResMsg(0, GetMsg(Reguire_OptionButton, "ประจำปีงบประมาณ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
Else
   If Not IsNumeric(txtYear.Text) Or Len(txtYear.Text) < 4 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ประจำปีงบประมาณ", " [YYYY]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
End If


If Not Validate_MskMachine(MskMachine, True, "หมายเลขเครื่องจักรกล") Then
   GoTo BEFORE_EXIT
End If

If Trim$(txtMile.Text) = "" Then
   txtMile.Text = 0
   'Call GetResMsg(0, GetMsg(Missing_Data, "เลขมิเตอร์"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   'mLock.UnlockUI
   'txtMile.SetFocus
   'GoTo BEFORE_EXIT
Else
   If Not CheckNumberFloating(txtMile.Text, "999999999") Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "เลขมิเตอร์", " [ตัวเลขไม่เกิน 9 หลัก]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtMile.SetFocus
      GoTo BEFORE_EXIT
   End If
End If
 
If MskAddress.Text <> gConstOrgAddressFormat Then
   Call SplitOrg_Code(MskAddress.Text, sOrgCode, sOrgSubCode)
   MskAddress.Text = sOrgCode & "-" & sOrgSubCode
End If
If Not Validate_MskOrgAddress(MskAddress, True, "อยู่ที่") Then
   mLock.UnlockUI
   If MskAddress.enabled Then MskAddress.SetFocus
   GoTo BEFORE_EXIT
Else
   If Not GetOrg_ID(MskAddress, "อยู่ที่") Then
      mLock.UnlockUI
      If MskAddress.enabled Then MskAddress.SetFocus
      GoTo BEFORE_EXIT
   End If
End If

If grdSummary.ItemCount = 0 Or Trim$(txtIndex(0).Text) = "" Then
   Call GetResMsg(0, "กรุณากรอกข้อมูลดัชนีและคำนวณดัชนีสภาพ", , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   Call stbDetail_Click(0)
   Call stbDetail.Click_Tab(0)
   GoTo BEFORE_EXIT
End If

If Trim$(CboSelect(0).Text) = "" Then
  Call GetResMsg(0, GetMsg(Require_Data_Combo, " สามารถปฏิบัติงานได้หรือไม่", ""), , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   Call stbDetail_Click(0)
   Call stbDetail.Click_Tab(0)
   If CboSelect(0).Visible And CboSelect(0).enabled Then CboSelect(0).SetFocus
   GoTo BEFORE_EXIT
End If

If CboSelect(1).listindex = 0 Then

   If Trim$(txtIndex(1).Text) = "" Then
   
      Call GetResMsg(0, GetMsg(Missing_Data, "รวมประเมินค่าซ่อม"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call stbDetail_Click(0)
      Call stbDetail.Click_Tab(0)
      GoTo BEFORE_EXIT
   
   Else
   
      If Not CheckNumberFloating(txtIndex(1).Text, gConstFormat_16Digit) Then
         Call GetResMsg(0, GetMsg(Invalid_Data, "รวมประเมินค่าซ่อม", " [ตัวเลขทศนิยม 14,2]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         Call stbDetail_Click(0)
         Call stbDetail.Click_Tab(0)
         GoTo BEFORE_EXIT
      End If
      
      If val(Format_Number(txtIndex(1).Text, 2, False)) = 0 Then
         Call GetResMsg(0, GetMsg(Invalid_Data, "รวมประเมินค่าซ่อม", vbNewLine & " ต้องมีค่ามากกว่า 0 (ในกรณีสามารถซ่อมได้)"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         Call stbDetail_Click(0)
         Call stbDetail.Click_Tab(0)
         GoTo BEFORE_EXIT
      End If
      
   End If

End If
   If mskDate(1) <> gConstMskDate Then
      If Not Validate_Date(mskDate(1).Text, False, , "หยุดปฎิบัติงานตั้งแต่", , True) Then
         mLock.UnlockUI
         Call stbDetail_Click(0)
         Call stbDetail.Click_Tab(0)
         If mskDate(1).Visible And mskDate(1).enabled Then mskDate(1).SetFocus
         GoTo BEFORE_EXIT
      End If
'      If Not Validate_Date_InBudgetYear(mskDate(1), txtYear.Text) Then
'         mLock.UnlockUI
'         Call stbDetail_Click(0)
'         Call stbDetail.Click_Tab(0)
'         If mskDate(1).Visible And mskDate(1).enabled Then mskDate(1).SetFocus
'         GoTo BEFORE_EXIT
'      End If
   End If

   If mskDate(2) <> gConstMskDate Then
      If Not Validate_Date(mskDate(2).Text, False, , "ควรจะเตรียมการซ่อม", , False) Then
         mLock.UnlockUI
         Call stbDetail_Click(0)
         Call stbDetail.Click_Tab(0)
         If mskDate(2).Visible And mskDate(2).enabled Then mskDate(2).SetFocus
         GoTo BEFORE_EXIT
      End If
'      If Not Validate_Date_InBudgetYear(mskDate(2), txtYear.Text) Then
'         mLock.UnlockUI
'         Call stbDetail_Click(0)
'         Call stbDetail.Click_Tab(0)
'         If mskDate(2).Visible And mskDate(2).enabled Then mskDate(2).SetFocus
'         GoTo BEFORE_EXIT
'      End If
   End If

If Not Validate_Date_MaskEd(mskDate(2), "ควรจะเตรียมการซ่อม", False) Then
   mLock.UnlockUI
   Call stbDetail_Click(0)
   Call stbDetail.Click_Tab(0)
   If mskDate(2).Visible And mskDate(2).enabled Then mskDate(2).SetFocus
   GoTo BEFORE_EXIT
End If


If MskRepairAt.Text <> gConstOrgAddressFormat Then
   Call SplitOrg_Code(MskRepairAt.Text, sOrgCode, sOrgSubCode)
   MskRepairAt.Text = sOrgCode & "-" & sOrgSubCode
End If

If Not Validate_MskOrgAddress(MskRepairAt, False, "ควรซ่อมที่") Then
   mLock.UnlockUI
   Call stbDetail_Click(0)
   Call stbDetail.Click_Tab(0)
   If MskRepairAt.Visible And MskRepairAt.enabled Then MskRepairAt.SetFocus
   GoTo BEFORE_EXIT
Else
   If MskRepairAt.Text <> gConstOrgAddressFormat Then
      If Not GetOrg_ID(MskRepairAt, "ควรซ่อมที่") Then
         mLock.UnlockUI
         Call stbDetail_Click(0)
         Call stbDetail.Click_Tab(0)
         If MskRepairAt.Visible And MskRepairAt.enabled Then MskRepairAt.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
End If

If Trim$(txtCapYear_1.Text) <> "" Then
   If Not CheckNumberFloating(txtCapYear_1.Text, gConstFormat_16Digit) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ดัชนีราคาผุ้บริโภคปีที่ซื้อ", " [ตัวเลขทศนิยม 14,2]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtCapYear_1.Visible And txtCapYear_1.enabled Then txtCapYear_1.SetFocus
      GoTo BEFORE_EXIT
   End If
End If

If Trim$(txtCapYearReport_1.Text) <> "" Then
   If Not CheckNumberFloating(txtCapYearReport_1.Text, gConstFormat_16Digit) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ดัชนีราคาผุ้บริโภคปีที่รายงาน", " [ตัวเลขทศนิยม 14,2]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtCapYearReport_1.Visible And txtCapYearReport_1.enabled Then txtCapYearReport_1.SetFocus
      GoTo BEFORE_EXIT
   End If
End If


If Trim$(txtCapValNotUse_1.Text) = "" Then

   Call GetResMsg(0, GetMsg(Missing_Data, "ค่าซาก"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   Call stbDetail_Click(1)
   Call stbDetail.Click_Tab(1)
   If txtCapValNotUse_1.Visible And txtCapValNotUse_1.enabled Then txtCapValNotUse_1.SetFocus
   GoTo BEFORE_EXIT

Else

   If Not CheckNumberFloating(txtCapValNotUse_1.Text, gConstFormat_16Digit) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ค่าซาก", " [ตัวเลขทศนิยม 14,2]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call stbDetail_Click(1)
      Call stbDetail.Click_Tab(1)
      If txtCapValNotUse_1.Visible And txtCapValNotUse_1.enabled Then txtCapValNotUse_1.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If val(Format_Number(txtCapValNotUse_1.Text, 2, False)) = 0 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ค่าซาก", " ต้องมีค่ามากกว่า 0 "), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call stbDetail_Click(1)
      Call stbDetail.Click_Tab(1)
      If txtCapValNotUse_1.Visible And txtCapValNotUse_1.enabled Then txtCapValNotUse_1.SetFocus
      GoTo BEFORE_EXIT
   End If
   
End If


If Trim$(txtCapMachine_2.Text) <> "" Then
   If Not CheckNumberFloating(txtCapMachine_2.Text, gConstFormat_16Digit) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "เครื่องยนต์", " [ตัวเลขทศนิยม 14,2]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call stbDetail_Click(1)
      Call stbDetail.Click_Tab(1)
      If txtCapMachine_2.Visible And txtCapMachine_2.enabled Then txtCapMachine_2.SetFocus
      GoTo BEFORE_EXIT
   End If
End If

If Trim$(txtCapMachineUnder_2.Text) <> "" Then
   If Not CheckNumberFloating(txtCapMachineUnder_2.Text, gConstFormat_16Digit) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "เครื่องล่าง", " [ตัวเลขทศนิยม 14,2]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call stbDetail_Click(1)
      Call stbDetail.Click_Tab(1)
      If txtCapMachineUnder_2.Visible And txtCapMachineUnder_2.enabled Then txtCapMachineUnder_2.SetFocus
      GoTo BEFORE_EXIT
   End If
End If

If Trim$(txtCapNum_2.Text) <> "" Then
   If Not CheckNumberFloating(txtCapNum_2.Text, gConstFormat_16Digit) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ตัวถังและกระบะ", " [ตัวเลขทศนิยม 14,2]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call stbDetail_Click(1)
      Call stbDetail.Click_Tab(1)
      If txtCapNum_2.Visible And txtCapNum_2.enabled Then txtCapNum_2.SetFocus
      GoTo BEFORE_EXIT
   End If
End If

If Trim$(txtCapInputOther_2.Text) <> "" Then
   If Not CheckNumberFloating(txtCapInputOther_2.Text, gConstFormat_16Digit) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "อุปกรณ์อื่นๆ", " [ตัวเลขทศนิยม 14,2]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call stbDetail_Click(1)
      Call stbDetail.Click_Tab(1)
      If txtCapInputOther_2.Visible And txtCapInputOther_2.enabled Then txtCapInputOther_2.SetFocus
      GoTo BEFORE_EXIT
   End If
End If



If Trim$(txtCapSum_2.Text) = "" Then

   Call GetResMsg(0, GetMsg(Missing_Data, "รวมมูลค่าตามสภาพเป็นจริง" & vbNewLine & "(ได้มาจาก 2.1 + 2.2 + 2.3 + 2.4)"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   Call stbDetail_Click(1)
   Call stbDetail.Click_Tab(1)
   txtCapMachine_2.SetFocus
   GoTo BEFORE_EXIT

Else

   If Not CheckNumberFloating(txtCapSum_2.Text, gConstFormat_16Digit) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "รวมมูลค่าตามสภาพเป็นจริง", vbNewLine & "(ได้มาจาก 2.1 + 2.2 + 2.3 + 2.4)"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call stbDetail_Click(1)
      Call stbDetail.Click_Tab(1)
         txtCapMachine_2.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If val(Format_Number(txtCapSum_2.Text, 2, False)) = 0 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "รวมมูลค่าตามสภาพเป็นจริง", vbNewLine & " ต้องมีค่ามากกว่า 0 (ได้มาจาก 2.1 + 2.2 + 2.3 + 2.4)"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call stbDetail_Click(1)
      Call stbDetail.Click_Tab(1)
         txtCapMachine_2.SetFocus
      GoTo BEFORE_EXIT
   End If
   
End If


If Trim$(txtCapVal_2.Text) <> "" Then
   If Not CheckNumberFloating(txtCapVal_2.Text, gConstFormat_16Digit) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "อื่นๆ", " [ตัวเลขทศนิยม 14,2]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call stbDetail_Click(1)
      Call stbDetail.Click_Tab(1)
      If txtCapVal_2.Visible And txtCapVal_2.enabled Then txtCapVal_2.SetFocus
      GoTo BEFORE_EXIT
   End If
End If


If Not OptSale(0).value And Not OptSale(1).value Then
   Call GetResMsg(0, GetMsg(Reguire_OptionButton, "ควรจำหน่าย/ควรระงับ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   Call stbDetail_Click(1)
   Call stbDetail.Click_Tab(1)
   If OptSale(0).Visible And OptSale(0).enabled Then OptSale(0).SetFocus
   GoTo BEFORE_EXIT
End If
  
If OptSale(1).value And Trim(txtComment_3.Text) = "" Then
   Call GetResMsg(0, GetMsg(Missing_Data, "หมายเหตุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   Call stbDetail_Click(1)
   Call stbDetail.Click_Tab(1)
   If txtComment_3.enabled Then txtComment_3.SetFocus
   GoTo BEFORE_EXIT
End If

If Not Validate_Date_MaskEd(mskDate(3), "ตรวจสภาพวันที่", True) Then
   mLock.UnlockUI
   Call stbDetail_Click(1)
   Call stbDetail.Click_Tab(1)
   If mskDate(3).Visible And mskDate(3).enabled Then mskDate(3).SetFocus
   GoTo BEFORE_EXIT
End If
      If Not Validate_Date_InBudgetYear(mskDate(3), txtYear.Text) Then
         mLock.UnlockUI
         Call stbDetail_Click(1)
         Call stbDetail.Click_Tab(1)
         If mskDate(3).Visible And mskDate(3).enabled Then mskDate(3).SetFocus
         GoTo BEFORE_EXIT
      End If
      
Call CalCusIndFromJn2Date(0)
Call Calculate_Index_2

   Call cls.AddCombo(cboDriver)
   If Not cls.Validate Then
      Validate_Data = False
      GoTo BEFORE_EXIT
   End If
   
Validate_Data = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Data")
   Err.Raise gErrhandler.LastErrNo, "Validate_Data", gErrhandler.LastErrMsg
End Function

Private Sub ShowPopUpDocNo(ByVal Index As Integer)
On Error GoTo ErrHandle

Dim sJN2_ID As String
Dim sDoc_No2 As String
Dim sSP_ID As String
Dim ErrCode As Long
Dim FrmPopUp As frmEMSS820

Set FrmPopUp = New frmEMSS820
   
If Index = 0 Then
    ' เลขที่ จ.น. 2
   FrmPopUp.gCase = gConstCaseJN2
   Load FrmPopUp
   FrmPopUp.show vbModal
   mLock.LockUI
   If FrmPopUp.gConfirm Then
      mJN1DocDate = ""
      sJN2_ID = FrmPopUp.gJN2_ID
      sDoc_No2 = FrmPopUp.gDocNo2
      Unload FrmPopUp
      
      Call bSetUI(mScreenMode.Mode)
      txtDocNo.Text = sDoc_No2
      Me.MousePointer = 11
      Screen.MousePointer = 11
      If Not LoadData(ErrCode, "S", sJN2_ID) Then GoTo BEFORE_EXIT
      Call Enable_Master(ErrCode)
   Else
      Unload FrmPopUp
   End If
   
ElseIf Index = 1 Then
   ' อ้างถึงเลขที่บันทึก จ.น. 1
   FrmPopUp.gCase = gConstCaseJN1_FROM_JN2
   FrmPopUp.gService_Type = "JN2"
   Load FrmPopUp
   
   FrmPopUp.show vbModal
   If FrmPopUp.gConfirm Then
      mJN1DocDate = ""
      txtDocNo1.Text = FrmPopUp.gDocNo1
      txtDocNo1.tag = FrmPopUp.gJN1_D_ID
      txtYear.Text = FrmPopUp.gYear
      MskMachine.Text = FrmPopUp.gDOH_NO
      txtTypeMachine.Text = FrmPopUp.gEQ_TYPE_NAME
      txtBrand.Text = FrmPopUp.gEQ_MAKE_MODEL
      mJN1DocDate = FrmPopUp.gDocDate
      If mCusIndicatorYear = "" Then
         mCusIndicatorYear = getYearFromThDate(mJN1DocDate)
         mCusIndicatorAmt = FrmPopUp.gIND_AMT_YEAR_CUR
      End If
      'txtMile.Text = ""
      sSP_ID = FrmPopUp.gSP_ID
      mCheckLockMeter = False
      If val(sSP_ID) = 1 Then
         lblUnitMeter.Caption = "ช.ม."
         txtMile.Locked = False
         txtMile.TabStop = True
      ElseIf val(sSP_ID) = 3 Then
         lblUnitMeter.Caption = "ก.ม."
         txtMile.Locked = False
         txtMile.TabStop = True
      Else
         txtMile.Text = "0"
         lblUnitMeter.Caption = "วัน"
         txtMile.Locked = True
         txtMile.TabStop = False
         mCheckLockMeter = True
      End If
      txtMotor.Text = FrmPopUp.gENGINE_NUM
      txtCasscic.Text = FrmPopUp.gCHASSIS_NUM
      MskAddress.Text = FrmPopUp.gORG_CODE
      MskAddress.tag = FrmPopUp.gORG_ID
      
      txtCapPurchase_1.Text = FrmPopUp.gPURCHASE_YEAR_THAI
      txtCapYear_1.Text = Format_Number(FrmPopUp.gIND_AMT, 2, True)
      txtCapYearReport_1.Text = Format_Number(mCusIndicatorAmt, 2, True)
      txtCapPrice_1.Text = Format_Number(FrmPopUp.gCOST, 2, True)
      txtCapExp_1.Text = FrmPopUp.gECO_LIFE_DOH
      txtCapReal_1.Text = FrmPopUp.gREAL_LIFE
      
      txtCapValUnit_2.Text = Format_Number(FrmPopUp.gEQUIP_VALUE, 2, True)
      If val(Format_Number(txtCapValUnit_2.Text, 2, False)) < 1 Then
         txtCapValUnit_2.Text = "1.00"
      End If
      
      txtCommitt_1.Text = FrmPopUp.gCOMMITTEE_NAME1
      txtCommitt_2.Text = FrmPopUp.gCOMMITTEE_NAME2
      txtCommitt_3.Text = FrmPopUp.gCOMMITTEE_NAME3


      mCArraySystem.Clear
      mCGridExSystem.DataClear
      mCGridExSystem.Rebind
      mCArraySum.Clear
      mCGridExSum.DataClear
      mCGridExSum.Rebind
      txtIndex(0).Text = ""
      txtIndex(1).Text = ""
      txtCapValNotUse_1.Text = "0.00"
      txtCapMachine_2.Text = "0.00"
      txtCapMachineUnder_2.Text = "0.00"
      txtCapNum_2.Text = "0.00"
      txtCapInputOther_2.Text = "0.00"
      txtCapVal_2.Text = "0.00"
            
      Call Calculate_Index_1
      Call Calculate_Index_2
      
      Unload FrmPopUp
      Me.MousePointer = 11
      Screen.MousePointer = 11
      If Not LoadDataSystem(ErrCode) Then
         Me.MousePointer = 0
         Screen.MousePointer = 11
         mScreenMode.Mode = Initial
         Call bSetUI(mScreenMode.Mode)
         GoTo BEFORE_EXIT
      End If
      
   Else
      Unload FrmPopUp
   End If

End If


BEFORE_EXIT:
   Me.MousePointer = 0
   Screen.MousePointer = 0
   Exit Sub
ErrHandle:
   Me.MousePointer = 0
   Screen.MousePointer = 0
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpDocNo")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpDocNo", gErrhandler.LastErrMsg
End Sub

Private Sub Calculate_Index_1()
On Error GoTo ErrHandle
Dim dblResult As Double
Dim dblCurrent As Double, dblYear As Double
Dim dblSum As Double, dblkg As Double
'ราคาประเมินมูลค่าตามวิธีของกระทรวงการคลัง

'#######################  ราคาปัจจุบัน #######################
If val(Replace(txtCapYear_1.Text, ",", "")) <> 0 Then
   dblCurrent = (val(Replace(txtCapPrice_1.Text, ",", "")) * val(Replace(txtCapYearReport_1.Text, ",", ""))) / val(Replace(txtCapYear_1.Text, ",", ""))
Else
   dblCurrent = 0
End If
dblCurrent = val(Format_Number(CStr(dblCurrent), 2, False))
txtCapPricePersent_1.Text = Format_Number(CStr(dblCurrent), 2, True)

'#######################  ค่าเสื่อมราคาในแต่ล่ะปี #######################
If val(Replace(txtCapExp_1.Text, ",", "")) <> 0 Then
   dblYear = (dblCurrent - val(Replace(txtCapValNotUse_1.Text, ",", ""))) / val(Replace(txtCapExp_1.Text, ",", ""))
Else
   dblYear = 0
End If
dblYear = val(Format_Number(CStr(dblYear), 2, False))
txtCapValYear_1.Text = Format_Number(CStr(dblYear), 2, True)

'#######################  ค่าเสื่อมรวม #######################
dblSum = dblYear * val(Replace(txtCapReal_1.Text, ",", ""))
dblSum = val(Format_Number(CStr(dblSum), 2, False))
txtCapValSum_1.Text = Format_Number(CStr(dblSum), 2, True)

'#######################  มูลค่าตามวิธีการของกระทรวงการคลัง #######################
dblkg = dblCurrent - dblSum
dblkg = val(Format_Number(CStr(dblkg), 2, False))
txtCapVal_Kg_1.Text = Format_Number(CStr(dblkg), 2, True)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Calculate_Index_1")
   Err.Raise gErrhandler.LastErrNo, "Calculate_Index_1", gErrhandler.LastErrMsg
End Sub

Private Sub Calculate_Index_2()
On Error GoTo ErrHandle
Dim dblResult As Double

'ราคาประเมินมูลค่าตามสภาพความเป็นจริง
'#######################  รวมมูลค่าตามความเป็นจริง #######################
dblResult = val(Replace(txtCapMachine_2.Text, ",", ""))
dblResult = dblResult + val(Replace(txtCapMachineUnder_2.Text, ",", ""))
dblResult = dblResult + val(Replace(txtCapNum_2.Text, ",", ""))
dblResult = dblResult + val(Replace(txtCapInputOther_2.Text, ",", ""))
txtCapSum_2.Text = Format_Number(CStr(dblResult), 2, True)

'#######################  มูลค่ารวมทั้งสิ้น #######################
dblResult = dblResult + val(Replace(txtCapVal_2.Text, ",", ""))
txtCapVal_Sum_2.Text = Format_Number(CStr(dblResult), 2, True)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Calculate_Index_2")
   Err.Raise gErrhandler.LastErrNo, "Calculate_Index_2", gErrhandler.LastErrMsg
End Sub

Private Sub GetDataDetail(ByVal rcode As Long)
On Error GoTo ErrHandle
Dim sData  As String
Dim i, Rowcount As Long
Dim pDataSystem() As String
Dim pDataSum() As String
Dim sSysTem As String

sData = gSaSc.SASDGetValue(rcode, "ROW_COUNT")
Rowcount = val(sData)
ReDim pDataSystem(CONST_COUNT_SYSTEM_GRD_SYS - 1) As String
ReDim pDataSum(CONST_COUNT_SUM_GRD_SUM - 1) As String

For i = 0 To Rowcount - 1
   sSysTem = SASDGetValue_Array(gSaSc, rcode, "EQ_SYSTEM_LEVEL", i)
   pDataSystem(CONST_HIDE_SYSTEM_LEVEL_GRD_SYS) = sSysTem
   pDataSystem(CONST_HIDE_REF_SYSTEM_ID_GRD_SYS) = SASDGetValue_Array(gSaSc, rcode, "REF_EQ_SYSTEM_ID", i)
   pDataSystem(CONST_SYSTEM_GRD_SYS) = SASDGetValue_Array(gSaSc, rcode, "EQ_SYSTEM_CODE", i)
   
   If Trim$(sSysTem) = "1" Then  ' ระบบใหญ่
      'pDataSystem(CONST_SYSTEM_GRD_SYS) = SASDGetValue_Array(gSASc, rcode, "EQ_SYSTEM_CODE", i)
      pDataSystem(CONST_DETAIL_GRD_SYS) = SASDGetValue_Array(gSaSc, rcode, "EQ_SYSTEM_NAME", i)
      pDataSystem(CONST_INDEX_GRD_SYS) = ""
      pDataSystem(CONST_REPAIR_GRD_SYS) = ""
      pDataSystem(CONST_HIDE_SYSTEM_ID_SYS) = SASDGetValue_Array(gSaSc, rcode, "EQ_SYSTEM_ID", i)
      pDataSystem(CONST_HIDE_REPAIR_ID_SYS) = SASDGetValue_Array(gSaSc, rcode, "REPAIR_TYPE_ID", i)
      pDataSystem(CONST_HIDE_REPAIR_CODE_GRD_SYS) = SASDGetValue_Array(gSaSc, rcode, "REPAIR_TYPE_CODE", i)
      pDataSystem(CONST_HIDE_INDEX_GRD_SYS) = SASDGetValue_Array(gSaSc, rcode, "EQ_IND_D_ID", i)
      pDataSystem(CONST_HIDE_SUM_REPAIR_GRD_SYS) = Format_Number(SASDGetValue_Array(gSaSc, rcode, "AMOUNT", i), 2, False)
      
      If Trim$(pDataSystem(CONST_HIDE_REPAIR_ID_SYS)) = gConst_INDEX_NOT_USED Then pDataSystem(CONST_HIDE_REPAIR_ID_SYS) = ""
      If Trim$(pDataSystem(CONST_HIDE_INDEX_GRD_SYS)) = gConst_INDEX_NOT_USED Then pDataSystem(CONST_HIDE_INDEX_GRD_SYS) = ""
      
      pDataSum(CONST_SYSTEM_CODE_GRD_SUM) = pDataSystem(CONST_SYSTEM_GRD_SYS)
      pDataSum(CONST_DETAIL_GRD_SUM) = pDataSystem(CONST_DETAIL_GRD_SYS)
      pDataSum(CONST_INDEX_GRD_SUM) = pDataSystem(CONST_HIDE_INDEX_GRD_SYS)
      pDataSum(CONST_REPAIR_CODE_GRD_SUM) = pDataSystem(CONST_HIDE_REPAIR_CODE_GRD_SYS)
      pDataSum(CONST_SUM_REPAIR_GRD_SUM) = pDataSystem(CONST_HIDE_SUM_REPAIR_GRD_SYS)
      pDataSum(CONST_HIDE_REPAIR_ID_SUM) = pDataSystem(CONST_HIDE_REPAIR_ID_SYS)
      pDataSum(CONST_HIDE_SYSTEM_ID_GRD_SUM) = pDataSystem(CONST_HIDE_SYSTEM_ID_SYS)
      
      mCArraySystem.Add pDataSystem
      mCArraySum.Add pDataSum
      
   Else ' ระบบย่อย
      'pDataSystem(CONST_SYSTEM_GRD_SYS) = ""
      pDataSystem(CONST_DETAIL_GRD_SYS) = SASDGetValue_Array(gSaSc, rcode, "EQ_SYSTEM_NAME", i)
      pDataSystem(CONST_INDEX_GRD_SYS) = SASDGetValue_Array(gSaSc, rcode, "EQ_IND_D_ID", i)
      pDataSystem(CONST_REPAIR_GRD_SYS) = SASDGetValue_Array(gSaSc, rcode, "REPAIR_TYPE_CODE", i)
      pDataSystem(CONST_HIDE_SYSTEM_ID_SYS) = SASDGetValue_Array(gSaSc, rcode, "EQ_SYSTEM_ID", i)
      pDataSystem(CONST_HIDE_REPAIR_ID_SYS) = SASDGetValue_Array(gSaSc, rcode, "REPAIR_TYPE_ID", i)
      pDataSystem(CONST_HIDE_INDEX_GRD_SYS) = ""
      pDataSystem(CONST_HIDE_SUM_REPAIR_GRD_SYS) = ""
      pDataSystem(CONST_HIDE_REPAIR_CODE_GRD_SYS) = ""
      
      If Trim$(pDataSystem(CONST_HIDE_REPAIR_ID_SYS)) = gConst_INDEX_NOT_USED Then pDataSystem(CONST_HIDE_REPAIR_ID_SYS) = ""
      If Trim$(pDataSystem(CONST_INDEX_GRD_SYS)) = gConst_INDEX_NOT_USED Then pDataSystem(CONST_INDEX_GRD_SYS) = ""
      
      mCArraySystem.Add pDataSystem
      
   End If
     
Next


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetDataDetail")
   Err.Raise gErrhandler.LastErrNo, "GetDataDetail", gErrhandler.LastErrMsg
End Sub

Private Function AddVarMaster(ByVal pSASD As Long) As Boolean
On Error GoTo ErrHandle

Dim in_JN2_ID As String, in_DOC_NO As String, in_ORG_ID_OPERATE As String
Dim in_DOC_DATE As String, in_DRIVER_NAME As String
Dim in_METER As String, in_FLAG_METER_DAMAGE As String, in_EQ_IND_DATE As String
Dim in_EQ_IND_ID As String, in_SUM_AMOUNT As String, in_FLAG_CAN_OPERATE As String
Dim in_OPERATE_STOP_DATE As String, in_FLAG_CAN_REPAIR As String
Dim in_REPAIR_DATE As String, in_ORG_ID_REPAIR As String, in_PURCHASE_YEAR As String
Dim in_IND_PURCHASE_YEAR As String, in_IND_CURR_YEAR As String, in_PURCHASE_AMOUNT As String
Dim in_DEFINE_WORK_YEAR As String, in_VALUE_RUIN As String, in_VALUE_CURRENT As String
Dim in_DEPRECIATION_YEAR As String, in_DEPRECIATION_TOTAL As String, in_VALUE_FINANCE_MINISTRY As String
Dim in_VALUE_MACHINE As String, in_VALUE_MAC_UNDER As String, in_VALUE_BODY As String, in_VALUE_TOOL_OTHER As String
Dim in_REMARK_OTHER As String, in_VALUE_OTHER As String, in_FLAG_DISPOSAL As String, in_COMMITTEE_OPINION As String
Dim in_IMAGE_ID As String, in_IMAGE_TYPE As String, in_JN1_D_ID As String

AddVarMaster = False
If mScreenMode.Mode <> Add Then
   in_JN2_ID = Trim$(txtDocNo.tag)
End If
in_DOC_NO = Trim$(txtDocNo.Text)
in_ORG_ID_OPERATE = Trim$(MskAddress.tag)
in_DOC_DATE = DateDMY2YMD(mskDate(0).Text)
in_DRIVER_NAME = Trim$(cboDriver.Text)
in_METER = Trim$(UnFormat_Number(txtMile.Text))
If ChkOpt.value = CHK_TRUE Then in_FLAG_METER_DAMAGE = "Y" Else in_FLAG_METER_DAMAGE = "N"
If mskDate(3).Text = gConstMskDate Then in_EQ_IND_DATE = "" Else in_EQ_IND_DATE = DateDMY2YMD(mskDate(3).Text)
in_EQ_IND_ID = Trim$(txtIndex(0).Text)
in_SUM_AMOUNT = Format_Number(txtIndex(1).Text, 2, False)
If CboSelect(0).listindex = 0 Then
   in_FLAG_CAN_OPERATE = "Y"
ElseIf CboSelect(0).listindex = 1 Then
   in_FLAG_CAN_OPERATE = "N"
Else
   in_FLAG_CAN_OPERATE = ""
End If
If mskDate(1).Text = gConstMskDate Then in_OPERATE_STOP_DATE = "" Else in_OPERATE_STOP_DATE = DateDMY2YMD(mskDate(1).Text)
If CboSelect(1).listindex = 0 Then
   in_FLAG_CAN_REPAIR = "Y"
ElseIf CboSelect(1).listindex = 1 Then
   in_FLAG_CAN_REPAIR = "N"
Else
   in_FLAG_CAN_REPAIR = ""
End If
If mskDate(2).Text = gConstMskDate Then in_REPAIR_DATE = "" Else in_REPAIR_DATE = DateDMY2YMD(mskDate(2).Text)
If Trim$(MskRepairAt.Text) <> gConstOrgAddressFormat Then
   in_ORG_ID_REPAIR = Trim$(MskRepairAt.tag)
End If
in_PURCHASE_YEAR = Trim$(txtCapPurchase_1.Text)
in_IND_PURCHASE_YEAR = Format_Number(Trim$(txtCapYear_1.Text), 2, False)
in_IND_CURR_YEAR = Format_Number(Trim$(txtCapYearReport_1.Text), 2, False)
in_PURCHASE_AMOUNT = Format_Number(txtCapPrice_1.Text, 2, False)
in_DEFINE_WORK_YEAR = Trim$(txtCapExp_1.Text)
in_VALUE_RUIN = Format_Number(txtCapValNotUse_1.Text, 2, False)
in_VALUE_CURRENT = Format_Number(txtCapPricePersent_1.Text, 2, False)
in_DEPRECIATION_YEAR = Format_Number(txtCapValYear_1.Text, 2, False)
in_DEPRECIATION_TOTAL = Format_Number(txtCapValSum_1.Text, 2, False)
in_VALUE_FINANCE_MINISTRY = Format_Number(txtCapVal_Kg_1.Text, 2, False)
in_VALUE_MACHINE = Format_Number(txtCapMachine_2.Text, 2, False)
in_VALUE_MAC_UNDER = Format_Number(txtCapMachineUnder_2.Text, 2, False)
in_VALUE_BODY = Format_Number(txtCapNum_2.Text, 2, False)
in_VALUE_TOOL_OTHER = Format_Number(txtCapInputOther_2.Text, 2, False)
in_REMARK_OTHER = Trim$(txtCapOther_2.Text)
in_VALUE_OTHER = Format_Number(txtCapVal_2.Text, 2, False)
If OptSale(0).value = True Then
   in_FLAG_DISPOSAL = "Y"
ElseIf OptSale(1).value = True Then
   in_FLAG_DISPOSAL = "N"
End If
in_COMMITTEE_OPINION = Trim$(txtComment_3.Text)
in_IMAGE_ID = Trim$(ImgShow.tag)
in_IMAGE_TYPE = Trim$(ShpShow.tag)
in_JN1_D_ID = Trim$(txtDocNo1.tag)
If Not modUtil.SASDAddVar(gSaSc, pSASD, "JN2_ID", in_JN2_ID) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "DOC_NO", in_DOC_NO) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_ID_OPERATE", in_ORG_ID_OPERATE) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "DOC_DATE", in_DOC_DATE) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "DRIVER_NAME", in_DRIVER_NAME) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "METER", in_METER) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "FLAG_METER_DAMAGE", in_FLAG_METER_DAMAGE) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "EQ_IND_DATE", in_EQ_IND_DATE) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "EQ_IND_ID", in_EQ_IND_ID) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "SUM_AMOUNT", in_SUM_AMOUNT) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "FLAG_CAN_OPERATE", in_FLAG_CAN_OPERATE) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "OPERATE_STOP_DATE", in_OPERATE_STOP_DATE) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "FLAG_CAN_REPAIR", in_FLAG_CAN_REPAIR) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "REPAIR_DATE", in_REPAIR_DATE) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_ID_REPAIR", in_ORG_ID_REPAIR) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "PURCHASE_YEAR", in_PURCHASE_YEAR) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "IND_PURCHASE_YEAR", in_IND_PURCHASE_YEAR) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "IND_CURR_YEAR", in_IND_CURR_YEAR) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "PURCHASE_AMOUNT", in_PURCHASE_AMOUNT) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "DEFINE_WORK_YEAR", in_DEFINE_WORK_YEAR) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "VALUE_RUIN", in_VALUE_RUIN) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "VALUE_CURRENT", in_VALUE_CURRENT) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "DEPRECIATION_YEAR", in_DEPRECIATION_YEAR) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "DEPRECIATION_TOTAL", in_DEPRECIATION_TOTAL) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "VALUE_FINANCE_MINISTRY", in_VALUE_FINANCE_MINISTRY) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "VALUE_MACHINE", in_VALUE_MACHINE) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "VALUE_MAC_UNDER", in_VALUE_MAC_UNDER) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "VALUE_BODY", in_VALUE_BODY) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "VALUE_TOOL_OTHER", in_VALUE_TOOL_OTHER) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "REMARK_OTHER", in_REMARK_OTHER) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "VALUE_OTHER", in_VALUE_OTHER) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "FLAG_DISPOSAL", in_FLAG_DISPOSAL) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "COMMITTEE_OPINION", in_COMMITTEE_OPINION) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "IMAGE_ID", in_IMAGE_ID) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "IMAGE_TYPE", in_IMAGE_TYPE) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "JN1_D_ID", in_JN1_D_ID) Then GoTo BEFORE_EXIT



AddVarMaster = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVarMaster")
   Err.Raise gErrhandler.LastErrNo, "AddVarMaster", gErrhandler.LastErrMsg
End Function

Private Function AddVarDetail(ByVal pSASD As Long) As Boolean
On Error GoTo ErrHandle
Dim in_EQ_SYSTEM_ID As String, in_EQ_IND_D_ID As String
Dim in_REPAIR_TYPE_ID As String, in_AMOUNT As String, sSysTem_Level As String
Dim i, lngRowCount As Long
Dim lngResult As Long
AddVarDetail = False
lngRowCount = 0
For i = 1 To mCArraySystem.ItemCount
   sSysTem_Level = Trim$(mCArraySystem.data(i, CONST_HIDE_SYSTEM_LEVEL_GRD_SYS))
   If sSysTem_Level = "1" Then  'ระบบใหญ่
      lngResult = mCArraySum.FindItem(CONST_HIDE_SYSTEM_ID_GRD_SUM, Trim$(mCArraySystem.data(i, CONST_HIDE_SYSTEM_ID_SYS)))
      If lngResult <> 0 Then
         in_EQ_IND_D_ID = Trim$(mCArraySum.data(lngResult, CONST_INDEX_GRD_SUM))
         in_AMOUNT = Format_Number(Trim$(mCArraySum.data(lngResult, CONST_SUM_REPAIR_GRD_SUM)), 2, False)
         in_EQ_SYSTEM_ID = Trim$(mCArraySum.data(lngResult, CONST_HIDE_SYSTEM_ID_GRD_SUM))
         in_REPAIR_TYPE_ID = Trim$(mCArraySum.data(lngResult, CONST_HIDE_REPAIR_ID_SUM))
      End If
   Else 'ระบบย่อย
      in_EQ_SYSTEM_ID = Trim$(mCArraySystem.data(i, CONST_HIDE_SYSTEM_ID_SYS))
      in_REPAIR_TYPE_ID = Trim$(mCArraySystem.data(i, CONST_HIDE_REPAIR_ID_SYS))
      in_EQ_IND_D_ID = Trim$(mCArraySystem.data(i, CONST_INDEX_GRD_SYS))
      in_AMOUNT = Format_Number(0, 2, False)
   End If
   
   If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "EQ_SYSTEM_ID", in_EQ_SYSTEM_ID, lngRowCount) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "REPAIR_TYPE_ID", in_REPAIR_TYPE_ID, lngRowCount) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "EQ_IND_D_ID", in_EQ_IND_D_ID, lngRowCount) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "AMOUNT", in_AMOUNT, lngRowCount) Then GoTo BEFORE_EXIT
   lngRowCount = lngRowCount + 1
  
Next

If Not modUtil.SASDAddVar(gSaSc, pSASD, "ROW_COUNT", CStr(lngRowCount)) Then GoTo BEFORE_EXIT

AddVarDetail = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVarDetail")
   Err.Raise gErrhandler.LastErrNo, "AddVarDetail", gErrhandler.LastErrMsg
End Function

Private Function Update_ToDB() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String, sDataThai As String
Dim mServiceName As String
Update_ToDB = False

pSASD = gSaSc.SASDAlloc
If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not AddVarMaster(pSASD) Then GoTo BEFORE_EXIT
If Not AddVarDetail(pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
mServiceName = "E8_UpdJN2"
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
If rcode <= 0 Then
   Call GetResMsg(0, GetMsg(edit_Data_Fail), mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DUPLICATE_DATA Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   sDataThai = gSaSc.SASDGetValue(rcode, RET_MSG_TH)
   Call GetResMsg(0, GetMsg(edit_Data_Fail, vbNewLine & sDataThai), sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   sDataThai = gSaSc.SASDGetValue(rcode, "RET_MSG_TH")
   If Len(sDataThai) > 0 Then
      gDetail = sData
      MsgBox sDataThai, vbExclamation
      GoTo BEFORE_EXIT
   End If
   Call GetResMsg(0, GetMsg(edit_Data_Fail), sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

Update_ToDB = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Update_ToDB")
   Err.Raise gErrhandler.LastErrNo, "Update_ToDB", gErrhandler.LastErrMsg
End Function

Private Function Insert_ToDB() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String, sDataThai As String
Dim mServiceName As String
Insert_ToDB = False

pSASD = gSaSc.SASDAlloc
If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not AddVarMaster(pSASD) Then GoTo BEFORE_EXIT
If Not AddVarDetail(pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
mServiceName = "E8_InsJN2"
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
If rcode <= 0 Then
   Call GetResMsg(0, GetMsg(Add_Data_Fail), mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DUPLICATE_DATA Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   sDataThai = gSaSc.SASDGetValue(rcode, RET_MSG_TH)
   Call GetResMsg(0, GetMsg(Add_Data_Fail, vbNewLine & sDataThai), sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   sDataThai = gSaSc.SASDGetValue(rcode, "RET_MSG_TH")
   If Len(sDataThai) > 0 Then
      gDetail = sData
      MsgBox sDataThai, vbExclamation
      GoTo BEFORE_EXIT
   End If
   Call GetResMsg(0, GetMsg(Add_Data_Fail), sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

Insert_ToDB = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Insert_ToDB")
   Err.Raise gErrhandler.LastErrNo, "Insert_ToDB", gErrhandler.LastErrMsg
End Function

Private Sub GetData(ByVal rcode As Long)
On Error GoTo ErrHandle
Dim sFlag As String, sMskDate As String
Dim sUsrCreate As String, sUsrCreateDate As String
Dim sUsrUpdate As String, sUsrUpdateDate As String
Dim sSP_ID As String

txtDocNo.tag = SASDGetValue(gSaSc, rcode, "JN2_ID")
txtDocNo1.tag = SASDGetValue(gSaSc, rcode, "JN1_D_ID")
txtDocNo1.Text = SASDGetValue(gSaSc, rcode, "DOC_NO_JN1")
txtYear.Text = SASDGetValue(gSaSc, rcode, "BUDGET_YEAR")
sMskDate = SASDGetValue(gSaSc, rcode, "DOC_DATE")
mJN1DocDate = SASDGetValue(gSaSc, rcode, "JN1DOC_DATE")
If sMskDate <> "" Then
   mskDate(0).Text = ThaiDate(sMskDate, True)
End If
If mJN1DocDate <> "" Then
   mJN1DocDate = ThaiDate(mJN1DocDate, True)
End If
MskMachine.Text = Format_Machine(SASDGetValue(gSaSc, rcode, "DOH_NO"))
txtTypeMachine.Text = SASDGetValue(gSaSc, rcode, "DOH_NAME")
txtBrand.Text = SASDGetValue(gSaSc, rcode, "EQ_MAKE_MODEL_NAME")
txtMile.Text = SASDGetValue(gSaSc, rcode, "METER")
sSP_ID = SASDGetValue(gSaSc, rcode, "SP_ID")
mCheckLockMeter = False
If val(sSP_ID) = 1 Then
   lblUnitMeter.Caption = "ช.ม."
   txtMile.Locked = False
   txtMile.TabStop = True
ElseIf val(sSP_ID) = 3 Then
   lblUnitMeter.Caption = "ก.ม."
   txtMile.Locked = False
   txtMile.TabStop = True
Else
   txtMile.Text = "0"
   lblUnitMeter.Caption = "วัน"
   mCheckLockMeter = True
   txtMile.Locked = True
   txtMile.TabStop = False
End If

sFlag = SASDGetValue(gSaSc, rcode, "FLAG_METER_DAMAGE")
If sFlag = "Y" Then ChkOpt.value = CHK_TRUE Else ChkOpt.value = CHK_FALSE
txtMotor.Text = SASDGetValue(gSaSc, rcode, "ENGINE_NUM")
txtCasscic.Text = SASDGetValue(gSaSc, rcode, "CHASSIS_NUM")
MskAddress.Text = Format_OrgAddress(SASDGetValue(gSaSc, rcode, "ORG_CODE_OPERATE"))
MskAddress.tag = SASDGetValue(gSaSc, rcode, "ORG_ID_OPERATE")
cboDriver.Text = SASDGetValue(gSaSc, rcode, "DRIVER_NAME")
txtIndex(0).Text = SASDGetValue(gSaSc, rcode, "EQ_IND_ID")
txtIndex(1).Text = Format_Number(SASDGetValue(gSaSc, rcode, "SUM_AMOUNT"), 2, True)
sFlag = SASDGetValue(gSaSc, rcode, "FLAG_CAN_OPERATE")
If sFlag = "Y" Then
   CboSelect(0).listindex = 0
ElseIf sFlag = "N" Then
   CboSelect(0).listindex = 1
Else
   CboSelect(0).listindex = 2
End If

sMskDate = ThaiDate(SASDGetValue(gSaSc, rcode, "OPERATE_STOP_DATE"), True)
If sMskDate <> "" Then mskDate(1).Text = sMskDate Else mskDate(1).Text = gConstMskDate

sFlag = SASDGetValue(gSaSc, rcode, "FLAG_CAN_REPAIR")
If sFlag = "Y" Then
   CboSelect(1).listindex = 0
ElseIf sFlag = "N" Then
   CboSelect(1).listindex = 1
Else
   CboSelect(1).listindex = 2
End If

sMskDate = ThaiDate(SASDGetValue(gSaSc, rcode, "REPAIR_DATE"), True)
If sMskDate <> "" Then mskDate(2).Text = sMskDate Else mskDate(2).Text = gConstMskDate

MskRepairAt.Text = Format_OrgAddress(SASDGetValue(gSaSc, rcode, "ORG_CODE_REPAIR"))
MskRepairAt.tag = SASDGetValue(gSaSc, rcode, "ORG_ID_REPAIR")
txtCapPurchase_1.Text = SASDGetValue(gSaSc, rcode, "PURCHASE_YEAR")
txtCapYear_1.Text = Format_Number(SASDGetValue(gSaSc, rcode, "IND_PURCHASE_YEAR"), 2, True)
txtCapYearReport_1.Text = Format_Number(SASDGetValue(gSaSc, rcode, "IND_CURR_YEAR"), 2, True)
txtCapPrice_1.Text = Format_Number(SASDGetValue(gSaSc, rcode, "PURCHASE_AMOUNT"), 2)
txtCapExp_1.Text = SASDGetValue(gSaSc, rcode, "DEFINE_WORK_YEAR")
txtCapReal_1.Text = SASDGetValue(gSaSc, rcode, "REAL_LIFE")
txtCapValNotUse_1.Text = Format_Number(SASDGetValue(gSaSc, rcode, "VALUE_RUIN"), 2)
txtCapPricePersent_1.Text = Format_Number(SASDGetValue(gSaSc, rcode, "VALUE_CURRENT"), 2)
txtCapValYear_1.Text = Format_Number(SASDGetValue(gSaSc, rcode, "DEPRECIATION_YEAR"), 2)
txtCapValSum_1.Text = Format_Number(SASDGetValue(gSaSc, rcode, "DEPRECIATION_TOTAL"), 2)
txtCapVal_Kg_1.Text = Format_Number(SASDGetValue(gSaSc, rcode, "VALUE_FINANCE_MINISTRY"), 2)
txtCapMachine_2.Text = Format_Number(SASDGetValue(gSaSc, rcode, "VALUE_MACHINE"), 2)
txtCapMachineUnder_2.Text = Format_Number(SASDGetValue(gSaSc, rcode, "VALUE_MAC_UNDER"), 2)
txtCapNum_2.Text = Format_Number(SASDGetValue(gSaSc, rcode, "VALUE_BODY"), 2)
txtCapInputOther_2.Text = Format_Number(SASDGetValue(gSaSc, rcode, "VALUE_TOOL_OTHER"), 2)
txtCapSum_2.Text = val(Format_Number(txtCapMachine_2.Text, 2, False)) + val(Format_Number(txtCapMachineUnder_2.Text, 2, False)) + val(Format_Number(txtCapNum_2.Text, 2, False)) + val(Format_Number(txtCapInputOther_2.Text, 2, False))
txtCapSum_2.Text = Format_Number(txtCapSum_2.Text, 2)
txtCapOther_2.Text = SASDGetValue(gSaSc, rcode, "REMARK_OTHER")
txtCapVal_2.Text = Format_Number(SASDGetValue(gSaSc, rcode, "VALUE_OTHER"), 2)
txtCapVal_Sum_2.Text = val(Format_Number(txtCapSum_2.Text, 2, False)) + val(Format_Number(txtCapVal_2.Text, 2, False))
txtCapVal_Sum_2.Text = Format_Number(txtCapVal_Sum_2.Text, 2)
txtCapValUnit_2.Text = Format_Number(SASDGetValue(gSaSc, rcode, "EQUIP_VALUE"), 2)
If val(Format_Number(txtCapValUnit_2.Text, 2, False)) < 1 Then
   txtCapValUnit_2.Text = "1.00"
End If
sFlag = SASDGetValue(gSaSc, rcode, "FLAG_DISPOSAL")
If sFlag = "Y" Then OptSale(0).value = True Else OptSale(1).value = True
ShpShow.tag = SASDGetValue(gSaSc, rcode, "IMAGE_TYPE")
ImgShow.tag = SASDGetValue(gSaSc, rcode, "IMAGE_ID")
txtComment_3.Text = SASDGetValue(gSaSc, rcode, "COMMITTEE_OPINION")
sMskDate = ThaiDate(SASDGetValue(gSaSc, rcode, "EQ_IND_DATE"), True)
If sMskDate <> "" Then mskDate(3).Text = sMskDate Else mskDate(3).Text = gConstMskDate
txtCommitt_1.Text = SASDGetValue(gSaSc, rcode, "COMMITTEE_NAME1")
txtCommitt_2.Text = SASDGetValue(gSaSc, rcode, "COMMITTEE_NAME2")
txtCommitt_3.Text = SASDGetValue(gSaSc, rcode, "COMMITTEE_NAME3")
sFlag = SASDGetValue(gSaSc, rcode, "FLAG_OFFICER_DISPOSAL")
If sFlag = "Y" Then
   txtDataCen(0).Text = "ควรจำหน่าย"
ElseIf sFlag = "N" Then
   txtDataCen(0).Text = "ควรระงับ"
Else
   txtDataCen(0).Text = ""
End If

sFlag = SASDGetValue(gSaSc, rcode, "FLAG_OFFICER_AFT")
If sFlag = "Y" Then
   txtOfficer_aft.Text = "ควรจำหน่าย"
ElseIf sFlag = "N" Then
   txtOfficer_aft.Text = "ควรระงับ"
Else
   txtOfficer_aft.Text = ""
End If


txtDataCen(1).Text = SASDGetValue(gSaSc, rcode, "REASON_DISPOSAL_NAME")
txtDataCen(2).Text = SASDGetValue(gSaSc, rcode, "OFFICER_OPINION")
txtDataCen(3).Text = SASDGetValue(gSaSc, rcode, "PRE_OFFICER_NAME")
txtDataCen(5).Text = ThaiDate(SASDGetValue(gSaSc, rcode, "PRE_OFFICER_DATE"), True)
txtDataCen(4).Text = SASDGetValue(gSaSc, rcode, "PRE_CREATE_USER")
txtDataCen(6).Text = ThaiDate(SASDGetValue(gSaSc, rcode, "PRE_CREATE_DATETIME"))

sFlag = SASDGetValue(gSaSc, rcode, "FLAG_APPROVE")
If sFlag = "Y" Then
   txtDataPass(0).Text = gConstFLAG_APPROVE_Y
ElseIf sFlag = "N" Then
   txtDataPass(0).Text = gConstFLAG_APPROVE_N
Else
   txtDataPass(0).Text = ""
End If

txtDataPass(1).Text = ThaiDate(SASDGetValue(gSaSc, rcode, "APPROVE_DATE"), True)
txtDataPass(2).Text = SASDGetValue(gSaSc, rcode, "APP_CREATE_USER")
txtDataPass(3).Text = ThaiDate(SASDGetValue(gSaSc, rcode, "APP_CREATE_DATETIME"))

sUsrCreate = SASDGetValue(gSaSc, rcode, "CREATE_USER")
sUsrCreateDate = SASDGetValue(gSaSc, rcode, "CREATE_DATETIME")
sUsrUpdate = SASDGetValue(gSaSc, rcode, "UPDATE_USER")
sUsrUpdateDate = SASDGetValue(gSaSc, rcode, "UPDATE_DATETIME")
txtUsrCreate.Text = sUsrCreate
txtUsrDate.Text = ThaiDate(sUsrCreateDate)
txtUsrUpdate.Text = sUsrUpdate
txtUsrUpdateDate.Text = ThaiDate(sUsrUpdateDate)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Sub

Private Sub ShowImage()
On Error GoTo ErrHandle
Dim mSmtis As clsSmtis
Set mSmtis = New clsSmtis
Dim sPathFile As String, sFileName As String
Dim FileID As Long
If Trim$(ShpShow.tag) <> "" And Trim$(ImgShow.tag) <> "" Then
   sPathFile = gAppPathSmtis
   sFileName = Format_Machine(MskMachine.Text, False) & "." & ShpShow.tag
   FileID = ImgShow.tag
   If Not mSmtis.Connect(SmartTisC, gSmtisConnectType.EQUIP) Then GoTo BEFORE_EXIT
   If Not mSmtis.RecvFile(SmartTisC, sPathFile, sFileName, FileID) Then GoTo BEFORE_EXIT
   ImgShow.Picture = VB.LoadPicture(sPathFile & sFileName)
   Call ShowVSPort
   Call mSmtis.DisConnect(SmartTisC)
Else
   ImgShow.Picture = VB.LoadPicture()
   Call ShowVSPort
End If

BEFORE_EXIT:
   If Not mSmtis Is Nothing Then Set mSmtis = Nothing
   Exit Sub
ErrHandle:
   If Not mSmtis Is Nothing Then Set mSmtis = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "ShowImage")
   Err.Raise gErrhandler.LastErrNo, "ShowImage", gErrhandler.LastErrMsg
End Sub

Private Sub ShowVSPort()
On Error GoTo ErrHandle
   If ImgShow.Width > VSVPortImage.VirtualWidth Then
      VSVPortImage.VirtualWidth = ImgShow.Width
   End If
   If ImgShow.Height > VSVPortImage.VirtualHeight Then
      VSVPortImage.VirtualHeight = ImgShow.Height
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowVSPort")
   Err.Raise gErrhandler.LastErrNo, "ShowVSPort", gErrhandler.LastErrMsg
End Sub

Private Function LoadDataSystem(ByRef ErrCode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim pDataSystem() As String
Dim mServiceName As String
Dim i As Long
Dim inEQ_TypeCode As String
Dim sSysTem As String
LoadDataSystem = False


inEQ_TypeCode = Mid$(MskMachine.Text, 1, 2)

pSASD = gSaSc.SASDAlloc
If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE", inEQ_TypeCode) Then GoTo BEFORE_EXIT
mServiceName = "E8_LstEquipSystemJN2"
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT

If rcode <= 0 Then
   Call GetResMsg(ERR_CODE_LOAD_FAIL, "ระบบ", mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DATA_NOT_FOUND Then
   ErrCode = ERR_CODE_NO_DATA
   Call GetResMsg(0, GetMsg(No_Data_Found, "ระบบ"), , vbInformation, MSG_TITLE_INFORMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, "ระบบ", sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, ROW_COUNT)
Rowcount = val(sData)
ReDim pDataSystem(CONST_COUNT_SYSTEM_GRD_SYS - 1) As String

For i = 0 To Rowcount - 1
   sSysTem = SASDGetValue_Array(gSaSc, rcode, "EQ_SYSTEM_LEVEL", i)
   pDataSystem(CONST_HIDE_SYSTEM_LEVEL_GRD_SYS) = sSysTem
   pDataSystem(CONST_HIDE_REF_SYSTEM_ID_GRD_SYS) = SASDGetValue_Array(gSaSc, rcode, "REF_EQ_SYSTEM_ID", i)
   pDataSystem(CONST_SYSTEM_GRD_SYS) = SASDGetValue_Array(gSaSc, rcode, "EQ_SYSTEM_CODE", i)
   
   If Trim$(sSysTem) = "1" Then  ' ระบบใหญ่
      'pDataSystem(CONST_SYSTEM_GRD_SYS) = SASDGetValue_Array(gSASc, rcode, "EQ_SYSTEM_CODE", i)
      pDataSystem(CONST_DETAIL_GRD_SYS) = SASDGetValue_Array(gSaSc, rcode, "EQ_SYSTEM_NAME", i)
      pDataSystem(CONST_INDEX_GRD_SYS) = ""
      pDataSystem(CONST_REPAIR_GRD_SYS) = ""
      pDataSystem(CONST_HIDE_SYSTEM_ID_SYS) = SASDGetValue_Array(gSaSc, rcode, "EQ_SYSTEM_ID", i)
      pDataSystem(CONST_HIDE_REPAIR_ID_SYS) = ""
      pDataSystem(CONST_HIDE_REPAIR_CODE_GRD_SYS) = ""
      pDataSystem(CONST_HIDE_INDEX_GRD_SYS) = ""
      pDataSystem(CONST_HIDE_SUM_REPAIR_GRD_SYS) = ""
     
      mCArraySystem.Add pDataSystem
      
   Else ' ระบบย่อย
      'pDataSystem(CONST_SYSTEM_GRD_SYS) = ""
      pDataSystem(CONST_DETAIL_GRD_SYS) = SASDGetValue_Array(gSaSc, rcode, "EQ_SYSTEM_NAME", i)
      pDataSystem(CONST_INDEX_GRD_SYS) = ""
      pDataSystem(CONST_REPAIR_GRD_SYS) = ""
      pDataSystem(CONST_HIDE_SYSTEM_ID_SYS) = SASDGetValue_Array(gSaSc, rcode, "EQ_SYSTEM_ID", i)
      pDataSystem(CONST_HIDE_REPAIR_ID_SYS) = ""
      pDataSystem(CONST_HIDE_INDEX_GRD_SYS) = ""
      pDataSystem(CONST_HIDE_SUM_REPAIR_GRD_SYS) = ""
      pDataSystem(CONST_HIDE_REPAIR_CODE_GRD_SYS) = ""
      
      mCArraySystem.Add pDataSystem
      
   End If
     
Next


mCGridExSystem.Rebind
mCGridExSum.Rebind
Call CheckScroll_GrdSystem
Call CheckScroll_GrdSum

LoadDataSystem = True


BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataSystem")
   Err.Raise gErrhandler.LastErrNo, "LoadDataSystem", gErrhandler.LastErrMsg
End Function


Private Function LoadData(ByRef ErrCode As Long, ByVal sServiceType As String, sCode As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim pData() As String
Dim mServiceName As String
Dim i As Long
LoadData = False
mCArraySystem.Clear
mCArraySum.Clear
mCGridExSystem.Rebind
mCGridExSum.Rebind

pSASD = gSaSc.SASDAlloc
If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", sServiceType) Then GoTo BEFORE_EXIT

mServiceOptionE8_GetJN2 = sServiceType
mJN2_ID_DOC_NO = sCode

If sServiceType = "S" Then
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "JN2_ID", sCode) Then GoTo BEFORE_EXIT
Else
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "DOC_NO", sCode) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
End If
mServiceName = "E8_GetJN2"
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT

If rcode <= 0 Then
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DATA_NOT_FOUND Then
   LoadData = True
   ErrCode = ERR_CODE_NO_DATA
   If gCurrBudgetEquipType = gConst_IN_BUDGET Then
      Call GetResMsg(0, GetMsg(No_Data_Found, "เลขที่ตรวจสภาพเครื่องจักรกล เพื่อจำหน่าย"), , vbInformation, MSG_TITLE_INFORMATION)
   Else
      Call GetResMsg(0, GetMsg(No_Data_Found, "เลขที่ จน.2"), , vbInformation, MSG_TITLE_INFORMATION)
   End If
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

Call GetData(rcode)
Call GetDataDetail(rcode)

Call Change_EditType(EditNone)
mCGridExSystem.Rebind
mCGridExSum.Rebind
Call CheckScroll_GrdSystem
Call CheckScroll_GrdSum


LoadData = True


BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function


Private Sub Enable_Master(ByVal ErrCode As Long)
On Error GoTo ErrHandle

If ErrCode = ERR_CODE_NO_DATA Then

      cmdAdd.enabled = cBoolTag(cmdAdd.tag)  'True
      cmdEdit.enabled = False
      cmdDelete.enabled = False
      cmdPrint.enabled = False
      cmdSearch.enabled = cBoolTag(cmdSearch.tag)   'True
      cmdEdit.Visible = False
      cmdDelete.Visible = False
      cmdPrint.Visible = False
      cmdSearch.Visible = True
      cmdAdd.Visible = True

Else
      cmdAdd.enabled = cBoolTag(cmdAdd.tag) 'True
      cmdEdit.enabled = cBoolTag(cmdEdit.tag) 'True
      cmdDelete.enabled = cBoolTag(cmdDelete.tag) '  True
      cmdPrint.enabled = cBoolTag(cmdPrint.tag) '   True
      cmdSearch.enabled = cBoolTag(cmdSearch.tag) '   True
      cmdEdit.Visible = True
      cmdDelete.Visible = True
      cmdPrint.Visible = True
      cmdSearch.Visible = True
      cmdAdd.Visible = True
      cmdImage.enabled = False 'True
      cmdShowImage.enabled = cBoolTag(cmdSearch.tag) ' True
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Enable_Master")
   Err.Raise gErrhandler.LastErrNo, "Enable_Master", gErrhandler.LastErrMsg
End Sub


Private Sub cmdImage_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim frm As frmEMSS849
Dim mFileID As String
Dim mFileType As String


If Not Validate_MskMachine(MskMachine, True, "หมายเลขเครื่องจักรกล") Then
   GoTo BEFORE_EXIT
End If

Set frm = New frmEMSS849
 frm.gDOH_NO = Trim$(MskMachine.Text)
 frm.gDOH_Name = Trim$(txtTypeMachine.Text)
 frm.gFileID = Trim$(ImgShow.tag)
 frm.gFileType = Trim$(ShpShow.tag)
 frm.gJN2_ID = Trim$(txtDocNo.tag)
 frm.show vbModal
 Me.MousePointer = 11
 mFileID = Trim$(frm.gFileID)
 mFileType = Trim$(frm.gFileType)
 If Trim$(ShpShow.tag) <> mFileType Or Trim$(ImgShow.tag) <> mFileID Then
   ShpShow.tag = mFileType
   ImgShow.tag = mFileID
 End If
 
 If Trim$(ShpShow.tag) <> "" And Trim$(ImgShow.tag) <> "" Then
   Call ShowImage
 Else
   ImgShow.Picture = VB.LoadPicture()
 End If
   
BEFORE_EXIT:
   Me.MousePointer = 0
   If Not frm Is Nothing Then Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Me.MousePointer = 0
   If Not frm Is Nothing Then Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdImage_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function PrintReport(ErrCode As Long) As Boolean
On Error GoTo ErrHandle
Dim clsReport As clsReport

   PrintReport = False

   Set clsReport = New ClsRptEMSF802
   Load frmPreview
   Set clsReport.VSPrinter = frmPreview.mSVSP
   
   Call clsReport.AddParam(mJN2_ID_DOC_NO, "JN2_ID_DOC_NO")
   Call clsReport.AddParam(Trim$(txtDocNo.Text), "JN2_DOC_NO")
   Call clsReport.AddParam(mServiceOptionE8_GetJN2, "SERVICE_OPTION")
   Call clsReport.AddParam("", "ORG_ID")

   If Not clsReport.Prints(ErrCode) Then GoTo BEFORE_EXIT
   
   PrintReport = True
   
BEFORE_EXIT:
   Set clsReport = Nothing
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintReport")
   Err.Raise gErrhandler.LastErrNo, "PrintReport", gErrhandler.LastErrMsg
End Function

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim ErrCode As Long

   If Not PrintReport(ErrCode) Then GoTo BEFORE_EXIT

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

Dim sDocNo As String
Dim ErrCode As Long

If Not Validate_Data Then GoTo BEFORE_EXIT
sDocNo = Trim$(txtDocNo.Text)
If mScreenMode.Mode = Add Then
   If Not Insert_ToDB Then GoTo BEFORE_EXIT
Else
   If Not Update_ToDB Then GoTo BEFORE_EXIT
End If

mScreenMode.Mode = Initial
Call bSetUI(mScreenMode.Mode)
Call mCArraySystem.Clear
Call mCGridExSystem.DataClear
Call mCGridExSystem.Rebind
Call mCArraySum.Clear
Call mCGridExSum.DataClear
Call mCGridExSum.Rebind

txtDocNo.Text = sDocNo
If Not LoadData(ErrCode, "E", sDocNo) Then GoTo BEFORE_EXIT
Call Enable_Master(ErrCode)
mLock.UnlockUI
If txtDocNo.enabled Then txtDocNo.SetFocus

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

   Call ShowPopUpDocNo(0)
   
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

Private Sub cmdShowImage_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call ShowImage
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdShowImage_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdState_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call Calculate_Index
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdState_Click")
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
   Dim PageTitel As String
   PageTitel = TITLE_NAME
   If gCurrBudgetEquipType = gConst_IN_BUDGET Then
      PageTitel = "การตรวจสภาพเครื่องจักรกล เพื่อจำหน่าย"
      Label1.Caption = "เลขที่ตรวจสภาพเครื่องจักรกลเพื่อจำหน่าย "
      Label4.Caption = "อ้างอิงเลขที่บัญชีเครื่องจักรกลที่ควรจำหน่าย "
   End If
   frmMain.cStatusBar1.FormNo = SCREEN_ID
   frmMain.lblScreenName.Caption = PageTitel
   Call HideMainMenu(True)
   Call Refresh_Tab_Control(Me)
   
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

Private Sub SETUI()
On Error GoTo ErrHandle

 
   fraBackGround.Top = FRA_BACK_TOP: fraBackGround.Left = FRA_BACK_LEFT
   fraBackGround.Height = FRA_BACK_HEIGHT: fraBackGround.Width = FRA_BACK_WIDTH
   fraBackGround.BorderStyle = 0
   
   fraMain.Top = MAIN_TOP: fraMain.Left = MAIN_LEFT
   fraMain.Height = MAIN_HEIGHT: fraMain.Width = MAIN_WIDTH

   fraButtom.Top = FBUTTOM_TOP: fraButtom.Left = FBUTTOM_LEFT
   fraButtom.Height = FBUTTOM_HEIGHT: fraButtom.Width = FBUTTOM_WIDTH

   fraUserDate.Top = FUSR_TOP: fraUserDate.Left = FUSR_LEFT
   fraUserDate.Height = FUSR_HEIGHT: fraButtom.Width = FUSR_WIDTH
   
   Shape.Top = SHAPE_TOP: Shape.Left = SHAPE_LEFT
   Shape.Height = SHAPE_HEIGHT: Shape.Width = SHAPE_WIDTH
   
   fra1.Top = F_TOP: fra1.Left = F_LEFT
   fra1.Height = F_HEIGHT: fra1.Width = F_WIDTH
   fra1.BorderStyle = 0
   
   fra2.Top = F_TOP: fra2.Left = F_LEFT
   fra2.Height = F_HEIGHT: fra2.Width = F_WIDTH
   fra2.BorderStyle = 0
   
   fra3.Top = F_TOP: fra3.Left = F_LEFT
   fra3.Height = F_HEIGHT: fra3.Width = F_WIDTH
   fra3.BorderStyle = 0
   
   VSViewPort1.Top = VIEW_TOP: VSViewPort1.Height = VIEW_HEIGHT
   VSViewPort1.Width = VIEW_WIDTH: VSViewPort1.Left = VIEW_LEFT
   VSViewPort1.VirtualHeight = 15000
   VSViewPort1.VirtualWidth = 10000
   fra2_1.BorderStyle = 0
   fra2_2.BorderStyle = 0
   fra2_3.BorderStyle = 0
   fraCaption.BorderStyle = 0
   
   fra2_1.Top = FRA2_1_TOP: fra2_1.Left = FRA2_1_LEFT
   fra2_1.Width = FRA2_1_WIDTH: fra2_1.Height = FRA2_1_HEIGHT
   
   fra2_2.Top = FRA2_2_TOP: fra2_2.Left = FRA2_2_LEFT
   fra2_2.Width = FRA2_2_WIDTH: fra2_2.Height = FRA2_2_HEIGHT
   
   fra2_3.Top = FRA2_3_TOP: fra2_3.Left = FRA2_3_LEFT
   fra2_3.Width = FRA2_3_WIDTH: fra2_3.Height = FRA2_3_HEIGHT
   
   fra2_2.Top = fra2_1.Top + 5085
   fra2_3.Top = fra2_2.Top + 4110
   
   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
      MskMachine.Mask = gConstMachineMask9
   Else ' นอกเงินทุน
      MskMachine.Mask = gConstMachineMask8
   End If
   
   Call stbDetail.AddMenu(" ข้อมูลดัชนีสภาพฯ/ประเมินค่าซ่อม")
   Call stbDetail.AddMenu("ข้อมูลประเมินราคา")
   Call stbDetail.AddMenu("ข้อมูลพิจารณา")
   stbDetail.ShowMenu

   fra1.BackColor = COLOR_TAB_PANEL
   fra2.BackColor = COLOR_TAB_PANEL
   fra3.BackColor = COLOR_TAB_PANEL
   fra3_1.BackColor = COLOR_TAB_PANEL
   fra3_2.BackColor = COLOR_TAB_PANEL
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SETUI")
   Err.Raise gErrhandler.LastErrNo, "SETUI", gErrhandler.LastErrMsg
End Sub

Private Sub InitGridSysTem()
On Error GoTo ErrHandle
'grdSystem.เครื่องตัดหญ้าแบบสะพาย

Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Call Grid_Init_Default(grdSystem, False, True, True)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ระบบ", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายละเอียด", 5, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditTextBox, "ดัชนี", 3, jgexAlignCenter, , 1)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditTextBox, "การซ่อม", 3, jgexAlignCenter, , 1)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "SystemID", 0, jgexAlignLeft, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "RepairID", 0, jgexAlignLeft, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "RepairCode", 0, jgexAlignLeft, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "HideIndex", 0, jgexAlignLeft, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "HideSumRepair", 0, jgexAlignLeft, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "SystemLevel", 0, jgexAlignLeft, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "RefSystemID", 0, jgexAlignLeft, , , False)
m_TotalWidth = 13
   
Call CrateGrid(grdSystem, m_GXColumns, m_TotalWidth, 300)

grdSystem.AllowEdit = True

Set mCGridExSystem = New CGridEX
Set mCArraySystem = New CgrdArray
Call mCArraySystem.init(CONST_COUNT_SYSTEM_GRD_SYS)
Call mCGridExSystem.InitObject(grdSystem, mCArraySystem, , False)

mCGridExSystem.ColumnFormat(CONST_INDEX_GRD_SYS + 1) = cfNumeric
mCGridExSystem.ColumnFormat(CONST_REPAIR_GRD_SYS + 1) = cfUpperCase

'Call mCGridExSystem.Prompt_Add(CONST_INDEX_GRD_SYS + 1)
'Call mCGridExSystem.Prompt_Add(CONST_REPAIR_GRD_SYS + 1)
mCGridExSystem.AutoSortColumn = False
'grdSystem.ColumnAutoResize = true
grdSystem.ColumnAutoResize = False

grdSystem.Columns(CONST_SYSTEM_GRD_SYS + 1).Width = 570
grdSystem.Columns(CONST_DETAIL_GRD_SYS + 1).Width = 2610
grdSystem.Columns(CONST_INDEX_GRD_SYS + 3).Width = 570

'Call TestData_System
'mCGridExSystem.Rebind
'Call CheckScroll_GrdSystem


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGridSysTem")
   Err.Raise gErrhandler.LastErrNo, "InitGridSysTem", gErrhandler.LastErrMsg
End Sub

Private Sub InitGridSummary()
On Error GoTo ErrHandle

Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Call Grid_Init_Default(grdSummary, False, True, True)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัส", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ระบบ", 8, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ดัชนี", 3, jgexAlignCenter, , 1)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditTextBox, "การซ่อม", 4, jgexAlignCenter, , 1)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditTextBox, "ประเมินค่าซ่อม", 6, jgexAlignRight, , 16)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "RepairID", 0, jgexAlignLeft, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "SysTemID", 0, jgexAlignLeft, , , False)
m_TotalWidth = 23
   
Call CrateGrid(grdSummary, m_GXColumns, m_TotalWidth, 320)

grdSummary.AllowEdit = True

Set mCGridExSum = New CGridEX
Set mCArraySum = New CgrdArray
Call mCArraySum.init(CONST_COUNT_SUM_GRD_SUM)
Call mCGridExSum.InitObject(grdSummary, mCArraySum, , False)
mCGridExSum.AutoSortColumn = False

mCGridExSum.ColumnFormat(CONST_REPAIR_CODE_GRD_SUM + 1) = cfUpperCase
mCGridExSum.ColumnFormat(CONST_SUM_REPAIR_GRD_SUM + 1) = cfNumberFloat
'Call mCGridExSum.Prompt_Add(CONST_REPAIR_CODE_GRD_SUM + 1)
'Call mCGridExSum.Prompt_Add(CONST_SUM_REPAIR_GRD_SUM + 1)
grdSummary.Columns(CONST_SUM_REPAIR_GRD_SUM + 1).MaxLength = 22
'grdSummary.ColumnAutoResize = True
grdSystem.ColumnAutoResize = False
'grdSummary.Columns(CONST_SUM_REPAIR_GRD_SUM + 1).Width = 1705
'grdSummary.Columns(CONST_SYSTEM_CODE_GRD_SUM + 1).Width = 405
'grdSummary.Columns(CONST_DETAIL_GRD_SUM + 1).Width = 1815

'Call TestData_Sum
'mCGridExSum.Rebind
'Call CheckScroll_GrdSum

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGridSummary")
   Err.Raise gErrhandler.LastErrNo, "InitGridSummary", gErrhandler.LastErrMsg
End Sub


Private Sub CheckScroll_GrdSystem()
On Error GoTo ErrHandle

If grdSystem.ItemCount > 11 Then
   grdSystem.ColumnAutoResize = True
Else
   grdSystem.ColumnAutoResize = False
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckScroll_GrdSystem")
   Err.Raise gErrhandler.LastErrNo, "CheckScroll_GrdSystem", gErrhandler.LastErrMsg
End Sub

Private Sub CheckScroll_GrdSum()
On Error GoTo ErrHandle

If grdSummary.ItemCount > 11 Then
   grdSummary.ColumnAutoResize = True
Else
   grdSummary.ColumnAutoResize = False
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckScroll_GrdSum")
   Err.Raise gErrhandler.LastErrNo, "CheckScroll_GrdSum", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
Set mLock = New clsLockUI
Call mLock.init(Me)

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   '!!! Must Call ControlPermission Before InitForm_Stype !!!
   Call ControlPermission
   Call InitForm_Style(Me, , True)

   Call SETUI
   Call InitFormatStyles
   Call LoadCombo
   If Not LoadData_Repair_Code Then Call CHECK_ENABLED_UI(Me, False, cmdExit.Name):  GoTo BEFORE_EXIT
   Call InitGridSysTem
   Call InitGridSummary
   mScreenMode.Mode = Initial
   Call bSetUI(mScreenMode.Mode)
   mLock.UnlockUI
   stbDetail.Selected(0) = True
   
   cboDriver.Clone = gCboOfficer
   cboDriver.LockLevel = cbsOffice
   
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

Private Function ControlPermission() As Boolean
On Error GoTo ErrHandle
   Me.tag = mOBJECT_CODE
   cmdAdd.tag = gE8_CMD_ADD
   cmdEdit.tag = gE8_CMD_EDIT
   cmdDelete.tag = gE8_CMD_DELETE
   cmdPrint.tag = gE8_CMD_PRINT
   cmdSearch.tag = gE8_CMD_SERACH
   cmdFind(0).tag = gE8_CMD_SERACH
'   Call SetTagPermission(Me, mOBJECT_CODE, True)
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ControlPermission")
   Err.Raise gErrhandler.LastErrNo, "ControlPermission", gErrhandler.LastErrMsg
End Function



Private Sub InitFormatStyles()
On Error GoTo ErrHandle
Dim fscustom As JSFormatStyle

  Set fscustom = grdSystem.FormatStyles.Add("system")
      fscustom.BackColor = &HE2D9BA
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitFormatStyles")
   Err.Raise gErrhandler.LastErrNo, "InitFormatStyles", gErrhandler.LastErrMsg
End Sub

Private Sub LoadCombo()
On Error GoTo ErrHandle
Dim i As Integer
'ได้
'ไม่ได้
'""
For i = 0 To CboSelect.UBound
   CboSelect(i).Clear
   CboSelect(i).AddItem "ได้"
   CboSelect(i).AddItem "ไม่ได้"
   CboSelect(i).AddItem ""
Next

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadCombo")
   Err.Raise gErrhandler.LastErrNo, "LoadCombo", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   If Not mCGridExSystem Is Nothing Then Set mCGridExSystem = Nothing
   If Not mCArraySystem Is Nothing Then Set mCArraySystem = Nothing
   If Not mCGridExSum Is Nothing Then Set mCGridExSum = Nothing
   If Not mCArraySum Is Nothing Then Set mCArraySum = Nothing
   If Not mLock Is Nothing Then Set mLock = Nothing
   Call stbDetail.UsrTabTerminate_EX
   Set frmEMSS803 = Nothing
   Call ShowMainMenu(True)
    

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function Check_Repair_Code(ByVal sRepairCode As String, ByRef sRepairID As String, ByRef sRepairName As String) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Check_Repair_Code = False

If UBound(mArRepairType) <> -1 Then
   For i = 0 To UBound(mArRepairType)
      If Trim$(mArRepairType(i).REPAIR_TYPE_CODE) = sRepairCode Then
         sRepairID = mArRepairType(i).REPAIR_TYPE_ID
         sRepairName = mArRepairType(i).REPAIR_TYPE_NAME
         Check_Repair_Code = True
         GoTo BEFORE_EXIT
      End If
   Next
   Call GetResMsg(0, GetMsg(No_Data_Found, "ประเภทการซ่อม"), , vbInformation, MSG_TITLE_INFORMATION)
Else
   Call GetResMsg(0, GetMsg(No_Data_Found, "ประเภทการซ่อม"), "UBOUND(mArRepairType) =" & UBound(mArRepairType), vbInformation, MSG_TITLE_INFORMATION)
End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Check_Repair_Code")
   Err.Raise gErrhandler.LastErrNo, "Check_Repair_Code", gErrhandler.LastErrMsg
End Function

Private Function LoadData_Repair_Code() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim pData() As String
Dim i As Long
Dim mServiceName As String, sCaption As String
LoadData_Repair_Code = False
mServiceName = "E4_LstRepairType"
sCaption = "ไม่สมารถแสดงข้อมูลการซ่อมได้"
pSASD = gSaSc.SASDAlloc
If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", "1") Then GoTo BEFORE_EXIT
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
If rcode <= 0 Then
   Call GetResMsg(0, sCaption, mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DATA_NOT_FOUND Then
      '..............
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(0, sCaption, sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, "RECORD_COUNT")
Rowcount = val(sData)

ReDim pData(3) As String

ReDim mArRepairType(0) As Repair_Type

For i = 0 To Rowcount - 1

   pData(3) = gSaSc.SASDGetValue(rcode, "STATUS" & "[" & i & "]")
   If Trim$(pData(3)) = FLAG_Y Then
      If i <> 0 Then     'ไม่ใช่ Record แรก
         ReDim Preserve mArRepairType(UBound(mArRepairType) + 1) As Repair_Type
      End If
      pData(0) = gSaSc.SASDGetValue(rcode, "REPAIR_TYPE_ID" & "[" & i & "]")
      pData(1) = gSaSc.SASDGetValue(rcode, "REPAIR_TYPE_CODE" & "[" & i & "]")
      pData(2) = gSaSc.SASDGetValue(rcode, "REPAIR_TYPE_NAME" & "[" & i & "]")
      mArRepairType(UBound(mArRepairType)).REPAIR_TYPE_ID = pData(0)
      mArRepairType(UBound(mArRepairType)).REPAIR_TYPE_CODE = pData(1)
      mArRepairType(UBound(mArRepairType)).REPAIR_TYPE_NAME = pData(2)
   End If
Next

LoadData_Repair_Code = True



BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData_Repair_Code")
   Err.Raise gErrhandler.LastErrNo, "LoadData_Repair_Code", gErrhandler.LastErrMsg
End Function

Private Sub grdSummary_BeforeColEdit(ByVal ColIndex As Integer, ByVal Cancel As GridEX20.JSRetBoolean)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If


      grdSummary.value(ColIndex) = Replace(grdSummary.value(ColIndex), ",", "")
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdSummary_BeforeColEdit")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdSystem_BeforeColUpdate(ByVal Row As Long, ByVal ColIndex As Integer, ByVal OldValue As String, ByVal Cancel As GridEX20.JSRetBoolean)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim sRepairCode As String, sRepairID As String, sRepairName As String
   Dim colCurrent  As JSColumn
    
   If ColIndex = CONST_REPAIR_GRD_SYS + 1 Then
   
      If Trim$(grdSystem.value(ColIndex)) <> "" Then
         sRepairCode = Trim$(grdSystem.value(ColIndex))
         If Not Check_Repair_Code(sRepairCode, sRepairID, sRepairName) Then
            Cancel = True
            mLock.UnlockUI
            Set colCurrent = grdSystem.Columns.ItemByPosition(ColIndex)
               grdSystem.SelStart = 0
               grdSystem.SelLength = Len(OldValue)
         Else
            grdSystem.value(CONST_HIDE_REPAIR_ID_SYS + 1) = sRepairID
            mCArraySystem.data(grdSystem.RowIndex(grdSystem.Row), CONST_HIDE_REPAIR_ID_SYS) = sRepairID
         End If
      Else
            grdSystem.value(CONST_HIDE_REPAIR_ID_SYS + 1) = ""
            mCArraySystem.data(grdSystem.RowIndex(grdSystem.Row), CONST_HIDE_REPAIR_ID_SYS) = ""
      End If
      
   ElseIf ColIndex = CONST_INDEX_GRD_SYS + 1 Then
   
      If Trim$(grdSystem.value(ColIndex)) <> "" Then
         If Not CheckNumberFloating(grdSystem.value(ColIndex), "9") Then
            Call GetResMsg(0, GetMsg(Invalid_Data, "ดัชนี", " [ตัวเลขจำนวนเต็ม 1 หลัก]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            Cancel = True
            mLock.UnlockUI
            Set colCurrent = grdSystem.Columns.ItemByPosition(ColIndex)
               grdSystem.SelStart = 0
               grdSystem.SelLength = Len(OldValue)
            txtIndex(0).Text = ""
            GoTo BEFORE_EXIT
         End If
      End If
      
      txtIndex(0).Text = ""
      
   End If



BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdSystem_BeforeColUpdate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdSummary_BeforeColUpdate(ByVal Row As Long, ByVal ColIndex As Integer, ByVal OldValue As String, ByVal Cancel As GridEX20.JSRetBoolean)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim sRepairCode As String, sRepairID As String, sRepairName As String
   Dim colCurrent  As JSColumn
    
   If ColIndex = CONST_REPAIR_CODE_GRD_SUM + 1 Then
   
      If Trim$(grdSummary.value(ColIndex)) <> "" Then
         sRepairCode = Trim$(grdSummary.value(ColIndex))
         If Not Check_Repair_Code(sRepairCode, sRepairID, sRepairName) Then
            Cancel = True
            mLock.UnlockUI
            Set colCurrent = grdSummary.Columns.ItemByPosition(ColIndex)
               grdSummary.SelStart = 0
               grdSummary.SelLength = Len(OldValue)
         Else
            grdSummary.value(CONST_HIDE_REPAIR_ID_SUM + 1) = sRepairID
            mCArraySum.data(grdSummary.RowIndex(grdSummary.Row), CONST_HIDE_REPAIR_ID_SUM) = sRepairID
         End If
      Else
         grdSummary.value(CONST_HIDE_REPAIR_ID_SUM + 1) = ""
         mCArraySum.data(grdSummary.RowIndex(grdSummary.Row), CONST_HIDE_REPAIR_ID_SUM) = ""
      End If
      
   ElseIf ColIndex = CONST_SUM_REPAIR_GRD_SUM + 1 Then
      
      If Trim$(grdSummary.value(ColIndex)) <> "" Then
         If Not CheckNumberFloating(grdSummary.value(ColIndex), gConstFormat_16Digit) Then
            Call GetResMsg(0, GetMsg(Invalid_Data, "ประเมินค่าซ่อม", " [ตัวเลขทศนิยม 14,2]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            Cancel = True
            mLock.UnlockUI
            Set colCurrent = grdSummary.Columns.ItemByPosition(ColIndex)
               grdSummary.SelStart = 0
               grdSummary.SelLength = Len(OldValue)
            GoTo BEFORE_EXIT
         End If
      End If
       mCArraySum.data(grdSummary.RowIndex(grdSummary.Row), CONST_SUM_REPAIR_GRD_SUM) = Format_Number(grdSummary.value(ColIndex), 2, False)
       Call ShowSummary
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdSummary_BeforeColUpdate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ShowSummary()
On Error GoTo ErrHandle
Dim i As Long
Dim dblSum As Double

For i = 1 To mCArraySum.ItemCount
   dblSum = dblSum + val(Format_Number(mCArraySum.data(i, CONST_SUM_REPAIR_GRD_SUM), 2, False))
Next

txtIndex(1).Text = Format_Number(dblSum, 2, True)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowSummary")
   Err.Raise gErrhandler.LastErrNo, "ShowSummary", gErrhandler.LastErrMsg
End Sub

Private Sub grdSummary_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle


   If mScreenMode.Mode = Initial Then
   
         If KeyCode <> vbKeyReturn And KeyCode <> vbKeyLeft And KeyCode <> vbKeyRight And _
            KeyCode <> vbKeyUp And KeyCode <> vbKeyDown Then
               KeyCode = 0
         End If
         
   End If


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdSummary_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdSummary_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle


If mScreenMode.Mode = Initial Then
   If KeyAscii <> vbKeyReturn Then
         KeyAscii = 0
   End If
End If


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdSummary_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdSystem_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle


   If mScreenMode.Mode = Initial Then
   
         If KeyCode <> vbKeyReturn And KeyCode <> vbKeyLeft And KeyCode <> vbKeyRight And _
            KeyCode <> vbKeyUp And KeyCode <> vbKeyDown Then
               KeyCode = 0
         End If
   Else
   
      If Trim$(mCArraySystem.data(grdSystem.RowIndex(grdSystem.Row), CONST_HIDE_SYSTEM_LEVEL_GRD_SYS)) <> 2 Then
         If KeyCode <> vbKeyReturn And KeyCode <> vbKeyLeft And KeyCode <> vbKeyRight And _
            KeyCode <> vbKeyUp And KeyCode <> vbKeyDown And KeyCode <> vbKeyDelete And KeyCode <> vbKeyBack Then
               KeyCode = 0
         End If
      Else
         If KeyCode <> vbKeyReturn And KeyCode <> vbKeyLeft And KeyCode <> vbKeyRight And _
            KeyCode <> vbKeyUp And KeyCode <> vbKeyDown And KeyCode <> vbKeyDelete And KeyCode <> vbKeyBack Then
               KeyCode = 0
         End If
      End If
      
   End If


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdSystem_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdSystem_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle


If mScreenMode.Mode = Initial Then
   If KeyAscii <> vbKeyReturn Then
         KeyAscii = 0
   End If
Else
   If Trim$(mCArraySystem.data(grdSystem.RowIndex(grdSystem.Row), CONST_HIDE_SYSTEM_LEVEL_GRD_SYS)) <> 2 Then
      If KeyAscii <> vbKeyReturn Then
            KeyAscii = 0
      End If
   Else
      If grdSystem.COL = CONST_INDEX_GRD_SYS + 1 Then
         If (KeyAscii < Asc("0") Or KeyAscii > Asc("5")) And KeyAscii <> vbKeyBack Then
            KeyAscii = 0
         End If
      End If
   End If
End If


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdSystem_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub grdSystem_RowFormat(RowBuffer As GridEX20.JSRowData)
On Error GoTo ErrHandle


If val(Trim$(mCArraySystem.data(RowBuffer.RowIndex, CONST_HIDE_SYSTEM_LEVEL_GRD_SYS))) = 1 Then
   RowBuffer.RowStyle = "system"
End If


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdSystem_RowFormat")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskAddress_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
If KeyCode = vbKeyReturn Then
   If MskAddress.Text <> gConstOrgAddressFormat Then
      If Not GetOrg_ID(MskAddress, "ที่อยู่") Then GoTo BEFORE_EXIT
   End If
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskAddress_KeyDown")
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

Private Sub mskDate_LostFocus(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Index <> 0 Then
      GoTo BEFORE_EXIT
   End If
   
   Call CalCusIndFromJn2Date(Index)
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskRepairAt_Change()
On Error GoTo ErrHandle

   MskRepairAt.tag = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskRepairAt_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskRepairAt_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
If KeyCode = vbKeyReturn Then
   If MskRepairAt.Text <> gConstOrgAddressFormat Then
      If Not GetOrg_ID(MskRepairAt, "ควรซ่อมที่") Then GoTo BEFORE_EXIT
   End If
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskRepairAt_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub OptSale_Click(Index As Integer)
   txtComment_3.Text = ""
   If Index = 1 Then
      Label2.ForeColor = &HC00000
   Else
      Label2.ForeColor = &H0&
   End If
End Sub

Private Sub stbDetail_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Index = 0 Then
      fra1.Visible = True
      fra2.Visible = False
      fra3.Visible = False
   ElseIf Index = 1 Then
      fra1.Visible = False
      fra2.Visible = True
      fra3.Visible = False
   Else
      fra1.Visible = False
      fra2.Visible = False
      fra3.Visible = True
   End If
   
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "stbDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Function bSetUI(enScrMode As Enum_ScrMode) As Boolean
On Error GoTo ErrHandle
Dim UI As control
Dim sBlank As String
sBlank = ""
   Select Case enScrMode
      Case Enum_ScrMode.Initial
         cmdAdd.enabled = cBoolTag(cmdAdd.tag)   'True
         cmdSearch.enabled = cBoolTag(cmdSearch.tag)    'True
         cmdExit.enabled = True
         cmdAdd.Visible = True
         cmdSearch.Visible = True
         cmdExit.Visible = True
         cmdEdit.Visible = False
         cmdDelete.Visible = False
         cmdPrint.Visible = False
         cmdSave.Visible = False
         cmdCancel.Visible = False
         lblUnitMeter.Caption = ""
         mCheckLockMeter = False
         For Each UI In Controls
            If TypeOf UI Is SmartTextBox Then
               If UI.Name <> txtDocNo.Name Then
                  UI.Locked = True
                  UI.TabStop = False
                  UI.Text = ""
                  UI.tag = ""
               End If
            ElseIf TypeOf UI Is Shape Then
               UI.tag = ""
            ElseIf TypeOf UI Is Image Then
               UI.tag = ""
               UI.Picture = VB.LoadPicture()
            ElseIf TypeOf UI Is OptionButton Then
               UI.enabled = False
            ElseIf TypeOf UI Is ComboSelect Then
               UI.enabled = False
               UI.Text = sBlank
            ElseIf TypeOf UI Is CheckBox Then
               UI.enabled = False
            ElseIf TypeOf UI Is ComboBox Then
               If UI.ListCount = 3 Then
                  UI.listindex = 2
               End If
               UI.enabled = False
            ElseIf TypeOf UI Is MaskEdBox Then
               UI.enabled = False
               If UI.Name = MskMachine.Name Then
                  If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
                     UI.Text = gConstMachineFormat9
                  Else ' นอกเงินทุน
                     UI.Text = gConstMachineFormat8
                  End If
                  UI.tag = ""
               ElseIf UI.Name = MskAddress.Name Or UI.Name = MskRepairAt.Name Then
                  UI.tag = ""
                  UI.Text = gConstOrgAddressFormat
               Else  ' Date
                  UI.Text = gConstMskDate
               End If
            ElseIf TypeOf UI Is CommandButton Then
               If UI.Name = cmdExit.Name Then
                  UI.enabled = True
               ElseIf UI.Name = cmdAdd.Name Or UI.Name = cmdSearch.Name Then
                  UI.enabled = cBoolTag(UI.tag)    'True
               ElseIf UI.Name = "cmdFind" Then
                  If UI.Index = 0 Then
                     UI.enabled = cBoolTag(UI.tag) ' True
                  Else
                     UI.enabled = False
                  End If
               Else
                  UI.enabled = False
               End If
            End If
         Next
         cmdImage.enabled = False
         cmdShowImage.enabled = cBoolTag(cmdSearch.tag) ' True
      
      Case Enum_ScrMode.Add
      
         cmdAdd.enabled = False
         cmdSearch.enabled = False
         cmdExit.enabled = False
         cmdAdd.Visible = True
         cmdSearch.Visible = False
         cmdExit.Visible = False
         cmdEdit.Visible = False
         cmdDelete.Visible = False
         cmdPrint.Visible = False
         cmdSave.Visible = True
         cmdCancel.Visible = True
         mCheckLockMeter = False

         lblUnitMeter.Caption = ""
         
         For Each UI In Controls
            If TypeOf UI Is SmartTextBox Then
               If UI.Name = txtDocNo.Name Or UI.Name = txtMile.Name Or _
                  UI.Name = cboDriver.Name Or UI.Name = txtCapValNotUse_1.Name Or _
                  UI.Name = txtCapMachine_2.Name Or UI.Name = txtCapMachineUnder_2.Name Or UI.Name = txtCapNum_2.Name Or _
                  UI.Name = txtCapInputOther_2.Name Or UI.Name = txtCapOther_2.Name Or UI.Name = txtCapVal_2.Name Or UI.Name = txtComment_3.Name Then
                  
                  UI.Locked = False
                  UI.TabStop = True
                  UI.Text = ""
                  UI.tag = ""
               Else
                  UI.Locked = True
                  UI.TabStop = False
                  UI.Text = ""
                  UI.tag = ""
               End If
            ElseIf TypeOf UI Is Shape Then
               UI.tag = ""
            ElseIf TypeOf UI Is Image Then
               UI.tag = ""
               UI.Picture = VB.LoadPicture()
            ElseIf TypeOf UI Is OptionButton Then
               UI.enabled = True
            ElseIf TypeOf UI Is ComboSelect Then
               UI.enabled = True
               UI.Text = sBlank
            ElseIf TypeOf UI Is CheckBox Then
               UI.enabled = True
               UI.value = False
            ElseIf TypeOf UI Is ComboBox Then
               UI.enabled = True
               If UI.ListCount = 3 Then
                  UI.listindex = 2
               End If
            ElseIf TypeOf UI Is MaskEdBox Then
               
               If UI.Name = MskMachine.Name Then
                  UI.enabled = False
                  If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
                     UI.Text = gConstMachineFormat9
                  Else ' นอกเงินทุน
                     UI.Text = gConstMachineFormat8
                  End If
                  UI.tag = ""
               ElseIf UI.Name = MskAddress.Name Or UI.Name = MskRepairAt.Name Then
                  UI.tag = ""
                  UI.Text = gConstOrgAddressFormat
                  UI.enabled = True
               Else  ' Date
                  UI.enabled = True
                  UI.Text = gConstMskDate
               End If
            ElseIf TypeOf UI Is CommandButton Then
               If UI.Name = cmdSave.Name Or UI.Name = cmdCancel.Name Or UI.Name = "cmdDate" Or _
                  UI.Name = cmdState.Name Then
                  UI.enabled = True
               ElseIf UI.Name = "cmdFind" Then
                  If UI.Index = 1 Or UI.Index = 2 Or UI.Index = 3 Then
                     UI.enabled = True
                  Else
                     UI.enabled = False
                  End If
               Else
                  UI.enabled = False
               End If
            End If
         Next
         cmdImage.enabled = cBoolTag(cmdSearch.tag) 'True
         cmdShowImage.enabled = cBoolTag(cmdSearch.tag) ' True
      Case Enum_ScrMode.edit
      
         cmdEdit.enabled = False
         cmdAdd.enabled = False
         cmdSearch.enabled = False
         cmdExit.enabled = False
         cmdEdit.Visible = True
         cmdAdd.Visible = False
         cmdSearch.Visible = False
         cmdExit.Visible = False
         cmdDelete.Visible = False
         cmdPrint.Visible = False
         cmdSave.Visible = True
         cmdCancel.Visible = True

         For Each UI In Controls
            If TypeOf UI Is SmartTextBox Then
               If UI.Name = txtDocNo.Name Or UI.Name = txtMile.Name Or _
                  UI.Name = cboDriver.Name Or UI.Name = txtCapValNotUse_1.Name Or _
                  UI.Name = txtCapMachine_2.Name Or UI.Name = txtCapMachineUnder_2.Name Or UI.Name = txtCapNum_2.Name Or _
                  UI.Name = txtCapInputOther_2.Name Or UI.Name = txtCapOther_2.Name Or UI.Name = txtCapVal_2.Name Or UI.Name = txtComment_3.Name Then
                  
                  UI.Locked = False
                  UI.TabStop = True
               Else
                  UI.Locked = True
                  UI.TabStop = False
               End If
            ElseIf TypeOf UI Is Shape Then
              ' UI.Tag = ""
            ElseIf TypeOf UI Is Image Then
              ' UI.Tag = ""
            ElseIf TypeOf UI Is OptionButton Then
               UI.enabled = True
            ElseIf TypeOf UI Is ComboSelect Then
               UI.enabled = True
            ElseIf TypeOf UI Is CheckBox Then
               UI.enabled = True
            ElseIf TypeOf UI Is ComboBox Then
               UI.enabled = True
            ElseIf TypeOf UI Is MaskEdBox Then
               
               If UI.Name = MskMachine.Name Then
                  UI.enabled = False
                  If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
                     'UI.Text = gConstMachineFormat9
                  Else ' นอกเงินทุน
                     'UI.Text = gConstMachineFormat8
                  End If
                  
               Else  ' Date
                  UI.enabled = True
               End If
            ElseIf TypeOf UI Is CommandButton Then
               If UI.Name = cmdSave.Name Or UI.Name = cmdCancel.Name Or UI.Name = "cmdDate" Or _
                  UI.Name = cmdState.Name Then
                  UI.enabled = True
               ElseIf UI.Name = "cmdFind" Then
                  If UI.Index = 2 Or UI.Index = 3 Then
                     UI.enabled = True
                  ElseIf UI.Index = 1 Then
                     UI.enabled = False
                  ElseIf UI.Index = 0 Then
                     UI.enabled = False
                  Else
                     UI.enabled = True
                  End If
               Else
                  UI.enabled = False
               End If
            End If
            cmdImage.enabled = cBoolTag(cmdSearch.tag) 'True
            cmdShowImage.enabled = cBoolTag(cmdSearch.tag) ' True
         Next
         
   End Select
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "bSetUI")
   Err.Raise gErrhandler.LastErrNo, "bSetUI", gErrhandler.LastErrMsg
End Function

Private Sub MskAddress_GotFocus()
On Error GoTo ErrHandle


Call SetHighLightMaskEdBox(MskAddress)


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskAddress_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtCapInputOther_2_GotFocus()
On Error GoTo ErrHandle


Call SetReplaceFormatNumberTextBox(txtCapInputOther_2, 2, False)
Call SetHighLightTextBox(txtCapInputOther_2)


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCapInputOther_2_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtCapInputOther_2_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle


Call Calculate_Index_2


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCapInputOther_2_KeyUp")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtCapInputOther_2_LostFocus()
On Error GoTo ErrHandle


Call SetReplaceFormatNumberTextBox(txtCapInputOther_2, 2, True)


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCapInputOther_2_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtCapMachine_2_GotFocus()
On Error GoTo ErrHandle


Call SetReplaceFormatNumberTextBox(txtCapMachine_2, 2, False)
Call SetHighLightTextBox(txtCapMachine_2)


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCapMachine_2_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtCapMachine_2_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle


Call Calculate_Index_2


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCapMachine_2_KeyUp")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtCapMachine_2_LostFocus()
On Error GoTo ErrHandle

Call SetReplaceFormatNumberTextBox(txtCapMachine_2, 2, True)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCapMachine_2_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtCapMachineUnder_2_GotFocus()
On Error GoTo ErrHandle

Call SetReplaceFormatNumberTextBox(txtCapMachineUnder_2, 2, False)
Call SetHighLightTextBox(txtCapMachineUnder_2)


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCapMachineUnder_2_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtCapMachineUnder_2_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle


Call Calculate_Index_2


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCapMachineUnder_2_KeyUp")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtCapMachineUnder_2_LostFocus()
On Error GoTo ErrHandle


Call SetReplaceFormatNumberTextBox(txtCapMachineUnder_2, 2, True)


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCapMachineUnder_2_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtCapNum_2_GotFocus()
On Error GoTo ErrHandle


Call SetReplaceFormatNumberTextBox(txtCapNum_2, 2, False)
Call SetHighLightTextBox(txtCapNum_2)


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCapNum_2_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtCapNum_2_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle


Call Calculate_Index_2


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCapNum_2_KeyUp")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtCapNum_2_LostFocus()
On Error GoTo ErrHandle


Call SetReplaceFormatNumberTextBox(txtCapNum_2, 2, True)


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCapNum_2_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtCapOther_2_GotFocus()
On Error GoTo ErrHandle


Call SetHighLightTextBox(txtCapOther_2)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCapOther_2_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtCapVal_2_GotFocus()
On Error GoTo ErrHandle


Call SetReplaceFormatNumberTextBox(txtCapVal_2, 2, False)
Call SetHighLightTextBox(txtCapVal_2)


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCapVal_2_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtCapVal_2_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle


Call Calculate_Index_2


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCapVal_2_KeyUp")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtCapVal_2_LostFocus()
On Error GoTo ErrHandle


Call SetReplaceFormatNumberTextBox(txtCapVal_2, 2, True)


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCapVal_2_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtCapValNotUse_1_GotFocus()
On Error GoTo ErrHandle


Call SetReplaceFormatNumberTextBox(txtCapValNotUse_1, 2, False)
Call SetHighLightTextBox(txtCapValNotUse_1)


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCapValNotUse_1_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtCapValNotUse_1_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle


Call Calculate_Index_1


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCapValNotUse_1_KeyUp")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtCapValNotUse_1_LostFocus()
On Error GoTo ErrHandle


Call SetReplaceFormatNumberTextBox(txtCapValNotUse_1, 2, True)


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCapValNotUse_1_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtComment_3_GotFocus()
On Error GoTo ErrHandle


Call SetHighLightTextBox(txtComment_3)


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtComment_3_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocNo_Change()
On Error GoTo ErrHandle


If mScreenMode.Mode = Initial Then
   mScreenMode.Mode = Initial
   Call bSetUI(Initial)
   If mCArraySystem.ItemCount > 0 Then
      Call mCArraySystem.Clear
      Call mCGridExSystem.Rebind
   End If
   If mCArraySum.ItemCount > 0 Then
      Call mCArraySum.Clear
      Call mCGridExSum.Rebind
   End If
End If


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_Change")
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

Private Sub txtDocNo_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Dim sCode As String
Dim ErrCode As Long

If KeyCode = vbKeyReturn Then
   If mScreenMode.Mode = Initial Then
      If Trim$(txtDocNo.Text) = "" Then
         'SendKeys "{TAB}"
      Else
         If Not (cmdSearch.enabled Or cBoolTag(cmdSearch.tag)) Then
            Call ShowMsgbox_NoPermission(TITLE_NAME)
            GoTo BEFORE_EXIT
         End If
         Call bSetUI(mScreenMode.Mode)
         sCode = Trim$(txtDocNo.Text)
         Me.MousePointer = 11
         If Not LoadData(ErrCode, "E", sCode) Then GoTo BEFORE_EXIT
            Call Enable_Master(ErrCode)
      End If
   Else
      'SendKeys "{TAB}"
   End If
End If

BEFORE_EXIT:
   Me.MousePointer = 0
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Me.MousePointer = 0
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'Private Sub cboDriver_GotFocus()
'On Error GoTo ErrHandle
'
'
'Call SetHighLightTextBox(cboDriver)
'
'
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "cboDriver_GotFocus")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub

Private Sub txtMile_GotFocus()
On Error GoTo ErrHandle


Call SetHighLightTextBox(txtMile)


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMile_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskRepairAt_GotFocus()
On Error GoTo ErrHandle


Call SetHighLightMaskEdBox(MskRepairAt)


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskRepairAt_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function Validate_DocNo1() As Boolean
On Error GoTo ErrHandle

Validate_DocNo1 = False

If Trim$(txtDocNo1.Text) = "" Then
   If gCurrBudgetEquipType = gConst_IN_BUDGET Then
      Call GetResMsg(0, GetMsg(Reguire_OptionButton, "อ้างถึงเลขที่บัญชีเครื่องจักรกลที่ควรจำหน่าย"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   Else
      Call GetResMsg(0, GetMsg(Reguire_OptionButton, "อ้างถึงเลขที่บันทึก จน.1"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   End If
   mLock.UnlockUI
   If cmdFind(1).enabled Then cmdFind(1).SetFocus
   GoTo BEFORE_EXIT
End If

If Not Validate_MskMachine(MskMachine, True, "หมายเลขเครื่องจักรกล") Then
   GoTo BEFORE_EXIT
End If

Validate_DocNo1 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_DocNo1")
   Err.Raise gErrhandler.LastErrNo, "Validate_DocNo1", gErrhandler.LastErrMsg
End Function

Private Sub Calculate_Index()
On Error GoTo ErrHandle
Dim mCArrayWeight As CgrdArray
Dim mCArrayIndicator As CgrdArray
Dim mCArrayCalSum As CgrdArray
Dim ErrCode As Long
Dim sCode As String

Set mCArrayWeight = New CgrdArray
Call mCArrayWeight.init(CONST_COUNT_WEIGHT)

Set mCArrayIndicator = New CgrdArray
Call mCArrayIndicator.init(CONST_COUNT_INDICATOR)

Set mCArrayCalSum = New CgrdArray
Call mCArrayCalSum.init(CONST_COUNT_SUM_GRD_SUM)

If Not Validate_DocNo1 Then GoTo BEFORE_EXIT
sCode = Left$(MskMachine.Text, 2)
If Not LoadWeight(ErrCode, mCArrayWeight, sCode) Then GoTo BEFORE_EXIT ' Load  'weight
If Not LoadEquip_Indicator(ErrCode, mCArrayIndicator) Then GoTo BEFORE_EXIT  ' Load  ดัชนี

If Not Check_Weigth(mCArrayWeight) Then GoTo BEFORE_EXIT  ' check  Weight
Call Cal_SystemDetail(mCArrayIndicator, mCArrayCalSum)  ' คำนวณระบบ ย่อย
Call ShowSystemToGridSummary(mCArrayCalSum)
Call Cal_SystemMain(mCArrayIndicator, mCArrayWeight, mCArrayCalSum)  ' แสดง ดัชนีสภาพรวม

BEFORE_EXIT:
   If Not mCArrayWeight Is Nothing Then Set mCArrayWeight = Nothing
   If Not mCArrayIndicator Is Nothing Then Set mCArrayIndicator = Nothing
   If Not mCArrayCalSum Is Nothing Then Set mCArrayCalSum = Nothing
   Exit Sub
ErrHandle:
   If Not mCArrayWeight Is Nothing Then Set mCArrayWeight = Nothing
   If Not mCArrayIndicator Is Nothing Then Set mCArrayIndicator = Nothing
   If Not mCArrayCalSum Is Nothing Then Set mCArrayCalSum = Nothing
   
   Call gErrhandler.LogError(MODULE_NAME, "Calculate_Index")
   Err.Raise gErrhandler.LastErrNo, "Calculate_Index", gErrhandler.LastErrMsg
End Sub

Private Sub ShowSystemToGridSummary(ByVal mCArrayCalSum As CgrdArray)
On Error GoTo ErrHandle
Dim i As Long
Dim lngResult As Long
Dim pDataSum() As String
ReDim pDataSum(CONST_COUNT_SUM_GRD_SUM - 1) As String

'############### เฉพาะ ที่ กรอรก เพื่อคำนวณดัชนี ######################
For i = 1 To mCArrayCalSum.ItemCount
   lngResult = mCArraySum.FindItem(CONST_SYSTEM_CODE_GRD_SUM, Trim$(mCArrayCalSum.data(i, CONST_SYSTEM_CODE_GRD_SUM)))
   If lngResult <> 0 Then  ' มีอยู่แล้ว
      mCArraySum.data(lngResult, CONST_INDEX_GRD_SUM) = mCArrayCalSum.data(i, CONST_INDEX_GRD_SUM)
   Else  ' ยังไม่มี
      pDataSum(CONST_SYSTEM_CODE_GRD_SUM) = mCArrayCalSum.data(i, CONST_SYSTEM_CODE_GRD_SUM)
      pDataSum(CONST_DETAIL_GRD_SUM) = mCArrayCalSum.data(i, CONST_DETAIL_GRD_SUM)
      pDataSum(CONST_INDEX_GRD_SUM) = mCArrayCalSum.data(i, CONST_INDEX_GRD_SUM)
      pDataSum(CONST_REPAIR_CODE_GRD_SUM) = ""
      pDataSum(CONST_SUM_REPAIR_GRD_SUM) = ""
      pDataSum(CONST_HIDE_REPAIR_ID_SUM) = ""
      pDataSum(CONST_HIDE_SYSTEM_ID_GRD_SUM) = mCArrayCalSum.data(i, CONST_HIDE_SYSTEM_ID_GRD_SUM)
      mCArraySum.Add pDataSum  ' เก็บลง Array เพื่อจะนำไป show grid 2
   End If
Next


For i = 1 To mCArraySum.ItemCount
   lngResult = mCArrayCalSum.FindItem(CONST_SYSTEM_CODE_GRD_SUM, Trim$(mCArraySum.data(i, CONST_SYSTEM_CODE_GRD_SUM)))
   If lngResult = 0 Then
      mCArraySum.data(i, CONST_INDEX_GRD_SUM) = ""
   End If
Next

mCGridExSum.Rebind
Call CheckScroll_GrdSum

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowSystemToGridSummary")
   Err.Raise gErrhandler.LastErrNo, "ShowSystemToGridSummary", gErrhandler.LastErrMsg
End Sub


Private Sub Cal_SystemMain(ByVal mCArrayIndicator As CgrdArray, ByVal mCArrayWeight As CgrdArray, ByVal mCArrayCalSum As CgrdArray)
On Error GoTo ErrHandle
Dim i, k As Long
Dim dblIndicatorAvg As Double
Dim dblIndicatorByMainSys As Double
Dim dblIndicatorSumMainSys As Double
Dim dblEquipIndicator As Double
Dim dblSummary As Double
Dim lngResult As Long
Dim blnFlagNotCal As Boolean '  ไว้ check ว่า  แต่ละระบบ มีการคำนวณมาหรือเปล่า ถ้า ไม่มีการคำนวณเลย = TRUE
Dim dblSumWeight As Double

blnFlagNotCal = True

For i = 1 To mCArrayCalSum.ItemCount
   If Trim$(mCArrayCalSum.data(i, CONST_INDEX_GRD_SUM)) <> "" Then
      lngResult = mCArrayWeight.FindItem(CONST_SYSTEM_ID_WEI, Trim$(mCArrayCalSum.data(i, CONST_HIDE_SYSTEM_ID_GRD_SUM)))
      dblSumWeight = dblSumWeight + val(mCArrayWeight.data(lngResult, CONST_WEIGHT_WEI))
   End If
Next

For i = 1 To mCArrayCalSum.ItemCount
'######################  หา ค่าเฉลี่ยจาก ดัชนีสภาพ ######################
   lngResult = mCArrayIndicator.FindItem(CONST_EQ_IND_ID_INDICATOR, Trim$(mCArrayCalSum.data(i, CONST_INDEX_GRD_SUM)))
   If lngResult <> 0 Then
      dblIndicatorAvg = val(mCArrayIndicator.data(lngResult, CONST_EFFICIENCY_AVG_INDICATOR))
      '######################  หา ค่าเฉลี่ยจาก weight ######################
         lngResult = mCArrayWeight.FindItem(CONST_SYSTEM_ID_WEI, Trim$(mCArrayCalSum.data(i, CONST_HIDE_SYSTEM_ID_GRD_SUM)))
         If lngResult <> 0 Then
            dblIndicatorByMainSys = 0
            If dblSumWeight <> 0 Then
               If val(mCArrayWeight.data(lngResult, CONST_WEIGHT_WEI)) <> 0 Then
                    dblIndicatorByMainSys = val(mCArrayWeight.data(lngResult, CONST_WEIGHT_WEI)) * dblIndicatorAvg / dblSumWeight
               End If
            End If
            dblIndicatorSumMainSys = dblIndicatorSumMainSys + Format_Number(dblIndicatorByMainSys, 2, False)
         End If
      blnFlagNotCal = False
      
   End If
Next

If Not blnFlagNotCal Then

   dblIndicatorSumMainSys = Format_Number(CStr(dblIndicatorSumMainSys), 2, False)
   For k = 1 To mCArrayIndicator.ItemCount
     If dblIndicatorSumMainSys >= val(mCArrayIndicator.data(k, CONST_EFFICIENCY_FROM_INDICATOR)) Then
            txtIndex(0).Text = mCArrayIndicator.data(k, CONST_EQ_IND_ID_INDICATOR)
            Exit For
     End If
   Next
   
Else

   txtIndex(0).Text = ""
   
End If

For i = 1 To mCArraySum.ItemCount
   dblSummary = dblSummary + val(Replace(mCArraySum.data(i, CONST_SUM_REPAIR_GRD_SUM), ",", ""))
Next
   txtIndex(1).Text = Format_Number(dblSummary, 2, True)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Cal_SystemMain")
   Err.Raise gErrhandler.LastErrNo, "Cal_SystemMain", gErrhandler.LastErrMsg
End Sub

Private Sub Cal_SystemDetail(ByVal mCArrayIndicator As CgrdArray, mCArraySum As CgrdArray)
On Error GoTo ErrHandle
Dim dblEffAvg As Double
Dim dblCountSubSystem As Double
Dim sRefSystemID As String, sSystemCode As String, sSystemName As String
Dim lngRowSystem As Long
Dim pDataSum() As String
Dim lngResult As Long
Dim i, k As Long

ReDim pDataSum(CONST_COUNT_SUM_GRD_SUM - 1) As String

For i = 1 To mCArraySystem.ItemCount
   If Trim$(mCArraySystem.data(i, CONST_HIDE_SYSTEM_LEVEL_GRD_SYS)) <> "1" Then  ' เฉพาะระบบย่อย
   
      If Trim$(mCArraySystem.data(i, CONST_INDEX_GRD_SYS)) <> "" Then  ' เอาเฉพาะที่ระบุ ดัชนี
         lngResult = mCArrayIndicator.FindItem(CONST_EQ_IND_ID_INDICATOR, Trim$(mCArraySystem.data(i, CONST_INDEX_GRD_SYS)))
         If lngResult <> 0 Then
            dblEffAvg = dblEffAvg + val(mCArrayIndicator.data(lngResult, CONST_EFFICIENCY_AVG_INDICATOR))
         End If
         dblCountSubSystem = dblCountSubSystem + 1
      End If
      
   Else ' เฉพาะระบบใหญ่
   
         If i <> 1 Then   'ไม่ใช่ row แรก
            If dblCountSubSystem <> 0 Then    ' ใส่ข้อมูลมาคำนวณดัชนี
               dblEffAvg = dblEffAvg / dblCountSubSystem
               dblEffAvg = Format_Number(CStr(dblEffAvg), 2, False)
               For k = 1 To mCArrayIndicator.ItemCount
                 If dblEffAvg >= val(mCArrayIndicator.data(k, CONST_EFFICIENCY_FROM_INDICATOR)) Then
                        pDataSum(CONST_SYSTEM_CODE_GRD_SUM) = sSystemCode
                        pDataSum(CONST_DETAIL_GRD_SUM) = sSystemName
                        pDataSum(CONST_INDEX_GRD_SUM) = mCArrayIndicator.data(k, CONST_EQ_IND_ID_INDICATOR)
                        pDataSum(CONST_REPAIR_CODE_GRD_SUM) = ""
                        pDataSum(CONST_SUM_REPAIR_GRD_SUM) = ""
                        pDataSum(CONST_HIDE_REPAIR_ID_SUM) = ""
                        pDataSum(CONST_HIDE_SYSTEM_ID_GRD_SUM) = sRefSystemID
                        mCArraySum.Add pDataSum  ' เก็บลง Array เพื่อจะนำไป show grid 2
                        mCArraySystem.data(lngRowSystem, CONST_HIDE_INDEX_GRD_SYS) = pDataSum(CONST_INDEX_GRD_SUM) 'เก็บให้  grid ตัวแรกด้วยเพื่อไว้
                        Exit For
                 End If
               Next
               
            Else ' ไม่มีข้อมูลมาคำนวณดัชนี
               
               pDataSum(CONST_SYSTEM_CODE_GRD_SUM) = sSystemCode
               pDataSum(CONST_DETAIL_GRD_SUM) = sSystemName
               pDataSum(CONST_INDEX_GRD_SUM) = ""
               pDataSum(CONST_REPAIR_CODE_GRD_SUM) = ""
               pDataSum(CONST_SUM_REPAIR_GRD_SUM) = ""
               pDataSum(CONST_HIDE_REPAIR_ID_SUM) = ""
               pDataSum(CONST_HIDE_SYSTEM_ID_GRD_SUM) = sRefSystemID
               mCArraySum.Add pDataSum  ' เก็บลง Array เพื่อจะนำไป show grid 2
               mCArraySystem.data(lngRowSystem, CONST_HIDE_INDEX_GRD_SYS) = pDataSum(CONST_INDEX_GRD_SUM) 'เก็บให้  grid ตัวแรกด้วยเพื่อไว้
               
            End If
            dblEffAvg = 0
            dblCountSubSystem = 0
         End If
         
         sRefSystemID = Trim$(mCArraySystem.data(i, CONST_HIDE_SYSTEM_ID_SYS))
         sSystemCode = Trim$(mCArraySystem.data(i, CONST_SYSTEM_GRD_SYS))
         sSystemName = Trim$(mCArraySystem.data(i, CONST_DETAIL_GRD_SYS))
         lngRowSystem = i
   End If
Next

'################# ADD ROW  สุดท้ายด้วย#####################
If dblCountSubSystem <> 0 Then   ' ใส่ข้อมูลมาคำนวณดัชนี
   dblEffAvg = dblEffAvg / dblCountSubSystem
   dblEffAvg = Format_Number(CStr(dblEffAvg), 2, False)
   For k = 1 To mCArrayIndicator.ItemCount
     If dblEffAvg >= val(mCArrayIndicator.data(k, CONST_EFFICIENCY_FROM_INDICATOR)) Then
            pDataSum(CONST_SYSTEM_CODE_GRD_SUM) = sSystemCode
            pDataSum(CONST_DETAIL_GRD_SUM) = sSystemName
            pDataSum(CONST_INDEX_GRD_SUM) = mCArrayIndicator.data(k, CONST_EQ_IND_ID_INDICATOR)
            pDataSum(CONST_REPAIR_CODE_GRD_SUM) = ""
            pDataSum(CONST_SUM_REPAIR_GRD_SUM) = ""
            pDataSum(CONST_HIDE_REPAIR_ID_SUM) = ""
            pDataSum(CONST_HIDE_SYSTEM_ID_GRD_SUM) = sRefSystemID
            mCArraySum.Add pDataSum  ' เก็บลง Array เพื่อจะนำไป show grid 2
            mCArraySystem.data(lngRowSystem, CONST_HIDE_INDEX_GRD_SYS) = pDataSum(CONST_INDEX_GRD_SUM) 'เก็บให้  grid ตัวแรกด้วยเพื่อไว้
            Exit For
     End If
   Next
Else ' ไม่มีข้อมูลมาคำนวณดัชนี
   
   pDataSum(CONST_SYSTEM_CODE_GRD_SUM) = sSystemCode
   pDataSum(CONST_DETAIL_GRD_SUM) = sSystemName
   pDataSum(CONST_INDEX_GRD_SUM) = ""
   pDataSum(CONST_REPAIR_CODE_GRD_SUM) = ""
   pDataSum(CONST_SUM_REPAIR_GRD_SUM) = ""
   pDataSum(CONST_HIDE_REPAIR_ID_SUM) = ""
   pDataSum(CONST_HIDE_SYSTEM_ID_GRD_SUM) = sRefSystemID
   mCArraySum.Add pDataSum  ' เก็บลง Array เพื่อจะนำไป show grid 2
   mCArraySystem.data(lngRowSystem, CONST_HIDE_INDEX_GRD_SYS) = pDataSum(CONST_INDEX_GRD_SUM) 'เก็บให้  grid ตัวแรกด้วยเพื่อไว้
   
End If


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Cal_SystemDetail")
   Err.Raise gErrhandler.LastErrNo, "Cal_SystemDetail", gErrhandler.LastErrMsg
End Sub

Private Function Check_Weigth(mCArrayWeight As CgrdArray) As Boolean
On Error GoTo ErrHandle
Dim i, k As Long
Dim lngResult As Long
Dim sSystemCode As String

Check_Weigth = False

For i = 1 To mCArraySystem.ItemCount
    If Trim$(mCArraySystem.data(i, CONST_HIDE_SYSTEM_LEVEL_GRD_SYS)) <> "1" Then  ' เฉพาะระบบย่อย
       lngResult = mCArrayWeight.FindItem(CONST_SYSTEM_ID_WEI, Trim$(mCArraySystem.data(i, CONST_HIDE_REF_SYSTEM_ID_GRD_SYS)))
       If lngResult <> 0 Then
          If val(mCArrayWeight.data(lngResult, CONST_WEIGHT_WEI)) = 0 And Trim$(mCArraySystem.data(i, CONST_INDEX_GRD_SYS)) <> "" Then   '  check wegiht  เท่ากับ 0 หรือเปล่า
             sSystemCode = mCArraySystem.data(i, CONST_SYSTEM_GRD_SYS)
             Call GetResMsg(0, "กรอกข้อมูลไม่ถูกต้องเนื่องจากบางระบบ " & sSystemCode & vbNewLine & "ที่ป้อน ไม่มีในข้อมูล Model Weight", , vbExclamation, MSG_TITLE_EXCLAMATION)
             If MsgBox("ต้องการคำนวณดัชนีสภาพหรือไม่?", vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
                GoTo STEP_NEXT
          End If
       End If
    End If
Next

STEP_NEXT:
Check_Weigth = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Check_Weigth")
   Err.Raise gErrhandler.LastErrNo, "Check_Weigth", gErrhandler.LastErrMsg
End Function


Private Function LoadWeight(ByRef ErrCode As Long, mArray As CgrdArray, ByVal sCode As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim pData() As String
Dim mServiceName As String
Dim i As Long
LoadWeight = False

pSASD = gSaSc.SASDAlloc
If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE", sCode) Then GoTo BEFORE_EXIT
mServiceName = "E8_LstModelWeightD"
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT

If rcode <= 0 Then
   Call GetResMsg(0, GetMsg(Calculate_Data_Fail, "ดัชนีสภาพ"), mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DATA_NOT_FOUND Then
   ErrCode = ERR_CODE_NO_DATA
   Call GetResMsg(0, GetMsg(Calculate_Data_Fail, "ดัชนีสภาพ", vbNewLine & "ไม่พบข้อมูล Weight"), , vbInformation, MSG_TITLE_INFORMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(0, GetMsg(Calculate_Data_Fail, "ดัชนีสภาพ"), sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, "ROW_COUNT")
Rowcount = val(sData)
ReDim pData(CONST_COUNT_WEIGHT - 1) As String

For i = 0 To Rowcount - 1
   
   pData(CONST_SYSTEM_ID_WEI) = SASDGetValue_Array(gSaSc, rcode, "EQ_SYSTEM_ID", i)
   pData(CONST_WEIGHT_WEI) = SASDGetValue_Array(gSaSc, rcode, "WEIGHT", i)
   mArray.Add pData
   
Next


LoadWeight = True


BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadWeight")
   Err.Raise gErrhandler.LastErrNo, "LoadWeight", gErrhandler.LastErrMsg
End Function

Private Function LoadEquip_Indicator(ByRef ErrCode As Long, mArray As CgrdArray) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim pData() As String
Dim mServiceName As String
Dim i As Long
LoadEquip_Indicator = False

pSASD = gSaSc.SASDAlloc
If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
mServiceName = "E8_LstEquipIndicator"
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT

If rcode <= 0 Then
   Call GetResMsg(0, GetMsg(Calculate_Data_Fail, "ดัชนีสภาพ"), mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DATA_NOT_FOUND Then
   ErrCode = ERR_CODE_NO_DATA
   Call GetResMsg(0, GetMsg(Calculate_Data_Fail, "ดัชนีสภาพ", vbNewLine & "ไม่พบข้อมูลดัชนีสภาพ"), , vbInformation, MSG_TITLE_INFORMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(0, GetMsg(Calculate_Data_Fail, "ดัชนีสภาพ"), mServiceName & " " & sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, "ROW_COUNT")
Rowcount = val(sData)
ReDim pData(CONST_COUNT_INDICATOR - 1) As String

For i = 0 To Rowcount - 1
   
   pData(CONST_EQ_IND_ID_INDICATOR) = SASDGetValue_Array(gSaSc, rcode, "EQ_IND_ID", i)
   pData(CONST_EFFICIENCY_FROM_INDICATOR) = SASDGetValue_Array(gSaSc, rcode, "EFFICIENCY_FROM", i)
   pData(CONST_EFFICIENCY_TO_INDICATOR) = SASDGetValue_Array(gSaSc, rcode, "EFFICIENCY_TO", i)
   pData(CONST_EFFICIENCY_AVG_INDICATOR) = SASDGetValue_Array(gSaSc, rcode, "EFFICIENCY_AVG", i)
   mArray.Add pData
   
Next


LoadEquip_Indicator = True


BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadEquip_Indicator")
   Err.Raise gErrhandler.LastErrNo, "LoadEquip_Indicator", gErrhandler.LastErrMsg
End Function

Private Function Delete_ToDB() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim sJN2_ID As String
Dim sMsgThai As String
Dim sDataThai As String

Dim mServiceName As String
Delete_ToDB = False

sJN2_ID = Trim$(txtDocNo.tag)

pSASD = gSaSc.SASDAlloc
If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "JN2_ID", sJN2_ID) Then GoTo BEFORE_EXIT
mServiceName = "E8_DelJN2"
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT

If rcode <= 0 Then
   Call GetResMsg(0, GetMsg(Delete_Data_Fail), mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If
sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DUPLICATE_DATA Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   sMsgThai = gSaSc.SASDGetValue(rcode, RET_MSG_TH)
   Call GetResMsg(0, GetMsg(Delete_Data_Fail, vbNewLine & sMsgThai), sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
ElseIf val(sData) = RET_INVALID_PRECONDITION Then
   sData = gSaSc.SASDGetValue(rcode, RET_MSG)
   sDataThai = gSaSc.SASDGetValue(rcode, RET_MSG_TH)
   Call GetResMsg(0, GetMsg(Delete_Data_Fail, vbNewLine & sDataThai), sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(0, GetMsg(Delete_Data_Fail), sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

Delete_ToDB = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Delete_ToDB")
   Err.Raise gErrhandler.LastErrNo, "Delete_ToDB", gErrhandler.LastErrMsg
End Function

Private Sub SplitOrg_Code(ByVal pData As String, ByRef sOrgCode As String, ByRef sOrgSubCode As String)
On Error GoTo ErrHandle
Dim i As Integer

sOrgCode = Mid$(pData, 1, 3)
sOrgSubCode = Mid$(pData, 5, 2)

sOrgCode = Replace(sOrgCode, "_", "0")
sOrgSubCode = Replace(sOrgSubCode, "_", "0")

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SplitOrg_Code")
   Err.Raise gErrhandler.LastErrNo, "SplitOrg_Code", gErrhandler.LastErrMsg
End Sub


Private Function GetOrg_ID(mskAd As MaskEdBox, ByVal pCaption As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pData(10) As String
Dim mServiceName As String
Dim sOrg_Code As String, sOrgSubCode As String
GetOrg_ID = False

Call SplitOrg_Code(mskAd.Text, sOrg_Code, sOrgSubCode)
pSASD = gSaSc.SASDAlloc
If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_INT_TYPE", "I") Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_CODE", sOrg_Code) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_SUBCODE", sOrgSubCode) Then GoTo BEFORE_EXIT
mServiceName = "E1_GetOrg"
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DATA_NOT_FOUND Then
   Call GetResMsg(0, GetMsg(No_Data_Found, pCaption), , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

pData(0) = SASDGetValue(gSaSc, rcode, "ORG_ID")
pData(1) = SASDGetValue(gSaSc, rcode, "ORG_NAME")
pData(2) = SASDGetValue(gSaSc, rcode, "ORG_CENTER")
pData(3) = SASDGetValue(gSaSc, rcode, "ORG_TASK")
pData(4) = SASDGetValue(gSaSc, rcode, "ORG_LEVEL")
pData(5) = SASDGetValue(gSaSc, rcode, "PRV_ID")
'แก้ไขเกี่ยวกับ ADDRESS แต่ไม่ต้องการให้ index เลื่อน
'pData(6) = SASDGetValue(gSaSc, rcode, "ADDR1")
'pData(7) = SASDGetValue(gSaSc, rcode, "ADDR2")
pData(6) = ""
pData(7) = ""
pData(8) = SASDGetValue(gSaSc, rcode, "ORG_PORTION")
pData(9) = SASDGetValue(gSaSc, rcode, "STATUS")
pData(10) = SASDGetValue(gSaSc, rcode, "ORG_ID_PARENT")

mskAd.Text = sOrg_Code & "-" & sOrgSubCode
mskAd.tag = Trim$(pData(0))
If mskAd.Name = MskRepairAt.Name Then
   If Trim$(pData(4)) <> "P" And Trim$(pData(4)) <> "R" Then
      Call GetResMsg(0, "หน่วยงานที่เลือกไม่สามารถซ่อมได้", , vbCritical, MSG_TITLE_CRITICAL)
   End If
End If

GetOrg_ID = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetOrg_ID")
   Err.Raise gErrhandler.LastErrNo, "GetOrg_ID", gErrhandler.LastErrMsg
End Function

Private Sub Change_EditType(ByVal enumEdit As enumTypeEditType)
On Error GoTo ErrHandle


   If enumEdit = EditNone Then
   
      grdSystem.Columns(CONST_INDEX_GRD_SYS + 1).EditType = jgexEditNone
      grdSystem.Columns(CONST_REPAIR_GRD_SYS + 1).EditType = jgexEditNone
      mCGridExSystem.Prompt_Clear
      
      grdSummary.Columns(CONST_REPAIR_CODE_GRD_SUM + 1).EditType = jgexEditNone
      grdSummary.Columns(CONST_SUM_REPAIR_GRD_SUM + 1).EditType = jgexEditNone
      mCGridExSum.Prompt_Clear
            
   ElseIf enumEdit = EditText Then
   
      grdSystem.Columns(CONST_INDEX_GRD_SYS + 1).EditType = jgexEditTextBox
      grdSystem.Columns(CONST_REPAIR_GRD_SYS + 1).EditType = jgexEditTextBox
      mCGridExSystem.Prompt_Clear
      Call mCGridExSystem.Prompt_Add(CONST_INDEX_GRD_SYS + 1)
      Call mCGridExSystem.Prompt_Add(CONST_REPAIR_GRD_SYS + 1)
            
      grdSummary.Columns(CONST_REPAIR_CODE_GRD_SUM + 1).EditType = jgexEditTextBox
      grdSummary.Columns(CONST_SUM_REPAIR_GRD_SUM + 1).EditType = jgexEditTextBox
      mCGridExSum.Prompt_Clear
      Call mCGridExSum.Prompt_Add(CONST_REPAIR_CODE_GRD_SUM + 1)
      Call mCGridExSum.Prompt_Add(CONST_SUM_REPAIR_GRD_SUM + 1)
      
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Change_EditType")
   Err.Raise gErrhandler.LastErrNo, "Change_EditType", gErrhandler.LastErrMsg
End Sub

Private Function getYearFromThDate(ByVal pThDate As String)
On Error GoTo ErrHandle
   
   If pThDate Like gConstMskDateFormat Then
      getYearFromThDate = Mid$(pThDate, 7, 4)
   Else
      getYearFromThDate = ""
   End If
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "getYearFromThDate")
   Err.Raise gErrhandler.LastErrNo, "getYearFromThDate", gErrhandler.LastErrMsg
End Function

Private Function GetCusInducatorAmt(ByVal pCusInducatorYear As String, ByRef pCusInducatorAmt As String) As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim dRowcount As Long
   Dim sData As String
   Dim i As Long
   Dim sServiceName As String
   
   GetCusInducatorAmt = True
   pCusInducatorAmt = ""
   
   If Trim$(pCusInducatorYear) = "" Then
      Exit Function
   End If
   
   pSASD = gSaSc.SASDAlloc
   If Not modUtil.SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", pCusInducatorYear) Then GoTo BEFORE_EXIT
   
   sServiceName = "E8_LstCusIndicator"
   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
   
   If rcode <= 0 Then
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , sServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
      Call EndProgram
      GoTo BEFORE_EXIT
   End If
   
   sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
   If val(sData) = RET_DATA_NOT_FOUND Then
      GetCusInducatorAmt = False
      Call GetResMsg(0, GetMsg(No_Data_Found, "ดัชนีราคาผู้บริโภค ปี " & pCusInducatorYear), , vbInformation, MSG_TITLE_INFORMATION)
      GoTo BEFORE_EXIT
   Else
      If Not SASDShow_Return_Get(gSaSc, rcode, , , False) Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   sData = gSaSc.SASDGetValue(rcode, "ROW_COUNT")
   dRowcount = val(sData)
   
   If dRowcount > 0 Then
      pCusInducatorAmt = SASDGetValue_Array(gSaSc, rcode, "AMOUNT", 0)
   End If
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetCusInducatorAmt")
   Err.Raise gErrhandler.LastErrNo, "GetCusInducatorAmt", gErrhandler.LastErrMsg
End Function

Private Function CalCusIndFromJn2Date(ByVal Index As Integer) As Boolean
On Error GoTo ErrHandle

   CalCusIndFromJn2Date = False
   
   If Not mskDate(Index).Text Like gConstMskDateFormat Then
      mCusIndicatorYear = ""
      mCusIndicatorAmt = ""
      txtCapYearReport_1.Text = ""
      Call Calculate_Index_1
      GoTo BEFORE_EXIT
   End If
   
   If mskDate(Index).Text = gConstMskDate Then
      GoTo BEFORE_EXIT
   End If
   
   Dim sLbl As String
   Dim sYear As String
   Dim sAmt As String

   sLbl = ""
   If Index = 0 Then
      sLbl = "วันที่จัดทำ"
   End If
   
   If mskDate(Index).Text <> gConstMskDate Then
      If Not Validate_Date(mskDate(Index).Text, False, , sLbl, , False) Then
         mLock.UnlockUI
         mskDate(Index).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   sYear = getYearFromThDate(mskDate(Index).Text)

   sAmt = ""
   If sYear <> "" Then
      If mCusIndicatorYear <> sYear Then
         If Not GetCusInducatorAmt(sYear, sAmt) Then
            mLock.UnlockUI
'''            mskDate(Index).SetFocus
            GoTo BEFORE_EXIT
         End If
         If sAmt = "" Then
            GoTo BEFORE_EXIT
         End If
         
         mCusIndicatorYear = sYear
         mCusIndicatorAmt = sAmt
         
         txtCapYearReport_1.Text = Format_Number(sAmt, 2, True)
         Call Calculate_Index_1
      End If
   End If
   
   CalCusIndFromJn2Date = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CalCusIndFromJn2Date")
   Err.Raise gErrhandler.LastErrNo, "CalCusIndFromJn2Date", gErrhandler.LastErrMsg
End Function
