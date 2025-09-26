VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmACCS515_1 
   BackColor       =   &H80000014&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   8205
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11775
   LinkTopic       =   "Form1"
   ScaleHeight     =   8205
   ScaleWidth      =   11775
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdEF20 
      Caption         =   "พิมพ์แบบ EF20"
      Height          =   375
      Left            =   9210
      TabIndex        =   85
      Top             =   6720
      Width           =   1245
   End
   Begin VB.CommandButton cmdEF18 
      Caption         =   "พิมพ์แบบ EF18"
      Height          =   375
      Left            =   9210
      TabIndex        =   84
      Top             =   6720
      Width           =   1245
   End
   Begin VB.CommandButton cmdEF5 
      Caption         =   "พิมพ์แบบ EF5"
      Height          =   375
      Left            =   9210
      TabIndex        =   83
      Top             =   6720
      Width           =   1245
   End
   Begin VB.Frame Frame 
      BackColor       =   &H00FFC0FF&
      BorderStyle     =   0  'None
      Height          =   6000
      Index           =   2
      Left            =   210
      TabIndex        =   8
      Top             =   7650
      Width           =   11535
      Begin GridEX20.GridEX grdAmount 
         Height          =   5715
         Left            =   120
         TabIndex        =   82
         Top             =   120
         Width           =   11265
         _ExtentX        =   19870
         _ExtentY        =   10081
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
         FormatStyle(1)  =   "frmACCS515_1.frx":0000
         FormatStyle(2)  =   "frmACCS515_1.frx":015C
         FormatStyle(3)  =   "frmACCS515_1.frx":020C
         FormatStyle(4)  =   "frmACCS515_1.frx":02C0
         FormatStyle(5)  =   "frmACCS515_1.frx":0398
         FormatStyle(6)  =   "frmACCS515_1.frx":0450
         FormatStyle(7)  =   "frmACCS515_1.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS515_1.frx":0550
      End
   End
   Begin VB.Frame Frame 
      BackColor       =   &H00C0FFFF&
      Height          =   6000
      Index           =   1
      Left            =   -150
      TabIndex        =   7
      Top             =   7710
      Width           =   11535
      Begin GridEX20.GridEX grdDaily 
         Height          =   5655
         Left            =   120
         TabIndex        =   81
         Top             =   180
         Width           =   11265
         _ExtentX        =   19870
         _ExtentY        =   9975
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
         FormatStyle(1)  =   "frmACCS515_1.frx":0728
         FormatStyle(2)  =   "frmACCS515_1.frx":0884
         FormatStyle(3)  =   "frmACCS515_1.frx":0934
         FormatStyle(4)  =   "frmACCS515_1.frx":09E8
         FormatStyle(5)  =   "frmACCS515_1.frx":0AC0
         FormatStyle(6)  =   "frmACCS515_1.frx":0B78
         FormatStyle(7)  =   "frmACCS515_1.frx":0C58
         ImageCount      =   0
         PrinterProperties=   "frmACCS515_1.frx":0C78
      End
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6680
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11745
      Begin VB.Frame Frame 
         BackColor       =   &H0080FF80&
         BorderStyle     =   0  'None
         Height          =   5670
         Index           =   0
         Left            =   630
         TabIndex        =   2
         Top             =   -120
         Width           =   10665
         Begin VB.Frame fraMain 
            BackColor       =   &H00FFFFFF&
            Caption         =   "รายละเอียดงบเปรียบเทียบยอดบัญชีเงินฝาก"
            Height          =   4920
            Left            =   120
            TabIndex        =   11
            Top             =   975
            Width           =   11295
            Begin VB.Frame fraDetail 
               BackColor       =   &H00C0C0FF&
               BorderStyle     =   0  'None
               Height          =   4305
               Index           =   1
               Left            =   60
               TabIndex        =   12
               Top             =   -60
               Width           =   11175
               Begin EMS.SmartTextBox txtTotalAmt 
                  Height          =   315
                  Index           =   1
                  Left            =   8200
                  TabIndex        =   13
                  TabStop         =   0   'False
                  Top             =   910
                  Width           =   1575
                  _ExtentX        =   2778
                  _ExtentY        =   556
                  Alignment       =   1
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
               Begin EMS.SmartTextBox txtRvTransAmt 
                  Height          =   315
                  Index           =   1
                  Left            =   3960
                  TabIndex        =   14
                  TabStop         =   0   'False
                  Top             =   910
                  Width           =   1575
                  _ExtentX        =   2778
                  _ExtentY        =   556
                  Alignment       =   1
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
               Begin EMS.SmartTextBox txtTotalEx 
                  Height          =   315
                  Index           =   1
                  Left            =   8200
                  TabIndex        =   15
                  TabStop         =   0   'False
                  Top             =   560
                  Width           =   1575
                  _ExtentX        =   2778
                  _ExtentY        =   556
                  Alignment       =   1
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
               Begin EMS.SmartTextBox txtExTransAmy 
                  Height          =   315
                  Index           =   1
                  Left            =   3960
                  TabIndex        =   16
                  TabStop         =   0   'False
                  Top             =   560
                  Width           =   1575
                  _ExtentX        =   2778
                  _ExtentY        =   556
                  Alignment       =   1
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
               Begin EMS.SmartTextBox txtBBRemainAmtBr 
                  Height          =   315
                  Index           =   1
                  Left            =   3960
                  TabIndex        =   17
                  TabStop         =   0   'False
                  Top             =   200
                  Width           =   1575
                  _ExtentX        =   2778
                  _ExtentY        =   556
                  Alignment       =   1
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
               Begin EMS.SmartTextBox txtTotalRvAmt 
                  Height          =   315
                  Index           =   1
                  Left            =   9540
                  TabIndex        =   18
                  Top             =   3855
                  Width           =   1335
                  _ExtentX        =   2355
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
                  ForeColor       =   12582912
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
               Begin EMS.SmartTextBox txtTotalExAmt 
                  Height          =   315
                  Index           =   1
                  Left            =   3990
                  TabIndex        =   19
                  Top             =   3860
                  Width           =   1335
                  _ExtentX        =   2355
                  _ExtentY        =   556
                  Alignment       =   1
                  BackColor       =   14737632
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   16777215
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
               Begin EMS.SmartTextBox txtSumExAmt 
                  Height          =   315
                  Index           =   1
                  Left            =   3990
                  TabIndex        =   20
                  Top             =   3500
                  Width           =   1335
                  _ExtentX        =   2355
                  _ExtentY        =   556
                  Alignment       =   1
                  BackColor       =   14737632
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   16777215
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
               Begin GridEX20.GridEX grdData_3 
                  Height          =   1400
                  Left            =   270
                  TabIndex        =   21
                  Top             =   2050
                  Width           =   5055
                  _ExtentX        =   8916
                  _ExtentY        =   2461
                  Version         =   "2.0"
                  BoundColumnIndex=   ""
                  ReplaceColumnIndex=   ""
                  EmptyRows       =   -1  'True
                  PreviewRowLines =   3
                  TabKeyBehavior  =   1
                  HeaderStyle     =   2
                  MethodHoldFields=   -1  'True
                  ContScroll      =   -1  'True
                  SelectionStyle  =   1
                  AllowEdit       =   0   'False
                  GroupByBoxVisible=   0   'False
                  ItemCount       =   1
                  DataMode        =   99
                  ColumnHeaderHeight=   285
                  IntProp1        =   0
                  FormatStylesCount=   7
                  FormatStyle(1)  =   "frmACCS515_1.frx":0E50
                  FormatStyle(2)  =   "frmACCS515_1.frx":0FAC
                  FormatStyle(3)  =   "frmACCS515_1.frx":105C
                  FormatStyle(4)  =   "frmACCS515_1.frx":1110
                  FormatStyle(5)  =   "frmACCS515_1.frx":11E8
                  FormatStyle(6)  =   "frmACCS515_1.frx":12A0
                  FormatStyle(7)  =   "frmACCS515_1.frx":1380
                  ImageCount      =   0
                  PrinterProperties=   "frmACCS515_1.frx":13A0
               End
               Begin GridEX20.GridEX grdData_4 
                  Height          =   1400
                  Left            =   5790
                  TabIndex        =   22
                  Top             =   2050
                  Width           =   5055
                  _ExtentX        =   8916
                  _ExtentY        =   2461
                  Version         =   "2.0"
                  BoundColumnIndex=   ""
                  ReplaceColumnIndex=   ""
                  EmptyRows       =   -1  'True
                  PreviewRowLines =   3
                  TabKeyBehavior  =   1
                  HeaderStyle     =   2
                  MethodHoldFields=   -1  'True
                  ContScroll      =   -1  'True
                  SelectionStyle  =   1
                  AllowEdit       =   0   'False
                  GroupByBoxVisible=   0   'False
                  ItemCount       =   1
                  DataMode        =   99
                  ColumnHeaderHeight=   285
                  IntProp1        =   0
                  FormatStylesCount=   7
                  FormatStyle(1)  =   "frmACCS515_1.frx":1578
                  FormatStyle(2)  =   "frmACCS515_1.frx":16D4
                  FormatStyle(3)  =   "frmACCS515_1.frx":1784
                  FormatStyle(4)  =   "frmACCS515_1.frx":1838
                  FormatStyle(5)  =   "frmACCS515_1.frx":1910
                  FormatStyle(6)  =   "frmACCS515_1.frx":19C8
                  FormatStyle(7)  =   "frmACCS515_1.frx":1AA8
                  ImageCount      =   0
                  PrinterProperties=   "frmACCS515_1.frx":1AC8
               End
               Begin EMS.SmartTextBox txtSumRvAmt 
                  Height          =   315
                  Index           =   1
                  Left            =   9510
                  TabIndex        =   23
                  Top             =   3500
                  Width           =   1335
                  _ExtentX        =   2355
                  _ExtentY        =   556
                  Alignment       =   1
                  BackColor       =   14737632
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   16777215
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
               Begin EMS.SmartTextBox txtTotalGFIMS 
                  Height          =   315
                  Index           =   1
                  Left            =   8200
                  TabIndex        =   24
                  TabStop         =   0   'False
                  Top             =   1270
                  Width           =   1575
                  _ExtentX        =   2778
                  _ExtentY        =   556
                  Alignment       =   1
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   12582912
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
               Begin EMS.SmartTextBox txtDifGFMISAmt 
                  Height          =   315
                  Index           =   1
                  Left            =   3960
                  TabIndex        =   25
                  TabStop         =   0   'False
                  Top             =   1290
                  Width           =   1575
                  _ExtentX        =   2778
                  _ExtentY        =   556
                  Alignment       =   1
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
               Begin VB.Label lblAmount_Minus2 
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ยอดคงเหลือเมื่อหักระหว่างงวด"
                  Height          =   195
                  Left            =   1845
                  TabIndex        =   48
                  Top             =   3920
                  Width           =   2100
               End
               Begin VB.Label lblAmount_Plus2 
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ยอดคงเหลือบวกระหว่างงวด"
                  ForeColor       =   &H00C00000&
                  Height          =   195
                  Left            =   7515
                  TabIndex        =   47
                  Top             =   3920
                  Width           =   1920
               End
               Begin VB.Label lblCheqe2 
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "รวมหักระหว่างงวด"
                  Height          =   195
                  Left            =   2655
                  TabIndex        =   46
                  Top             =   3560
                  Width           =   1275
               End
               Begin VB.Label lblTotal2 
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "รวมบวกระหว่างงวด"
                  Height          =   195
                  Left            =   8055
                  TabIndex        =   45
                  Top             =   3560
                  Width           =   1365
               End
               Begin VB.Label Label3 
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "บาท"
                  Height          =   195
                  Left            =   5580
                  TabIndex        =   44
                  Top             =   1750
                  Width           =   285
               End
               Begin VB.Label lblBBRemainAmt 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "73,676,376.97"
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
                  Index           =   1
                  Left            =   3960
                  TabIndex        =   43
                  Top             =   1755
                  Width           =   1545
               End
               Begin VB.Label Label5 
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ยอดเงินคงเหลือใน Bank Statement"
                  Height          =   195
                  Left            =   300
                  TabIndex        =   42
                  Top             =   1755
                  Width           =   2505
               End
               Begin VB.Label Label14 
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "บาท"
                  Height          =   195
                  Left            =   5600
                  TabIndex        =   41
                  Top             =   1330
                  Width           =   285
               End
               Begin VB.Label Label13 
                  BackColor       =   &H80000014&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ผลต่างของเงินฝากในระบบ GFMIS กับบัญชีแยกประเภท"
                  ForeColor       =   &H00000000&
                  Height          =   255
                  Left            =   45
                  TabIndex        =   40
                  Top             =   1300
                  Width           =   3900
               End
               Begin VB.Label Label1 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ยอดคงเหลือเมื่อหักผลต่าง"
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
                  Left            =   6165
                  TabIndex        =   39
                  Top             =   1335
                  Width           =   1980
               End
               Begin VB.Label Label2 
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "บาท"
                  Height          =   195
                  Left            =   9900
                  TabIndex        =   38
                  Top             =   1330
                  Width           =   285
               End
               Begin VB.Label Label6 
                  Alignment       =   1  'Right Justify
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ยอดยกมา"
                  Height          =   195
                  Left            =   3210
                  TabIndex        =   37
                  Top             =   260
                  Width           =   735
               End
               Begin VB.Label Label7 
                  Alignment       =   1  'Right Justify
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "บวก"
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
                  Left            =   1840
                  TabIndex        =   36
                  Top             =   620
                  Width           =   400
               End
               Begin VB.Label Label8 
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "รับระหว่างงวด"
                  Height          =   195
                  Left            =   2945
                  TabIndex        =   35
                  Top             =   620
                  Width           =   1000
               End
               Begin VB.Label Label9 
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "บาท"
                  Height          =   195
                  Left            =   5600
                  TabIndex        =   34
                  Top             =   620
                  Width           =   400
               End
               Begin VB.Label Label10 
                  Alignment       =   1  'Right Justify
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "รวม"
                  Height          =   195
                  Left            =   7785
                  TabIndex        =   33
                  Top             =   615
                  Width           =   360
               End
               Begin VB.Label Label11 
                  Alignment       =   1  'Right Justify
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "หัก"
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
                  Left            =   1920
                  TabIndex        =   32
                  Top             =   970
                  Width           =   350
               End
               Begin VB.Label Label12 
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "จ่ายระหว่างงวด"
                  Height          =   255
                  Left            =   2905
                  TabIndex        =   31
                  Top             =   940
                  Width           =   1040
               End
               Begin VB.Label Label15 
                  Alignment       =   1  'Right Justify
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ยอดคงเหลือ"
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
                  Height          =   195
                  Left            =   7140
                  TabIndex        =   30
                  Top             =   975
                  Width           =   1005
               End
               Begin VB.Label Label16 
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "บาท"
                  Height          =   195
                  Left            =   5600
                  TabIndex        =   29
                  Top             =   970
                  Width           =   405
               End
               Begin VB.Label Label17 
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "บาท"
                  Height          =   195
                  Left            =   9900
                  TabIndex        =   28
                  Top             =   620
                  Width           =   405
               End
               Begin VB.Label Label18 
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "บาท"
                  Height          =   195
                  Left            =   9900
                  TabIndex        =   27
                  Top             =   970
                  Width           =   405
               End
               Begin VB.Label lblBBRemainDate 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ณ 30 ก.ค. 53"
                  Height          =   195
                  Index           =   1
                  Left            =   3015
                  TabIndex        =   26
                  Top             =   1755
                  Width           =   930
               End
            End
            Begin VB.Frame fraDetail 
               BackColor       =   &H00C0E0FF&
               BorderStyle     =   0  'None
               Height          =   4605
               Index           =   0
               Left            =   720
               TabIndex        =   49
               Top             =   750
               Width           =   11235
               Begin EMS.SmartTextBox txtTotalRvAmt 
                  Height          =   315
                  Index           =   0
                  Left            =   9510
                  TabIndex        =   50
                  TabStop         =   0   'False
                  Top             =   4020
                  Width           =   1335
                  _ExtentX        =   2355
                  _ExtentY        =   556
                  Alignment       =   1
                  BackColor       =   14737632
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   12582912
                  Enabled         =   0   'False
                  MaxValue        =   0
                  MaxLength       =   0
                  ScrollBars      =   0
                  TabOnEnter      =   0   'False
                  Text            =   ""
                  Id              =   ""
                  ForeColor       =   12582912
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
               Begin EMS.SmartTextBox txtTotalExAmt 
                  Height          =   315
                  Index           =   0
                  Left            =   3990
                  TabIndex        =   51
                  Top             =   4020
                  Width           =   1335
                  _ExtentX        =   2355
                  _ExtentY        =   556
                  Alignment       =   1
                  BackColor       =   14737632
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   16777215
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
               Begin EMS.SmartTextBox txtSumExAmt 
                  Height          =   315
                  Index           =   0
                  Left            =   3990
                  TabIndex        =   52
                  Top             =   3675
                  Width           =   1335
                  _ExtentX        =   2355
                  _ExtentY        =   556
                  Alignment       =   1
                  BackColor       =   14737632
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   16777215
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
               Begin GridEX20.GridEX grdData_1 
                  Height          =   1695
                  Left            =   270
                  TabIndex        =   53
                  Top             =   1920
                  Width           =   5055
                  _ExtentX        =   8916
                  _ExtentY        =   2990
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
                  FormatStyle(1)  =   "frmACCS515_1.frx":1CA0
                  FormatStyle(2)  =   "frmACCS515_1.frx":1DFC
                  FormatStyle(3)  =   "frmACCS515_1.frx":1EAC
                  FormatStyle(4)  =   "frmACCS515_1.frx":1F60
                  FormatStyle(5)  =   "frmACCS515_1.frx":2038
                  FormatStyle(6)  =   "frmACCS515_1.frx":20F0
                  FormatStyle(7)  =   "frmACCS515_1.frx":21D0
                  ImageCount      =   0
                  PrinterProperties=   "frmACCS515_1.frx":21F0
               End
               Begin GridEX20.GridEX grdData_2 
                  Height          =   1695
                  Left            =   5790
                  TabIndex        =   54
                  Top             =   1920
                  Width           =   5055
                  _ExtentX        =   8916
                  _ExtentY        =   2990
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
                  FormatStyle(1)  =   "frmACCS515_1.frx":23C8
                  FormatStyle(2)  =   "frmACCS515_1.frx":2524
                  FormatStyle(3)  =   "frmACCS515_1.frx":25D4
                  FormatStyle(4)  =   "frmACCS515_1.frx":2688
                  FormatStyle(5)  =   "frmACCS515_1.frx":2760
                  FormatStyle(6)  =   "frmACCS515_1.frx":2818
                  FormatStyle(7)  =   "frmACCS515_1.frx":28F8
                  ImageCount      =   0
                  PrinterProperties=   "frmACCS515_1.frx":2918
               End
               Begin EMS.SmartTextBox txtSumRvAmt 
                  Height          =   315
                  Index           =   0
                  Left            =   9510
                  TabIndex        =   55
                  Top             =   3660
                  Width           =   1335
                  _ExtentX        =   2355
                  _ExtentY        =   556
                  Alignment       =   1
                  BackColor       =   14737632
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   16777215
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
               Begin EMS.SmartTextBox txtTotalAmt 
                  Height          =   315
                  Index           =   0
                  Left            =   8200
                  TabIndex        =   56
                  TabStop         =   0   'False
                  Top             =   960
                  Width           =   1575
                  _ExtentX        =   2778
                  _ExtentY        =   556
                  Alignment       =   1
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   12582912
                  Enabled         =   0   'False
                  ScrollBars      =   0
                  TabOnEnter      =   0   'False
                  Text            =   ""
                  Id              =   ""
                  ForeColor       =   12582912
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
               Begin EMS.SmartTextBox txtTotalEx 
                  Height          =   315
                  Index           =   0
                  Left            =   8200
                  TabIndex        =   57
                  TabStop         =   0   'False
                  Top             =   600
                  Width           =   1575
                  _ExtentX        =   2778
                  _ExtentY        =   556
                  Alignment       =   1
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
               Begin EMS.SmartTextBox txtRvTransAmt 
                  Height          =   315
                  Index           =   0
                  Left            =   3960
                  TabIndex        =   58
                  TabStop         =   0   'False
                  Top             =   960
                  Width           =   1575
                  _ExtentX        =   2778
                  _ExtentY        =   556
                  Alignment       =   1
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
               Begin EMS.SmartTextBox txtExTransAmy 
                  Height          =   315
                  Index           =   0
                  Left            =   3960
                  TabIndex        =   59
                  TabStop         =   0   'False
                  Top             =   600
                  Width           =   1575
                  _ExtentX        =   2778
                  _ExtentY        =   556
                  Alignment       =   1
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
               Begin EMS.SmartTextBox txtBBRemainAmtBr 
                  Height          =   315
                  Index           =   0
                  Left            =   3960
                  TabIndex        =   60
                  TabStop         =   0   'False
                  Top             =   240
                  Width           =   1575
                  _ExtentX        =   2778
                  _ExtentY        =   556
                  Alignment       =   1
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
               Begin VB.Label lblTotal1 
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "รวมเงินฝากระหว่างทาง"
                  Height          =   195
                  Left            =   7845
                  TabIndex        =   80
                  Top             =   3720
                  Width           =   1605
               End
               Begin VB.Label lblCheqe1 
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "รวมเช็คที่ยังไม่ขึ้นเงิน"
                  Height          =   195
                  Left            =   2385
                  TabIndex        =   79
                  Top             =   3720
                  Width           =   1530
               End
               Begin VB.Label lblAmount_Plus1 
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ยอดคงเหลือเมื่อบวกเงินฝากระหว่างทาง"
                  ForeColor       =   &H00C00000&
                  Height          =   195
                  Left            =   6705
                  TabIndex        =   78
                  Top             =   4080
                  Width           =   2730
               End
               Begin VB.Label lblAmount_Minus1 
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ยอดคงเหลือเมื่อหักเช็คที่ยังไม่ขึ้นเงิน"
                  Height          =   195
                  Left            =   1350
                  TabIndex        =   77
                  Top             =   4080
                  Width           =   2565
               End
               Begin VB.Label lblUnit_6 
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "บาท"
                  Height          =   195
                  Left            =   5580
                  TabIndex        =   76
                  Top             =   1500
                  Width           =   285
               End
               Begin VB.Label lblBBRemainAmt 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "1,066,816.08"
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
                  Index           =   0
                  Left            =   3960
                  TabIndex        =   75
                  Top             =   1500
                  Width           =   1575
               End
               Begin VB.Label lbl_1 
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ยอดเงินคงเหลือใน Bank Statement"
                  Height          =   195
                  Left            =   270
                  TabIndex        =   74
                  Top             =   1500
                  Width           =   2505
               End
               Begin VB.Label lblUnit_5 
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "บาท"
                  Height          =   195
                  Left            =   9900
                  TabIndex        =   73
                  Top             =   1005
                  Width           =   285
               End
               Begin VB.Label lblUnit_4 
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "บาท"
                  Height          =   195
                  Left            =   9900
                  TabIndex        =   72
                  Top             =   645
                  Width           =   285
               End
               Begin VB.Label lblAmount 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ยอดคงเหลือ"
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
                  Left            =   7140
                  TabIndex        =   71
                  Top             =   1005
                  Width           =   930
               End
               Begin VB.Label lblSum 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "รวม"
                  Height          =   195
                  Left            =   7785
                  TabIndex        =   70
                  Top             =   645
                  Width           =   285
               End
               Begin VB.Label lblUnit_3 
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "บาท"
                  Height          =   195
                  Left            =   5600
                  TabIndex        =   69
                  Top             =   960
                  Width           =   285
               End
               Begin VB.Label lblPayment 
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "จ่ายระหว่างงวด"
                  Height          =   195
                  Left            =   2880
                  TabIndex        =   68
                  Top             =   1005
                  Width           =   1050
               End
               Begin VB.Label lblMinus 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "หัก"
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
                  Left            =   1945
                  TabIndex        =   67
                  Top             =   1005
                  Width           =   225
               End
               Begin VB.Label txtUnit_2 
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "บาท"
                  Height          =   195
                  Left            =   5600
                  TabIndex        =   66
                  Top             =   600
                  Width           =   285
               End
               Begin VB.Label lblReceipt 
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "รับระหว่างงวด"
                  Height          =   195
                  Left            =   2955
                  TabIndex        =   65
                  Top             =   645
                  Width           =   975
               End
               Begin VB.Label lblPlus 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "บวก"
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
                  Left            =   1840
                  TabIndex        =   64
                  Top             =   645
                  Width           =   330
               End
               Begin VB.Label lblUnit_1 
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "บาท"
                  Height          =   195
                  Left            =   5600
                  TabIndex        =   63
                  Top             =   240
                  Width           =   285
               End
               Begin VB.Label lblMoney 
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ยอดยกมา"
                  Height          =   195
                  Left            =   3240
                  TabIndex        =   62
                  Top             =   285
                  Width           =   690
               End
               Begin VB.Label lblBBRemainDate 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ณ. 30 ก.ค. 53"
                  Height          =   195
                  Index           =   0
                  Left            =   2955
                  TabIndex        =   61
                  Top             =   1500
                  Width           =   975
               End
            End
         End
         Begin VB.ComboBox cboBookBank 
            Height          =   315
            Left            =   2280
            Style           =   2  'Dropdown List
            TabIndex        =   10
            Top             =   600
            Width           =   5400
         End
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Left            =   3030
            TabIndex        =   3
            TabStop         =   0   'False
            Top             =   240
            Width           =   4590
            _ExtentX        =   8096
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
         Begin EMS.SmartTextBox txtOrgCode 
            Height          =   315
            Left            =   2280
            TabIndex        =   4
            TabStop         =   0   'False
            Top             =   240
            Width           =   700
            _ExtentX        =   1244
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
         Begin VB.Label lblDivision 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "หน่วยงานเจ้าของบัญชี"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   680
            TabIndex        =   6
            Top             =   240
            Width           =   1530
         End
         Begin VB.Label lblAccountName 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "บัญชีธนาคาร"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1305
            TabIndex        =   5
            Top             =   600
            Width           =   900
         End
      End
      Begin EMS_Control.SmartTab stbMainMenu 
         Height          =   450
         Left            =   120
         TabIndex        =   9
         Top             =   180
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
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10500
      TabIndex        =   1
      Top             =   6720
      Width           =   1215
   End
End
Attribute VB_Name = "frmACCS515_1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS515_1"
Private Const SCREEN_ID = "ACCS515_1"
Private Const TITLE_NAME = "รายละเอียดเอกสารการลงบัญชี"

Private mCGridEX_1 As CGridEX, mCGridEX_2 As CGridEX, mCGridEX_3 As CGridEX, mCGridEX_4 As CGridEX, mGridDaily As CGridEX, mGridSummary As CGridEX
Private mCArray_1 As CgrdArray, mCArray_2 As CgrdArray, mCArray_3 As CgrdArray, mCArray_4 As CgrdArray, mArrayDaily As CgrdArray, mArraySummary As CgrdArray
Private mCArray_BookBank As CgrdArray
Private iMode As Enum_ScrMode
Private bFromLoad As Boolean
Private Enum COL_GRD_DETAIL
   DATA_DESC = 0
   MONEY_AMT
   count
End Enum
Private Enum COL_SUMMARY
   acc_code
   acc_name
   DR_MM_AMT
   CR_MM_AMT
   CF_DR_MM_AMT
   CF_CR_MM_AMT
   count
End Enum

Private Enum COL_DAILY
   JOURNAL_DATE = 0
   JOURNAL_NO
   acc_name
   acc_code
   DR_AMT
   CR_AMT
   AMT_TYPE
   JOURNAL_ID
   count
End Enum
Private Enum col
   BB_REMAIN_ID
   BOOK_BANK_ID
   BOOK_BANK_TYPE
   BOOK_BANK_NO
   BOOK_BANK_NAME
   BB_REMAIN_DATE
   BB_REMAIN_AMT
   TOTAL_GFMIS
   count
End Enum

Private Const MENU_NAME_0 = "ตรวจสอบงบเปรียบเทียบยอดบัญชีเงินฝาก"
Private Const MENU_NAME_1 = "ตรวจสอบการลงบัญชีรายวันทั่วไป"
Private Const MENU_NAME_2 = "ตรวจสอบข้อมูลยอดคงเหลือในบัญชีแยกประเภททั่วไป"

Private mBBName As String
Private mOrgID As String
Private mOrgCode As String
Private mOrgName As String
Private mBudgetYear As String
Private mTbMMMonth As String
Private mTbMMYear  As String
Public Property Let ORG_CODE(val As String)
   mOrgCode = val
End Property
Public Property Let ORG_NAME(val As String)
   mOrgName = val
End Property
Public Property Let ORG_ID(val As String)
   mOrgID = val
End Property
Public Property Let BUDGET_YEAR(val As String)
   mBudgetYear = val
End Property

Public Property Let MM_MONTH(val As String)
   mTbMMMonth = val
End Property

Public Property Let MM_YEAR(val As String)
   mTbMMYear = val
End Property
Public Property Let BB_NAME(val As String)
   mBBName = val
End Property
'==================

Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
   Dim m_ColCount_1 As Long, m_ColCount_2 As Long, m_ColCount_3 As Long, m_ColCount_4 As Long
   
   Dim m_GXColumns_1() As GXColumn, m_GXColumns_2() As GXColumn, m_GXColumns_3() As GXColumn, m_GXColumns_4() As GXColumn
   Dim m_GXColumns_Daily() As GXColumn, m_GXColumns_Amount() As GXColumn
   Dim m_ColCount_Daily As Long, m_ColCount_Amount As Long
   
   Dim m_TotalWidth As Long

   Set mCGridEX_1 = New CGridEX
   Set mCGridEX_2 = New CGridEX
   Set mCGridEX_3 = New CGridEX
   Set mCGridEX_4 = New CGridEX
   
   Set mCArray_1 = New CgrdArray
   Set mCArray_2 = New CgrdArray
   Set mCArray_3 = New CgrdArray
   Set mCArray_4 = New CgrdArray

   Call Grid_Init_Default(grdData_1, True, True, True)
   Call Grid_Init_Default(grdData_2, True, True, True)
   Call Grid_Init_Default(grdData_3, True, True, True)
   Call Grid_Init_Default(grdData_4, True, True, True)
   Call Grid_Init_Default(grdAmount, False, True, True)
   Call Grid_Init_Default(grdDaily, True, True, True)
   
   Call AddGridColumn(m_GXColumns_1, m_ColCount_1, jgexText, jgexEditNone, "เช็คที่ยังไม่ขึ้นเงิน", 13, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns_1, m_ColCount_1, jgexText, jgexEditNone, "เป็นเงิน", 5, jgexAlignRight)
   
   Call AddGridColumn(m_GXColumns_2, m_ColCount_2, jgexText, jgexEditNone, "เงินฝากระหว่างทาง", 13, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns_2, m_ColCount_2, jgexText, jgexEditNone, "เป็นเงิน", 5, jgexAlignRight)
   
   Call AddGridColumn(m_GXColumns_3, m_ColCount_3, jgexText, jgexEditNone, "หักระหว่างงวด", 13, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns_3, m_ColCount_3, jgexText, jgexEditNone, "เป็นเงิน", 5, jgexAlignRight)
   
   Call AddGridColumn(m_GXColumns_4, m_ColCount_4, jgexText, jgexEditNone, "บวกระหว่างงวด", 13, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns_4, m_ColCount_4, jgexText, jgexEditNone, "เป็นเงิน", 5, jgexAlignRight)
   
   
   Call AddGridColumn(m_GXColumns_Daily, m_ColCount_Daily, jgexText, jgexEditNone, "วันที่", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns_Daily, m_ColCount_Daily, jgexText, jgexEditNone, "เลขที่อ้างอิงการลงบัญชี", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns_Daily, m_ColCount_Daily, jgexText, jgexEditNone, "รายการ", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns_Daily, m_ColCount_Daily, jgexText, jgexEditNone, "เลขที่บัญชี", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns_Daily, m_ColCount_Daily, jgexText, jgexEditNone, "เดบิต", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns_Daily, m_ColCount_Daily, jgexText, jgexEditNone, "เครดิต", 2, jgexAlignRight)

   Call AddGridColumn(m_GXColumns_Amount, m_ColCount_Amount, jgexText, jgexEditNone, "เลขที่บัญชี", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns_Amount, m_ColCount_Amount, jgexText, jgexEditNone, "รายการบัญชี", 7, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns_Amount, m_ColCount_Amount, jgexText, jgexEditNone, "เดบิต (งวดนี้)", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns_Amount, m_ColCount_Amount, jgexText, jgexEditNone, "เครดิต (งวดนี้)", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns_Amount, m_ColCount_Amount, jgexText, jgexEditNone, "เดบิต (ยอดสะสม)", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns_Amount, m_ColCount_Amount, jgexText, jgexEditNone, "เครดิต (ยอดสะสม)", 3, jgexAlignRight)

   m_TotalWidth = 18
   Call CrateGrid(grdData_1, m_GXColumns_1, m_TotalWidth, 300)
   Call CrateGrid(grdData_2, m_GXColumns_2, m_TotalWidth, 300)
   Call CrateGrid(grdData_3, m_GXColumns_3, m_TotalWidth, 300)
   Call CrateGrid(grdData_4, m_GXColumns_4, m_TotalWidth, 300)
   Call CrateGrid(grdDaily, m_GXColumns_Daily, m_TotalWidth, 350)
   Call CrateGrid(grdAmount, m_GXColumns_Amount, 21, 350)
   
   Call mCArray_1.Init(COL_GRD_DETAIL.count)
   Call mCArray_2.Init(COL_GRD_DETAIL.count)
   Call mCArray_3.Init(COL_GRD_DETAIL.count)
   Call mCArray_4.Init(COL_GRD_DETAIL.count)
   Call mArrayDaily.Init(COL_DAILY.count)
   Call mArraySummary.Init(COL_SUMMARY.count)
   
   Call mCGridEX_1.InitObject(grdData_1, mCArray_1, , False)
   Call mCGridEX_2.InitObject(grdData_2, mCArray_2, , False)
   Call mCGridEX_3.InitObject(grdData_3, mCArray_3, , False)
   Call mCGridEX_4.InitObject(grdData_4, mCArray_4, , False)
   Call mGridDaily.InitObject(grdDaily, mArrayDaily, , False)
   Call mGridSummary.InitObject(grdAmount, mArraySummary, , False)

   mCGridEX_1.AutoSortColumn = False
   mCGridEX_1.NotColumnResize = True
   
   mCGridEX_2.AutoSortColumn = False
   mCGridEX_2.NotColumnResize = True
   
   mCGridEX_3.AutoSortColumn = False
   mCGridEX_3.NotColumnResize = True
   
   mCGridEX_4.AutoSortColumn = False
   mCGridEX_4.NotColumnResize = True

   mGridDaily.AutoSortColumn = False
   mGridDaily.NotColumnResize = True
   
   mGridSummary.AutoSortColumn = False
   mGridSummary.NotColumnResize = True

   grdAmount.AllowEdit = False
   grdDaily.AllowEdit = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub cboBookBank_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ChkBBType
   Call GetData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboBookBank_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboBookBank_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If


   Call ChkBBType
   Call GetData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboBookBank_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEF18_Click()
On Error GoTo ErrHandle
   Dim clsRep As clsReport
   Dim mErrCode As Long
   Dim sFirstDate As String
   Dim sLastDate As String
   If Not mLock.LockUI Then
      Exit Sub
   End If

   sFirstDate = "01/" & mTbMMMonth & "/" & mTbMMYear
   sLastDate = ThaiDate(GetLastDateOfMonth(mTbMMMonth, mTbMMYear))
   
   Load frmPreview
         
   Set clsRep = New clsRptACCR511
   Set clsRep.VSPrinter = frmPreview.mSVSP
   Call clsRep.AddParam("ACCR511", "SCREEN_ID")
   Call clsRep.AddParam(mBudgetYear, "BUDGET_YEAR")
   Call clsRep.AddParam(mOrgCode, "ORG_CODE")
   Call clsRep.AddParam(mOrgID, "ORG_ID")
   Call clsRep.AddParam(mOrgName, "ORG_NAME")
   Call clsRep.AddParam(sFirstDate, "JOURNAL_DATE_FR")
   Call clsRep.AddParam(sLastDate, "JOURNAL_DATE_TO")
   Call clsRep.AddParam("", "REF_DOC_TYPE")
   Call clsRep.AddParam(mTbMMMonth, "TB_MM_MONTH")
   
   
   If Not clsRep.Previews(mErrCode) Then GoTo BEFORE_EXIT
   Call Openform_Child(frmPreview, frmMain.hwnd, True)
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEF18_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEF20_Click()
On Error GoTo ErrHandle
   Dim clsRep As clsReport
   Dim mErrCode As Long
   Dim sSeqNO As String
   Dim sSeqName As String
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If val(mTbMMMonth) >= 10 Then
      sSeqNO = Format$(val(mTbMMMonth) - 9, "00")
   Else
      sSeqNO = Format$(val(mTbMMMonth) + 3, "00")
   End If
   
   sSeqName = sSeqNO & " - " & LongMonthTH(val(mTbMMMonth))
   
   Load frmPreview
         
   Set clsRep = New clsRptACCR513
   Set clsRep.VSPrinter = frmPreview.mSVSP
   Call clsRep.AddParam("ACCR513", "SCREEN_ID")
   Call clsRep.AddParam(mBudgetYear, "BUDGET_YEAR")
   Call clsRep.AddParam(sSeqNO, "SEQ_NO_FR")
   Call clsRep.AddParam(sSeqNO, "SEQ_NO_TO")
   Call clsRep.AddParam(sSeqName, "SEQ_NAME_FR")
   Call clsRep.AddParam(mOrgCode, "ORG_CODE")
   Call clsRep.AddParam(mOrgID, "ORG_ID")
   Call clsRep.AddParam(mOrgName, "ORG_NAME")
   Call clsRep.AddParam("N", "CLOSE_BG_FLAG")
  
   If Not clsRep.Previews(mErrCode) Then GoTo BEFORE_EXIT
   Call Openform_Child(frmPreview, frmMain.hwnd, True)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEF20_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEF5_Click()
On Error GoTo ErrHandle
   
   Dim clsRep As clsReport
   Dim mErrCode As Long
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Load frmPreview
         
   Set clsRep = New clsRptACCR503
   Set clsRep.VSPrinter = frmPreview.mSVSP
   Call clsRep.AddParam(mTbMMMonth, "TB_MM_MONTH")
   Call clsRep.AddParam(mBudgetYear, "BUDGET_YEAR")
   Call clsRep.AddParam(mTbMMYear, "TB_MM_YYYY")
   Call clsRep.AddParam(mOrgID, "ORG_ID")
   Call clsRep.AddParam(mCArray_BookBank(cboBookBank.listindex + 1, COL_BOOK_BANK.BOOK_BANK_ID), "BOOK_BANK_ID")
   Call clsRep.AddParam(mCArray_BookBank(cboBookBank.listindex + 1, COL_BOOK_BANK.BOOK_BANK_TYPE), "BOOK_BANK_TYPE")
   Call clsRep.AddParam(mCArray_BookBank(cboBookBank.listindex + 1, COL_BOOK_BANK.BOOK_BANK_DESCRIPTION), "BOOK_BANK_NAME")
   
   If Not clsRep.Previews(mErrCode) Then GoTo BEFORE_EXIT
   Call Openform_Child(frmPreview, frmMain.hwnd, True)


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEF5_Click")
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
   
   Set mCGridEX_1 = New CGridEX
   Set mCGridEX_2 = New CGridEX
   Set mCGridEX_3 = New CGridEX
   Set mCGridEX_4 = New CGridEX
   Set mGridDaily = New CGridEX
   Set mGridSummary = New CGridEX
   
   Set mCArray_1 = New CgrdArray
   Set mCArray_2 = New CgrdArray
   Set mCArray_3 = New CgrdArray
   Set mCArray_4 = New CgrdArray
   Set mArrayDaily = New CgrdArray
   Set mArraySummary = New CgrdArray
   
   Call InitForm_Style(Me, True, True)
   Call initGrid
   Call SetTab
   Call SET_UI
   bFromLoad = True
   
   stbMainMenu.ShowMenu
   Call mLock.UnlockUI
   stbMainMenu.Selected(0) = True
   Call ClearField
   Call LoadDataDaily
   Call LoadDataSummary
   
   Call ChkBBType
   If mCArray_BookBank.ItemCount > 0 Then
      Call GetData
   End If
   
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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Call stbMainMenu.UsrTabTerminate_EX
   Set mLock = Nothing
   Set frmACCS513_1 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

'==================== Tab Manu ====================


Private Sub SetTab()
On Error GoTo ErrHandle
   Dim i As Long

   With stbMainMenu
      Call .AddMenu(MENU_NAME_0)
      Call .AddMenu(MENU_NAME_1)
      Call .AddMenu(MENU_NAME_2)

   End With

   stbMainMenu.DrawImage
   
   stbMainMenu.Left = 80

   For i = 0 To Frame.count - 1
      Frame(i).BorderStyle = vbFixedSingle
      Frame(i).BackColor = COLOR_TAB_PANEL
      Frame(i).Left = 80
      Frame(i).Top = 510
      Frame(i).Width = 11535
      Frame(i).height = 6000
   Next i
'
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTab")
   Err.Raise gErrhandler.LastErrNo, "SetTab", gErrhandler.LastErrMsg
End Sub

Private Sub stbMainMenu_Click(Index As Integer)
On Error GoTo ErrHandle
Dim iX As Integer
    
    If Not mLock.LockUI Then
        Exit Sub
    End If

   Select Case Index
      Case 0
         Frame(2).Visible = False
         Frame(1).Visible = False
         Frame(0).Visible = True
         cmdEF5.Visible = True
         cmdEF18.Visible = False
         cmdEF20.Visible = False
      Case 1
         Frame(2).Visible = False
         Frame(1).Visible = True
         Frame(0).Visible = False
         cmdEF5.Visible = False
         cmdEF18.Visible = True
         cmdEF20.Visible = False
      Case 2
         Frame(2).Visible = True
         Frame(1).Visible = False
         Frame(0).Visible = False
         cmdEF5.Visible = False
         cmdEF18.Visible = False
         cmdEF20.Visible = True
   End Select

    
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

'==================================================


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



Private Sub ChkBBType()
On Error GoTo ErrHandle
Dim Index As Long

   fraDetail(0).Visible = False
   fraDetail(1).Visible = False
      
   Index = GenIndex
   fraDetail(Index).Visible = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChkBBType")
   Err.Raise gErrhandler.LastErrNo, "ChkBBType", gErrhandler.LastErrMsg
End Sub

Private Function GenIndex() As Long
On Error GoTo ErrHandle
   Dim sBBType As String
   Dim row As Long
   row = cboBookBank.listindex + 1
   sBBType = mCArray_BookBank(row, COL_BOOK_BANK.BOOK_BANK_TYPE)
   If sBBType = "E" Or sBBType = "T" Then
      GenIndex = 1
   Else
      GenIndex = 0
   End If
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GenIndex")
   Err.Raise gErrhandler.LastErrNo, "GenIndex", gErrhandler.LastErrMsg
End Function

Private Sub ClearField()
On Error GoTo ErrHandle
   Dim ctrl As control
   
   For Each ctrl In Me.Controls
      If ctrl.name <> txtOrgCode.name And ctrl.name <> txtOrgName.name And ctrl.name <> cboBookBank.name Then
         Call ClearControlData(ctrl)
      End If
   Next ctrl
   lblBBRemainAmt(0).Caption = ""
   lblBBRemainAmt(1).Caption = ""
   lblBBRemainDate(0).Caption = ""
   lblBBRemainDate(1).Caption = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Function GetData()
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim i As Long
Dim pData() As String
Dim pData2() As String
Dim cls As clsPipeData
Dim Index  As Long
Dim summary As Double
   mCArray_1.Clear
   mCArray_3.Clear
   mCArray_4.Clear
   mCArray_2.Clear
   pSASD = gSaSc.SASDAlloc
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A5_LstCompareBBRemainD", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If gSaSc.SASDGetValue(rcode, "RET_CODE") = RET_DATA_NOT_FOUND Then
         Call ClearField
   End If
   If gSaSc.SASDGetValue(rcode, "RET_CODE") <> RET_DATA_NOT_FOUND Then
      If Not SASDShow_Return_Get(gSaSc, rcode, , , False) Then
         Call ClearField
         GoTo BEFORE_EXIT
      End If
   End If
   Index = GenIndex
   If gSaSc.SASDGetValue(rcode, "ORG_FULLCODE") <> "" Then
      txtOrgCode.Text = gSaSc.SASDGetValue(rcode, "ORG_FULLCODE")
      txtOrgCode.Text = Format_Org(txtOrgCode.Text)
      txtOrgName.Text = gSaSc.SASDGetValue(rcode, "ORG_NAME")
   Else
      txtOrgCode.Text = mOrgCode
      txtOrgName.Text = mOrgName
      txtOrgCode.tag = mOrgID
   End If
   txtBBRemainAmtBr(Index).Text = Format_Money(gSaSc.SASDGetValue(rcode, "BB_REMAIN_AMT_BE"))
   txtExTransAmy(Index).Text = Format_Money(gSaSc.SASDGetValue(rcode, "RV_TRANS_AMT"))
   txtTotalEx(Index).Text = Format_Money(gSaSc.SASDGetValue(rcode, "TOTAL_RV"))
   txtRvTransAmt(Index).Text = Format_Money(gSaSc.SASDGetValue(rcode, "EX_TRANS_AMT"))
   txtTotalAmt(Index).Text = Format_Money(gSaSc.SASDGetValue(rcode, "TOTAL_AMT"))
   lblBBRemainAmt(Index).Caption = Format_Money(gSaSc.SASDGetValue(rcode, "BB_REMAIN_AMT"))
   lblBBRemainDate(Index).Caption = IIf(gSaSc.SASDGetValue(rcode, "BB_REMAIN_DATE") <> "", "ณ " & ThaiShortDate(gSaSc.SASDGetValue(rcode, "BB_REMAIN_DATE")), "")
   lblBBRemainAmt(Index).tag = Format_Money(gSaSc.SASDGetValue(rcode, "BB_REMAIN_ID"))
   txtSumExAmt(Index).Text = Format_Money(gSaSc.SASDGetValue(rcode, "SUM_EX_AMT"))
   txtSumRvAmt(Index).Text = Format_Money(gSaSc.SASDGetValue(rcode, "SUM_RV_AMT"))
   txtTotalExAmt(Index).Text = Format_Money(gSaSc.SASDGetValue(rcode, "TOTAL_EX_AMT"))
   txtTotalRvAmt(Index).Text = Format_Money(gSaSc.SASDGetValue(rcode, "TOTAL_RV_AMT"))
   txtDifGFMISAmt(1).Text = Format_Money(gSaSc.SASDGetValue(rcode, "DIF_GFMIS_AMT"))
   txtTotalGFIMS(1).Text = Format_Money(gSaSc.SASDGetValue(rcode, "TOTAL_GFMIS"))

   RowCount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))
   Set cls = New clsPipeData
   Call cls.Init(gSaSc, RowPipe, RowCount, COL_DAILY.count, rcode)
   summary = 0
   For i = 0 To RowCount - 1
      Call cls.SetValue(i, "RECORD")
      ReDim pData(COL_GRD_DETAIL.count) As String
      pData(COL_GRD_DETAIL.DATA_DESC) = cls.GetValue(i)
      pData(COL_GRD_DETAIL.MONEY_AMT) = Format_Money(cls.GetValue(i))
      summary = summary + Unformat_Money(pData(COL_GRD_DETAIL.MONEY_AMT))
      mCArray_1.Add pData
      mCArray_3.Add pData
   Next i
   txtSumExAmt(Index).Text = Format_Money(CStr(summary))
   txtTotalExAmt(Index).Text = Format_Money(Unformat_Money(gSaSc.SASDGetValue(rcode, "BB_REMAIN_AMT")) - summary)

   RowCount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT_2"))
   Set cls = New clsPipeData
   Call cls.Init(gSaSc, RowPipe, RowCount, COL_DAILY.count, rcode)
   summary = 0
   For i = 0 To RowCount - 1
      Call cls.SetValue(i, "RECORD_2")
      ReDim pData(COL_GRD_DETAIL.count) As String
      pData(COL_GRD_DETAIL.DATA_DESC) = cls.GetValue(i)
      pData(COL_GRD_DETAIL.MONEY_AMT) = Format_Money(cls.GetValue(i))
      summary = summary + Unformat_Money(pData(COL_GRD_DETAIL.MONEY_AMT))
      mCArray_2.Add pData
      mCArray_4.Add pData
   Next i
   txtSumRvAmt(Index).Text = Format_Money(CStr(summary))
   txtTotalRvAmt(Index).Text = Format_Money(summary + Unformat_Money(txtTotalExAmt(Index).Text))
BEFORE_EXIT:
   mCGridEX_1.Rebind
   mCGridEX_2.Rebind
   mCGridEX_3.Rebind
   mCGridEX_4.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function

Private Function AddVar(pSASD As Long, Optional OPTION_TYPE As String = "") As Boolean
On Error GoTo ErrHandle
Dim row As Long
   AddVar = False
   
   row = cboBookBank.listindex + 1
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", OPTION_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mOrgID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TB_MM_MONTH", mTbMMMonth) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TB_MM_YYYY", mTbMMYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BOOK_BANK_ID", mCArray_BookBank(row, COL_BOOK_BANK.BOOK_BANK_ID)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BOOK_BANK_TYPE", mCArray_BookBank(row, COL_BOOK_BANK.BOOK_BANK_TYPE)) Then GoTo BEFORE_EXIT

   AddVar = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVar")
   Err.Raise gErrhandler.LastErrNo, "AddVar", gErrhandler.LastErrMsg
End Function
Private Sub SET_UI()
On Error GoTo ErrHandle
   Dim i As Long
   txtOrgCode.Text = mOrgCode
   txtOrgName.Text = mOrgName
   txtOrgCode.tag = mOrgID
   stbMainMenu.ZOrder (1)
   For i = 0 To 1
      fraDetail(i).Left = 30
      fraDetail(i).Top = 180
      fraDetail(i).Width = fraMain.Width - (30 * 2)
      fraDetail(i).height = fraMain.height - (180 * 2)
      fraDetail(i).Visible = False
      fraDetail(i).BackColor = COLOR_TAB_PANEL
   Next i
   fraMain.BackColor = COLOR_TAB_PANEL
   
   Call LoadCboBookBank(cboBookBank, mCArray_BookBank, "C", mOrgID, False, , , mTbMMMonth, mTbMMYear)
   cboBookBank.listindex = FindBBName
   Call ChkBBType
   If cboBookBank.ListCount > 0 Then
      cboBookBank.listindex = 0
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SET_UI")
   Err.Raise gErrhandler.LastErrNo, "SET_UI", gErrhandler.LastErrMsg
End Sub

Private Function FindBBName() As Long
On Error GoTo ErrHandle
   Dim i As Long
   Dim result As Boolean
   FindBBName = -1
   result = False
   
   For i = 1 To mCArray_BookBank.ItemCount
      If mCArray_BookBank(i, COL_BOOK_BANK.BOOK_BANK_NAME) = mBBName Then
         result = True
         FindBBName = i - 1
         GoTo BEFORE_EXIT
      End If
   Next i
   
   If Not result Then FindBBName = -1
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FindBBName")
   Err.Raise gErrhandler.LastErrNo, "FindBBName", gErrhandler.LastErrMsg
End Function

Private Function LoadDataDaily() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim i As Long
Dim sOldJournalNo As String
Dim sOldAMtType As String
Dim bFirstDetail As Boolean
Dim pData() As String
Dim pData2() As String
Dim cls As clsPipeData
Dim strSpace As String
Dim amtType As String
Dim oldJrId As String
Dim newJrId As String
Dim oldAmtType As String


strSpace = Space$(5)

   pSASD = gSaSc.SASDAlloc
   mArrayDaily.Clear
   If Not AddVar(pSASD, "D") Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A5_LstTrialBalanceMMApprove", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_List(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   RowCount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))
   Set cls = New clsPipeData
   If Not cls.Init(gSaSc, ColumnPipe, RowCount, COL_DAILY.count, rcode) Then GoTo BEFORE_EXIT

   Call cls.SetValue(COL_DAILY.JOURNAL_DATE, "JOURNAL_DATE")
   Call cls.SetValue(COL_DAILY.JOURNAL_NO, "JOURNAL_NO")
   Call cls.SetValue(COL_DAILY.acc_name, "ACC_NAME")
   Call cls.SetValue(COL_DAILY.acc_code, "ACC_CODE")
   Call cls.SetValue(COL_DAILY.DR_AMT, "DR_AMT")
   Call cls.SetValue(COL_DAILY.CR_AMT, "CR_AMT")
   Call cls.SetValue(COL_DAILY.AMT_TYPE, "AMT_TYPE")
   Call cls.SetValue(COL_DAILY.JOURNAL_ID, "JOURNAL_ID")
   
   bFirstDetail = True
   For i = 0 To RowCount - 1
      ReDim pData(COL_DAILY.count) As String
      
      amtType = cls.GetValue(COL_DAILY.AMT_TYPE)
      newJrId = cls.GetValue(COL_DAILY.JOURNAL_ID)
      
'      If newJrId <> oldJrId Then
        pData(COL_DAILY.JOURNAL_DATE) = ThaiDate(cls.GetValue(COL_DAILY.JOURNAL_DATE))
        pData(COL_DAILY.JOURNAL_NO) = cls.GetValue(COL_DAILY.JOURNAL_NO)
        pData(COL_DAILY.acc_code) = cls.GetValue(COL_DAILY.acc_code)
'      Else
'        pData(COL_DAILY.JOURNAL_DATE) = ""
'        pData(COL_DAILY.JOURNAL_NO) = ""
'        pData(COL_DAILY.acc_code) = ""
'      End If
      
'      If amtType = "C" Then
'         pData(COL_DAILY.acc_name) = strSpace & cls.GetValue(COL_DAILY.acc_name)
'      Else
'         pData(COL_DAILY.acc_name) = cls.GetValue(COL_DAILY.acc_name)
'      End If
'
      If (amtType = "C") And (oldAmtType <> amtType) Then
         pData(COL_DAILY.acc_name) = strSpace & "Cr. " & cls.GetValue(COL_DAILY.acc_name)
      ElseIf (amtType = "D") And (oldAmtType <> amtType) Then
         pData(COL_DAILY.acc_name) = "Dr. " & cls.GetValue(COL_DAILY.acc_name)
      ElseIf amtType = "" Then
         pData(COL_DAILY.acc_name) = cls.GetValue(COL_DAILY.acc_name)
      Else
         pData(COL_DAILY.acc_name) = strSpace & cls.GetValue(COL_DAILY.acc_name)
      End If
      
      pData(COL_DAILY.DR_AMT) = Format_Money(cls.GetValue(COL_DAILY.DR_AMT))
      pData(COL_DAILY.CR_AMT) = Format_Money(cls.GetValue(COL_DAILY.CR_AMT))
      pData(COL_DAILY.AMT_TYPE) = amtType
      
      If oldJrId = newJrId Then
'         sOldJournalNo = pData(COL_DAILY.JOURNAL_NO)
         pData(COL_DAILY.JOURNAL_DATE) = ""
         pData(COL_DAILY.JOURNAL_NO) = ""
'      ElseIf i > 0 Then
'         ReDim pData2(COL_DAILY.count) As String
'         pData2(COL_DAILY.acc_name) = "(" & pData(COL_DAILY.JOURNAL_DESCRIPTION) & ")"
'         mArrayDaily.Add pData2
      End If
      
      
      If sOldAMtType <> pData(COL_DAILY.AMT_TYPE) Or sOldAMtType = "" Then
         bFirstDetail = True
      Else
         bFirstDetail = False
      End If
      
'      pData(COL_DAILY.acc_name) = Format_Cr_Dr(pData(COL_DAILY.acc_name), pData(COL_DAILY.AMT_TYPE), bFirstDetail)
      
'      If pData(COL_DAILY.JOURNAL_NO) <> "" Then sOldJournalNo = pData(COL_DAILY.JOURNAL_NO)
'      sOldAMtType = pData(COL_DAILY.AMT_TYPE)
      oldJrId = newJrId
      oldAmtType = amtType
      mArrayDaily.Add pData
'
'      If i = Rowcount - 1 Then
'         ReDim pData2(COL_DAILY.count) As String
'         pData2(COL_DAILY.acc_name) = "(" & pData(COL_DAILY.JOURNAL_DESCRIPTION) & ")"
'         mArrayDaily.Add pData2
'      End If
        
   Next i
   
BEFORE_EXIT:
   mGridDaily.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataDaily")
   Err.Raise gErrhandler.LastErrNo, "LoadDataDaily", gErrhandler.LastErrMsg
End Function

Private Function LoadDataSummary() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim i As Long
Dim cls As clsPipeData

   pSASD = gSaSc.SASDAlloc
   mArraySummary.Clear
   If Not AddVar(pSASD, "S") Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A5_LstTrialBalanceMMApprove", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_List(gSaSc, rcode) Then GoTo BEFORE_EXIT

   RowCount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))
   Set cls = New clsPipeData
   If Not cls.Init(gSaSc, ColumnPipe, RowCount, COL_SUMMARY.count, rcode) Then GoTo BEFORE_EXIT
   Call cls.SetValue(COL_SUMMARY.acc_name, "ACC_NAME")
   Call cls.SetValue(COL_SUMMARY.acc_code, "ACC_CODE")
   Call cls.SetValue(COL_SUMMARY.DR_MM_AMT, "DR_MM_AMT")
   Call cls.SetValue(COL_SUMMARY.CR_MM_AMT, "CR_MM_AMT")
   Call cls.SetValue(COL_SUMMARY.CF_DR_MM_AMT, "CF_DR_MM_AMT")
   Call cls.SetValue(COL_SUMMARY.CF_CR_MM_AMT, "CF_CR_MM_AMT")

   For i = 0 To RowCount - 1
      ReDim pData(COL_SUMMARY.count) As String

      pData(COL_SUMMARY.acc_name) = cls.GetValue(COL_SUMMARY.acc_name)
      pData(COL_SUMMARY.acc_code) = cls.GetValue(COL_SUMMARY.acc_code)
      pData(COL_SUMMARY.DR_MM_AMT) = Format_Money(cls.GetValue(COL_SUMMARY.DR_MM_AMT))
      pData(COL_SUMMARY.CR_MM_AMT) = Format_Money(cls.GetValue(COL_SUMMARY.CR_MM_AMT))
      pData(COL_SUMMARY.CF_DR_MM_AMT) = Format_Money(cls.GetValue(COL_SUMMARY.CF_DR_MM_AMT))
      pData(COL_SUMMARY.CF_CR_MM_AMT) = Format_Money(cls.GetValue(COL_SUMMARY.CF_CR_MM_AMT))
      
      mArraySummary.Add pData
   Next i

BEFORE_EXIT:
   mGridSummary.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataSummary")
   Err.Raise gErrhandler.LastErrNo, "LoadDataSummary", gErrhandler.LastErrMsg
End Function
