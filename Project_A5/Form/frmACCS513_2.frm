VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS513_2 
   BackColor       =   &H80000014&
   BorderStyle     =   0  'None
   ClientHeight    =   8160
   ClientLeft      =   60
   ClientTop       =   240
   ClientWidth     =   11880
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8160
   ScaleWidth      =   11880
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdPrintEF15 
      Caption         =   "พิมพ์แบบ EF5"
      Height          =   375
      Left            =   8700
      TabIndex        =   58
      Top             =   6700
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   57
      Top             =   6700
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6600
      Left            =   0
      TabIndex        =   0
      Top             =   -60
      Width           =   11715
      Begin VB.ComboBox cboBookBank 
         Enabled         =   0   'False
         Height          =   315
         Left            =   1680
         Style           =   2  'Dropdown List
         TabIndex        =   5
         Top             =   720
         Width           =   5160
      End
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Left            =   2430
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   360
         Width           =   4365
         _ExtentX        =   7699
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
         Left            =   1680
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   360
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
      Begin VB.Frame fraMain 
         BackColor       =   &H00FFFFFF&
         Caption         =   "รายละเอียดงบเปรียบเทียบยอดบัญชีเงินฝาก"
         Height          =   4830
         Left            =   240
         TabIndex        =   1
         Top             =   1200
         Width           =   11295
         Begin VB.Frame fraDetail 
            BackColor       =   &H00C0C0FF&
            BorderStyle     =   0  'None
            Height          =   4300
            Index           =   1
            Left            =   30
            TabIndex        =   18
            Top             =   510
            Width           =   11175
            Begin EMS.SmartTextBox txtTotalAmt 
               Height          =   315
               Index           =   1
               Left            =   8200
               TabIndex        =   53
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
               TabIndex        =   51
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
               TabIndex        =   48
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
               TabIndex        =   45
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
               TabIndex        =   42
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
               Left            =   9510
               TabIndex        =   19
               Top             =   3860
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
               TabIndex        =   20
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
               TabIndex        =   21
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
               SelectionStyle  =   1
               AllowEdit       =   0   'False
               GroupByBoxVisible=   0   'False
               ItemCount       =   1
               DataMode        =   99
               ColumnHeaderHeight=   285
               IntProp1        =   0
               FormatStylesCount=   7
               FormatStyle(1)  =   "frmACCS513_2.frx":0000
               FormatStyle(2)  =   "frmACCS513_2.frx":015C
               FormatStyle(3)  =   "frmACCS513_2.frx":020C
               FormatStyle(4)  =   "frmACCS513_2.frx":02C0
               FormatStyle(5)  =   "frmACCS513_2.frx":0398
               FormatStyle(6)  =   "frmACCS513_2.frx":0450
               FormatStyle(7)  =   "frmACCS513_2.frx":0530
               ImageCount      =   0
               PrinterProperties=   "frmACCS513_2.frx":0550
            End
            Begin GridEX20.GridEX grdData_4 
               Height          =   1400
               Left            =   5790
               TabIndex        =   23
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
               SelectionStyle  =   1
               AllowEdit       =   0   'False
               GroupByBoxVisible=   0   'False
               ItemCount       =   1
               DataMode        =   99
               ColumnHeaderHeight=   285
               IntProp1        =   0
               FormatStylesCount=   7
               FormatStyle(1)  =   "frmACCS513_2.frx":0728
               FormatStyle(2)  =   "frmACCS513_2.frx":0884
               FormatStyle(3)  =   "frmACCS513_2.frx":0934
               FormatStyle(4)  =   "frmACCS513_2.frx":09E8
               FormatStyle(5)  =   "frmACCS513_2.frx":0AC0
               FormatStyle(6)  =   "frmACCS513_2.frx":0B78
               FormatStyle(7)  =   "frmACCS513_2.frx":0C58
               ImageCount      =   0
               PrinterProperties=   "frmACCS513_2.frx":0C78
            End
            Begin EMS.SmartTextBox txtSumRvAmt 
               Height          =   315
               Index           =   1
               Left            =   9510
               TabIndex        =   24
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
               TabIndex        =   29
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
               TabIndex        =   30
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
            Begin VB.Label lblBBRemainDate 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ณ 30 ก.ค. 53"
               Height          =   195
               Index           =   1
               Left            =   3015
               TabIndex        =   76
               Top             =   1755
               Width           =   930
            End
            Begin VB.Label Label18 
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "บาท"
               Height          =   195
               Left            =   9900
               TabIndex        =   56
               Top             =   970
               Width           =   405
            End
            Begin VB.Label Label17 
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "บาท"
               Height          =   195
               Left            =   9900
               TabIndex        =   55
               Top             =   620
               Width           =   405
            End
            Begin VB.Label Label16 
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "บาท"
               Height          =   195
               Left            =   5600
               TabIndex        =   54
               Top             =   970
               Width           =   405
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
               TabIndex        =   52
               Top             =   975
               Width           =   1005
            End
            Begin VB.Label Label12 
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "จ่ายระหว่างงวด"
               Height          =   255
               Left            =   2905
               TabIndex        =   50
               Top             =   940
               Width           =   1040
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
               TabIndex        =   49
               Top             =   970
               Width           =   350
            End
            Begin VB.Label Label10 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "รวม"
               Height          =   195
               Left            =   7785
               TabIndex        =   47
               Top             =   615
               Width           =   360
            End
            Begin VB.Label Label9 
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "บาท"
               Height          =   195
               Left            =   5600
               TabIndex        =   46
               Top             =   620
               Width           =   400
            End
            Begin VB.Label Label8 
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "รับระหว่างงวด"
               Height          =   195
               Left            =   2945
               TabIndex        =   44
               Top             =   620
               Width           =   1000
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
               TabIndex        =   43
               Top             =   620
               Width           =   400
            End
            Begin VB.Label Label6 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ยอดยกมา"
               Height          =   195
               Left            =   3210
               TabIndex        =   41
               Top             =   260
               Width           =   735
            End
            Begin VB.Label Label2 
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "บาท"
               Height          =   195
               Left            =   9900
               TabIndex        =   40
               Top             =   1330
               Width           =   285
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
            Begin VB.Label Label13 
               BackColor       =   &H80000014&
               BackStyle       =   0  'Transparent
               Caption         =   "ผลต่างของเงินฝากในระบบ GFMIS กับบัญชีแยกประเภท"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   45
               TabIndex        =   38
               Top             =   1300
               Width           =   3900
            End
            Begin VB.Label Label14 
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "บาท"
               Height          =   195
               Left            =   5600
               TabIndex        =   37
               Top             =   1330
               Width           =   285
            End
            Begin VB.Label Label5 
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ยอดเงินคงเหลือใน Bank Statement"
               Height          =   195
               Left            =   300
               TabIndex        =   33
               Top             =   1755
               Width           =   2505
            End
            Begin VB.Label lblBBRemainAmt 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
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
               Left            =   3975
               TabIndex        =   32
               Top             =   1755
               Width           =   1530
            End
            Begin VB.Label Label3 
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "บาท"
               Height          =   195
               Left            =   5580
               TabIndex        =   31
               Top             =   1750
               Width           =   285
            End
            Begin VB.Label lblTotal2 
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "รวมบวกระหว่างงวด"
               Height          =   195
               Left            =   8055
               TabIndex        =   28
               Top             =   3560
               Width           =   1365
            End
            Begin VB.Label lblCheqe2 
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "รวมหักระหว่างงวด"
               Height          =   195
               Left            =   2655
               TabIndex        =   27
               Top             =   3560
               Width           =   1275
            End
            Begin VB.Label lblAmount_Plus2 
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ยอดคงเหลือบวกระหว่างงวด"
               ForeColor       =   &H00C00000&
               Height          =   195
               Left            =   7515
               TabIndex        =   26
               Top             =   3920
               Width           =   1920
            End
            Begin VB.Label lblAmount_Minus2 
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ยอดคงเหลือเมื่อหักระหว่างงวด"
               Height          =   195
               Left            =   1845
               TabIndex        =   25
               Top             =   3920
               Width           =   2100
            End
         End
         Begin VB.Frame fraDetail 
            BackColor       =   &H00C0E0FF&
            BorderStyle     =   0  'None
            Height          =   4605
            Index           =   0
            Left            =   30
            TabIndex        =   7
            Top             =   180
            Width           =   11235
            Begin EMS.SmartTextBox txtTotalRvAmt 
               Height          =   315
               Index           =   0
               Left            =   9510
               TabIndex        =   8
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
               TabIndex        =   9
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
               TabIndex        =   10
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
               TabIndex        =   11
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
               FormatStyle(1)  =   "frmACCS513_2.frx":0E50
               FormatStyle(2)  =   "frmACCS513_2.frx":0FAC
               FormatStyle(3)  =   "frmACCS513_2.frx":105C
               FormatStyle(4)  =   "frmACCS513_2.frx":1110
               FormatStyle(5)  =   "frmACCS513_2.frx":11E8
               FormatStyle(6)  =   "frmACCS513_2.frx":12A0
               FormatStyle(7)  =   "frmACCS513_2.frx":1380
               ImageCount      =   0
               PrinterProperties=   "frmACCS513_2.frx":13A0
            End
            Begin GridEX20.GridEX grdData_2 
               Height          =   1695
               Left            =   5790
               TabIndex        =   12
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
               FormatStyle(1)  =   "frmACCS513_2.frx":1578
               FormatStyle(2)  =   "frmACCS513_2.frx":16D4
               FormatStyle(3)  =   "frmACCS513_2.frx":1784
               FormatStyle(4)  =   "frmACCS513_2.frx":1838
               FormatStyle(5)  =   "frmACCS513_2.frx":1910
               FormatStyle(6)  =   "frmACCS513_2.frx":19C8
               FormatStyle(7)  =   "frmACCS513_2.frx":1AA8
               ImageCount      =   0
               PrinterProperties=   "frmACCS513_2.frx":1AC8
            End
            Begin EMS.SmartTextBox txtSumRvAmt 
               Height          =   315
               Index           =   0
               Left            =   9510
               TabIndex        =   13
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
               TabIndex        =   59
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
               TabIndex        =   60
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
               TabIndex        =   61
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
               TabIndex        =   62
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
               TabIndex        =   63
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
            Begin VB.Label lblBBRemainDate 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ณ. 30 ก.ค. 53"
               Height          =   195
               Index           =   0
               Left            =   2955
               TabIndex        =   77
               Top             =   1500
               Width           =   975
            End
            Begin VB.Label lblMoney 
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ยอดยกมา"
               Height          =   195
               Left            =   3240
               TabIndex        =   75
               Top             =   285
               Width           =   690
            End
            Begin VB.Label lblUnit_1 
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "บาท"
               Height          =   195
               Left            =   5600
               TabIndex        =   74
               Top             =   240
               Width           =   285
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
               TabIndex        =   73
               Top             =   645
               Width           =   330
            End
            Begin VB.Label lblReceipt 
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "รับระหว่างงวด"
               Height          =   195
               Left            =   2955
               TabIndex        =   72
               Top             =   645
               Width           =   975
            End
            Begin VB.Label txtUnit_2 
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "บาท"
               Height          =   195
               Left            =   5600
               TabIndex        =   71
               Top             =   600
               Width           =   285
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
               TabIndex        =   70
               Top             =   1005
               Width           =   225
            End
            Begin VB.Label lblPayment 
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "จ่ายระหว่างงวด"
               Height          =   195
               Left            =   2880
               TabIndex        =   69
               Top             =   1005
               Width           =   1050
            End
            Begin VB.Label lblUnit_3 
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "บาท"
               Height          =   195
               Left            =   5600
               TabIndex        =   68
               Top             =   960
               Width           =   285
            End
            Begin VB.Label lblSum 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "รวม"
               Height          =   195
               Left            =   7785
               TabIndex        =   67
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
               TabIndex        =   66
               Top             =   1005
               Width           =   930
            End
            Begin VB.Label lblUnit_4 
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "บาท"
               Height          =   195
               Left            =   9900
               TabIndex        =   65
               Top             =   645
               Width           =   285
            End
            Begin VB.Label lblUnit_5 
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "บาท"
               Height          =   195
               Left            =   9900
               TabIndex        =   64
               Top             =   1005
               Width           =   285
            End
            Begin VB.Label lbl_1 
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ยอดเงินคงเหลือใน Bank Statement"
               Height          =   195
               Left            =   270
               TabIndex        =   36
               Top             =   1500
               Width           =   2505
            End
            Begin VB.Label lblBBRemainAmt 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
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
               Left            =   4125
               TabIndex        =   35
               Top             =   1500
               Width           =   1380
            End
            Begin VB.Label lblUnit_6 
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "บาท"
               Height          =   195
               Left            =   5580
               TabIndex        =   34
               Top             =   1500
               Width           =   285
            End
            Begin VB.Label lblAmount_Minus1 
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ยอดคงเหลือเมื่อหักเช็คที่ยังไม่ขึ้นเงิน"
               Height          =   195
               Left            =   1350
               TabIndex        =   17
               Top             =   4080
               Width           =   2565
            End
            Begin VB.Label lblAmount_Plus1 
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ยอดคงเหลือเมื่อบวกเงินฝากระหว่างทาง"
               ForeColor       =   &H00C00000&
               Height          =   195
               Left            =   6705
               TabIndex        =   16
               Top             =   4080
               Width           =   2730
            End
            Begin VB.Label lblCheqe1 
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "รวมเช็คที่ยังไม่ขึ้นเงิน"
               Height          =   195
               Left            =   2385
               TabIndex        =   15
               Top             =   3720
               Width           =   1530
            End
            Begin VB.Label lblTotal1 
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "รวมเงินฝากระหว่างทาง"
               Height          =   195
               Left            =   7845
               TabIndex        =   14
               Top             =   3720
               Width           =   1605
            End
         End
      End
      Begin VB.Label lblAccountName 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "บัญชีธนาคาร"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   705
         TabIndex        =   6
         Top             =   780
         Width           =   900
      End
      Begin VB.Label lblDivision 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "หน่วยงาน"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   910
         TabIndex        =   4
         Top             =   420
         Width           =   690
      End
   End
End
Attribute VB_Name = "frmACCS513_2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmACCS513_2"
Private Const SCREEN_ID = "ACCS513_2"
Private Const TITLE_NAME = "งบเปรียบเทียบยอดบัญชีเงินฝาก"

Private mLock As clsLockUI
Private mCGridEX_1 As CGridEX, mCGridEX_2 As CGridEX, mCGridEX_3 As CGridEX, mCGridEX_4 As CGridEX
Private mCArray_1 As CgrdArray, mCArray_2 As CgrdArray, mCArray_3 As CgrdArray, mCArray_4 As CgrdArray
Private mCArray_BookBank As CgrdArray
Private bFromLoad As Boolean

Private Enum col
   DATA_DESC = 0
   MONEY_AMT
   count
End Enum

Private mBBName As String

Private mBudgetYear As String
Private mTbMMMonth As String
Private mTbMMYear  As String
Private mBookBankId  As String
Private mBookBankType  As String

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

Public Property Let BOOK_BANK_ID(val As String)
   mBookBankId = val
End Property

Public Property Let BOOK_BANK_TYPE(val As String)
   mBookBankType = val
End Property
'================================ Sub Program ================================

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
   Dim m_TotalWidth As Long

   Set mCGridEX_1 = New CGridEX
   Set mCGridEX_2 = New CGridEX
   Set mCGridEX_3 = New CGridEX
   Set mCGridEX_4 = New CGridEX
   
   Set mCArray_1 = New CgrdArray
   Set mCArray_2 = New CgrdArray
   Set mCArray_3 = New CgrdArray
   Set mCArray_4 = New CgrdArray

   Call Grid_Init_Default(grdData_1, False, True, True)
   Call Grid_Init_Default(grdData_2, False, True, True)
   Call Grid_Init_Default(grdData_3, False, True, True)
   Call Grid_Init_Default(grdData_4, False, True, True)
   
   Call AddGridColumn(m_GXColumns_1, m_ColCount_1, jgexText, jgexEditNone, "เช็คที่ยังไม่ขึ้นเงิน", 13, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns_1, m_ColCount_1, jgexText, jgexEditNone, "เป็นเงิน", 5, jgexAlignRight)
   
   Call AddGridColumn(m_GXColumns_2, m_ColCount_2, jgexText, jgexEditNone, "เงินฝากระหว่างทาง", 13, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns_2, m_ColCount_2, jgexText, jgexEditNone, "เป็นเงิน", 5, jgexAlignRight)
   
   Call AddGridColumn(m_GXColumns_3, m_ColCount_3, jgexText, jgexEditNone, "หักระหว่างงวด", 13, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns_3, m_ColCount_3, jgexText, jgexEditNone, "เป็นเงิน", 5, jgexAlignRight)
   
   Call AddGridColumn(m_GXColumns_4, m_ColCount_4, jgexText, jgexEditNone, "บวกระหว่างงวด", 13, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns_4, m_ColCount_4, jgexText, jgexEditNone, "เป็นเงิน", 5, jgexAlignRight)
   
   m_TotalWidth = 18
   Call CrateGrid(grdData_1, m_GXColumns_1, m_TotalWidth, 300)
   Call CrateGrid(grdData_2, m_GXColumns_2, m_TotalWidth, 300)
   Call CrateGrid(grdData_3, m_GXColumns_3, m_TotalWidth, 300)
   Call CrateGrid(grdData_4, m_GXColumns_4, m_TotalWidth, 300)
   
   Call mCArray_1.init(2)
   Call mCArray_2.init(2)
   Call mCArray_3.init(2)
   Call mCArray_4.init(2)
   
   Call mCGridEX_1.InitObject(grdData_1, mCArray_1, , False)
   Call mCGridEX_2.InitObject(grdData_2, mCArray_2, , False)
   Call mCGridEX_3.InitObject(grdData_3, mCArray_3, , False)
   Call mCGridEX_4.InitObject(grdData_4, mCArray_4, , False)

   mCGridEX_1.AutoSortColumn = False
   mCGridEX_1.NotColumnResize = True
   
   mCGridEX_2.AutoSortColumn = False
   mCGridEX_2.NotColumnResize = True
   
   mCGridEX_3.AutoSortColumn = False
   mCGridEX_3.NotColumnResize = True
   
   mCGridEX_4.AutoSortColumn = False
   mCGridEX_4.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

'=================================== Event ==================================
Private Sub SET_UI()
On Error GoTo ErrHandle
   Dim i As Long
   txtOrgCode.Text = Format_Org(gUser.ORG_FULLCODE)
   txtOrgName.Text = gUser.ORG_NAME
   For i = 0 To 1
      fraDetail(i).Left = 30
      fraDetail(i).Top = 180
      fraDetail(i).Width = fraMain.Width - (30 * 2)
      fraDetail(i).Height = fraMain.Height - (180 * 2)
      fraDetail(i).Visible = False
      fraDetail(i).BackColor = COLOR_TAB_PANEL
   Next i
   fraMain.BackColor = COLOR_TAB_PANEL
   
   Call LoadCboBookBank(cboBookBank, mCArray_BookBank, "C", , False, , , mTbMMMonth, mTbMMYear)
   cboBookBank.listindex = FindBBName
   Call ChkBBType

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

Private Sub cmdPrintEF15_Click()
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
   Call clsRep.AddParam(gUser.ORG_ID, "ORG_ID")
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
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrintEF15_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Set mCGridEX_1 = New CGridEX
   Set mCGridEX_2 = New CGridEX
   Set mCGridEX_3 = New CGridEX
   Set mCGridEX_4 = New CGridEX
   
   Set mCArray_1 = New CgrdArray
   Set mCArray_2 = New CgrdArray
   Set mCArray_3 = New CgrdArray
   Set mCArray_4 = New CgrdArray
   
   Me.tag = SCREEN_ID
   Call InitForm_Style(Me, True, True)
   Call initGrid
   Call SET_UI
   Call GetData
   
   bFromLoad = True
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

'=================================== Button ===================================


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
Dim exAmt As Double
Dim rvAmt As Double
Dim strExAmt As String
Dim dblBbRemainAmt As Double

   pSASD = gSaSc.SASDAlloc
   
   mCArray_1.Clear
   mCArray_2.Clear
   mCArray_3.Clear
   mCArray_4.Clear
   
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A5_LstCompareBBRemainD", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode, , , False) Then
      Call ClearField
      txtOrgCode.Text = Format_Org(gUser.ORG_FULLCODE)
      txtOrgName.Text = gUser.ORG_NAME
      GoTo BEFORE_EXIT
   End If
   Index = GenIndex

   txtOrgCode.Text = Format_Org(IIf(gSaSc.SASDGetValue(rcode, "ORG_FULLCODE") = "", gUser.ORG_FULLCODE, gSaSc.SASDGetValue(rcode, "ORG_FULLCODE")))
   txtOrgName.Text = IIf(gSaSc.SASDGetValue(rcode, "ORG_NAME") = "", gUser.ORG_NAME, gSaSc.SASDGetValue(rcode, "ORG_NAME"))
   txtBBRemainAmtBr(Index).Text = Format_Money(gSaSc.SASDGetValue(rcode, "BB_REMAIN_AMT_BE"))
   txtExTransAmy(Index).Text = Format_Money(gSaSc.SASDGetValue(rcode, "RV_TRANS_AMT"))
   txtTotalEx(Index).Text = Format_Money(gSaSc.SASDGetValue(rcode, "TOTAL_RV"))
   txtRvTransAmt(Index).Text = Format_Money(gSaSc.SASDGetValue(rcode, "EX_TRANS_AMT"))
   txtTotalAmt(Index).Text = Format_Money(gSaSc.SASDGetValue(rcode, "TOTAL_AMT"))
   lblBBRemainAmt(Index).Caption = Format_Money(gSaSc.SASDGetValue(rcode, "BB_REMAIN_AMT"))
   
   dblBbRemainAmt = val(Unformat_Money(lblBBRemainAmt(Index).Caption))
   
   lblBBRemainDate(Index).Caption = "ณ " & ThaiShortDate(gSaSc.SASDGetValue(rcode, "BB_REMAIN_DATE"))
   lblBBRemainAmt(Index).tag = Format_Money(gSaSc.SASDGetValue(rcode, "BB_REMAIN_ID"))
'   txtSumExAmt(Index).Text = Format_Money(gSaSc.SASDGetValue(rcode, "SUM_EX_AMT"))
'   txtSumRvAmt(Index).Text = Format_Money(gSaSc.SASDGetValue(rcode, "SUM_RV_AMT"))

'   txtTotalRvAmt(Index).Text = Format_Money(gSaSc.SASDGetValue(rcode, "TOTAL_RV_AMT"))
   txtDifGFMISAmt(1).Text = Format_Money(gSaSc.SASDGetValue(rcode, "DIF_GFMIS_AMT"))
   txtTotalGFIMS(1).Text = Format_Money(gSaSc.SASDGetValue(rcode, "TOTAL_GFMIS"))
   exAmt = 0
   RowCount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))
   Set cls = New clsPipeData
   Call cls.init(gSaSc, RowPipe, RowCount, col.count, rcode)
   For i = 0 To RowCount - 1
      ReDim pData(col.count)
      Call cls.SetValue(i, "RECORD")
      pData(col.DATA_DESC) = cls.GetValue(i)
      
      strExAmt = cls.GetValue(i)
      exAmt = exAmt + val(strExAmt)
      pData(col.MONEY_AMT) = Format_Money(strExAmt)
      
      mCArray_1.Add pData
      mCArray_3.Add pData
   Next i
   txtSumExAmt(Index).Text = Format_Money(CStr(exAmt))
   txtTotalExAmt(Index).Text = Format_Money(CStr(dblBbRemainAmt - exAmt))
   
   rvAmt = 0
   RowCount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT_2"))
   Set cls = New clsPipeData
   Call cls.init(gSaSc, RowPipe, RowCount, col.count, rcode)
   For i = 0 To RowCount - 1
      ReDim pData(col.count)
      Call cls.SetValue(i, "RECORD_2")
      pData(col.DATA_DESC) = cls.GetValue(i)
      strExAmt = cls.GetValue(i)
      rvAmt = rvAmt + val(strExAmt)
      pData(col.MONEY_AMT) = Format_Money(strExAmt)
      mCArray_2.Add pData
      mCArray_4.Add pData
   Next i
   
   txtSumRvAmt(Index).Text = Format_Money(CStr(rvAmt))
   txtTotalRvAmt(Index).Text = Format_Money(CStr(dblBbRemainAmt - exAmt + rvAmt))
   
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
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TB_MM_MONTH", mTbMMMonth) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TB_MM_YYYY", mTbMMYear) Then GoTo BEFORE_EXIT
   If mBookBankId <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "BOOK_BANK_ID", mBookBankId) Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSaSc, pSASD, "BOOK_BANK_ID", mCArray_BookBank(row, COL_BOOK_BANK.BOOK_BANK_ID)) Then GoTo BEFORE_EXIT
   End If
   
   If mBookBankType <> "" Then
        If Not SASDAddVar(gSaSc, pSASD, "BOOK_BANK_TYPE", mBookBankType) Then GoTo BEFORE_EXIT
   Else
        If Not SASDAddVar(gSaSc, pSASD, "BOOK_BANK_TYPE", mCArray_BookBank(row, COL_BOOK_BANK.BOOK_BANK_TYPE)) Then GoTo BEFORE_EXIT
   End If

   AddVar = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVar")
   Err.Raise gErrhandler.LastErrNo, "AddVar", gErrhandler.LastErrMsg
End Function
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
