VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmEMSS811 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "รายงานผลการอนุมัติ"
   ClientHeight    =   3945
   ClientLeft      =   105
   ClientTop       =   1905
   ClientWidth     =   6045
   LinkTopic       =   "Form3"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3945
   ScaleWidth      =   6045
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdEnd 
      Caption         =   "ออก"
      Height          =   375
      Left            =   4440
      TabIndex        =   9
      Top             =   3465
      Width           =   1230
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   225
      TabIndex        =   10
      Top             =   3465
      Width           =   1230
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการออกรายงาน"
      Height          =   3345
      Left            =   0
      TabIndex        =   5
      Top             =   45
      Width           =   5955
      Begin EMS.SmartTextBox SmartTextBox2 
         Height          =   315
         Left            =   1575
         TabIndex        =   23
         Top             =   270
         Width           =   915
         _extentx        =   1614
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         textfont        =   "frmEMSS811.frx":0000
         textfont        =   "frmEMSS811.frx":002C
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "หน่วยงาน"
         ForeColor       =   &H00FF0000&
         Height          =   555
         Left            =   1530
         TabIndex        =   16
         Top             =   585
         Width           =   3705
         Begin VB.OptionButton Option1 
            BackColor       =   &H00FFFFFF&
            Caption         =   "สำนักทางหลวง"
            Height          =   285
            Left            =   450
            TabIndex        =   18
            Top             =   225
            Value           =   -1  'True
            Width           =   1500
         End
         Begin VB.OptionButton Option2 
            BackColor       =   &H00FFFFFF&
            Caption         =   "แขวงการทาง"
            Height          =   285
            Left            =   2205
            TabIndex        =   17
            Top             =   225
            Width           =   1320
         End
      End
      Begin VB.CommandButton cmdFind 
         Caption         =   "..."
         Height          =   375
         Index           =   3
         Left            =   2340
         TabIndex        =   15
         Top             =   1800
         Width           =   375
      End
      Begin VB.CommandButton cmdFind 
         Caption         =   "..."
         Height          =   375
         Index           =   2
         Left            =   2340
         TabIndex        =   14
         Top             =   1125
         Width           =   375
      End
      Begin VB.CheckBox Check1 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ทุกแขวงในสำนักฯ"
         Height          =   285
         Left            =   1620
         TabIndex        =   13
         Top             =   1485
         Width           =   2310
      End
      Begin VB.ComboBox Combo2 
         Height          =   315
         ItemData        =   "frmEMSS811.frx":0058
         Left            =   1530
         List            =   "frmEMSS811.frx":0065
         TabIndex        =   11
         Top             =   2250
         Width           =   4020
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00FF0000&
         Height          =   690
         Left            =   90
         TabIndex        =   6
         Top             =   2565
         Width           =   5685
         Begin EMS.SmartTextBox txtToFile 
            Height          =   315
            Left            =   1350
            TabIndex        =   20
            Top             =   225
            Width           =   3660
            _extentx        =   6456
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
            textfont        =   "frmEMSS811.frx":00EA
            textfont        =   "frmEMSS811.frx":0116
         End
         Begin VB.CommandButton cmdToFile 
            Caption         =   "..."
            Enabled         =   0   'False
            Height          =   375
            Left            =   5040
            TabIndex        =   8
            Top             =   180
            Width           =   375
         End
         Begin VB.CheckBox chkToFile 
            BackColor       =   &H00FFFFFF&
            Caption         =   "นำลง File :"
            Height          =   285
            Left            =   180
            TabIndex        =   7
            Top             =   270
            Width           =   1095
         End
      End
      Begin EMS.SmartTextBox SmartTextBox3 
         Height          =   315
         Left            =   4050
         TabIndex        =   25
         Top             =   270
         Width           =   915
         _extentx        =   1614
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         textfont        =   "frmEMSS811.frx":0142
         textfont        =   "frmEMSS811.frx":016E
      End
      Begin EMS.SmartTextBox SmartTextBox4 
         Height          =   315
         Left            =   1530
         TabIndex        =   26
         Top             =   1170
         Width           =   915
         _extentx        =   1614
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         textfont        =   "frmEMSS811.frx":019A
         textfont        =   "frmEMSS811.frx":01C6
      End
      Begin EMS.SmartTextBox SmartTextBox5 
         Height          =   315
         Left            =   1530
         TabIndex        =   27
         Top             =   1845
         Width           =   915
         _extentx        =   1614
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         textfont        =   "frmEMSS811.frx":01F2
         textfont        =   "frmEMSS811.frx":021E
      End
      Begin EMS.SmartTextBox SmartTextBox6 
         Height          =   315
         Left            =   2745
         TabIndex        =   28
         Top             =   1170
         Width           =   2805
         _extentx        =   4948
         _extenty        =   556
         backcolor       =   14737632
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         textfont        =   "frmEMSS811.frx":024A
         textfont        =   "frmEMSS811.frx":0276
      End
      Begin EMS.SmartTextBox SmartTextBox7 
         Height          =   315
         Left            =   2745
         TabIndex        =   29
         Top             =   1845
         Width           =   2805
         _extentx        =   4948
         _extenty        =   556
         backcolor       =   14737632
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         textfont        =   "frmEMSS811.frx":02A2
         textfont        =   "frmEMSS811.frx":02CE
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "แขวงการทาง : "
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   90
         TabIndex        =   19
         Top             =   1890
         Width           =   1365
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "สำนักทางหลวง : "
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   90
         TabIndex        =   21
         Top             =   1215
         Width           =   1365
      End
      Begin VB.Label Label3 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ครั้งที่ : "
         ForeColor       =   &H00FF0000&
         Height          =   285
         Left            =   3510
         TabIndex        =   24
         Top             =   315
         Width           =   645
      End
      Begin VB.Label Label2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ประจำปีงบประมาณ : "
         ForeColor       =   &H00FF0000&
         Height          =   285
         Left            =   90
         TabIndex        =   22
         Top             =   315
         Width           =   1545
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ประเภทการอนุมัติ : "
         ForeColor       =   &H00FF0000&
         Height          =   330
         Index           =   3
         Left            =   -990
         TabIndex        =   12
         Top             =   2295
         Width           =   2400
      End
   End
   Begin VB.PictureBox picstatus 
      Appearance      =   0  'Flat
      BackColor       =   &H00D37F53&
      BorderStyle     =   0  'None
      ForeColor       =   &H00000000&
      Height          =   405
      Left            =   0
      ScaleHeight     =   405
      ScaleWidth      =   12015
      TabIndex        =   0
      Top             =   8280
      Width           =   12015
      Begin VB.PictureBox txtStaUser 
         BackColor       =   &H000000FF&
         Height          =   1000
         Left            =   0
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   4
         Top             =   0
         Width           =   1000
      End
      Begin VB.PictureBox txtDateTime 
         BackColor       =   &H000000FF&
         Height          =   1000
         Left            =   0
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   3
         Top             =   0
         Width           =   1000
      End
      Begin VB.PictureBox txtStaScreenNo 
         BackColor       =   &H000000FF&
         Height          =   1000
         Left            =   0
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   2
         Top             =   0
         Width           =   1000
      End
      Begin VB.PictureBox txtStaVersion 
         BackColor       =   &H000000FF&
         Height          =   1000
         Left            =   0
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   1
         Top             =   0
         Width           =   1000
      End
   End
   Begin MSComDlg.CommonDialog cdlToFile 
      Left            =   2115
      Top             =   3420
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
End
Attribute VB_Name = "frmEMSS811"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS811"
Private Const SCREEN_ID = "EMSS811"
Private Const TITLE_NAME = "รายงานผลการอนุมัติ"

Dim mavarData() As Variant
Dim mRowCount As Long



Private Sub cmdExit_Click()
   Unload frmEMSS811
   Set frmEMSS811 = Nothing
End Sub

Private Sub chkToFile_Click()
   If chkToFile.Value Then
      txtToFile.Text = "C:/temp/EMSR812.txt": cmdToFile.Enabled = True: txtToFile.Enabled = False
   Else
      txtToFile.Text = "": cmdToFile.Enabled = True: txtToFile.Enabled = False
   End If
End Sub

Private Sub cmdChoose_Click()
   Unload Me
End Sub

Private Sub cmdEnd_Click()
   Unload Me
End Sub

Private Sub cmdToFile_Click()
   cdlToFile.ShowSave
   txtToFile.Text = cdlToFile.FileName
End Sub

Private Sub Form_Activate()
   frmEMSS811.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
End Sub

