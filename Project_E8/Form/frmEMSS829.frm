VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmEMSS829 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "รายงาน"
   ClientHeight    =   3945
   ClientLeft      =   105
   ClientTop       =   675
   ClientWidth     =   6120
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3945
   ScaleWidth      =   6120
   StartUpPosition =   2  'CenterScreen
   Begin MSComDlg.CommonDialog cdlToFile 
      Left            =   2205
      Top             =   3420
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการออกรายงาน"
      Height          =   3300
      Left            =   90
      TabIndex        =   2
      Top             =   45
      Width           =   5955
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00FF0000&
         Height          =   690
         Left            =   90
         TabIndex        =   19
         Top             =   2520
         Width           =   5685
         Begin VB.CheckBox chkToFile 
            BackColor       =   &H00FFFFFF&
            Caption         =   "นำลง File :"
            Height          =   285
            Left            =   180
            TabIndex        =   21
            Top             =   270
            Width           =   1095
         End
         Begin VB.CommandButton cmdToFile 
            Caption         =   "..."
            Enabled         =   0   'False
            Height          =   375
            Left            =   5040
            TabIndex        =   20
            Top             =   180
            Width           =   375
         End
         Begin EMS.SmartTextBox txtToFile 
            Height          =   300
            Left            =   1350
            TabIndex        =   22
            Top             =   225
            Width           =   3660
            _extentx        =   1217
            _extenty        =   529
            borderstyle     =   0
            bordercolor     =   0
            enabled         =   0
            maxlength       =   0
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   ""
            textfont        =   "frmEMSS829.frx":0000
            textfont        =   "frmEMSS829.frx":002C
         End
      End
      Begin VB.CheckBox Check1 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ทุกแขวงในสำนักฯ"
         Height          =   285
         Left            =   1620
         TabIndex        =   14
         Top             =   1890
         Width           =   2310
      End
      Begin VB.CommandButton cmdFind 
         Caption         =   "..."
         Height          =   375
         Index           =   2
         Left            =   2340
         TabIndex        =   7
         Top             =   1485
         Width           =   375
      End
      Begin VB.CommandButton cmdFind 
         Caption         =   "..."
         Height          =   375
         Index           =   3
         Left            =   2340
         TabIndex        =   6
         Top             =   2160
         Width           =   375
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "หน่วยงาน"
         ForeColor       =   &H00FF0000&
         Height          =   690
         Left            =   1620
         TabIndex        =   3
         Top             =   720
         Width           =   3705
         Begin VB.OptionButton Option2 
            BackColor       =   &H00FFFFFF&
            Caption         =   "แขวงการทาง"
            Height          =   285
            Left            =   2340
            TabIndex        =   5
            Top             =   225
            Width           =   1320
         End
         Begin VB.OptionButton Option1 
            BackColor       =   &H00FFFFFF&
            Caption         =   "สำนักทางหลวง"
            Height          =   285
            Left            =   225
            TabIndex        =   4
            Top             =   225
            Value           =   -1  'True
            Width           =   1500
         End
      End
      Begin EMS.SmartTextBox SmartTextBox13 
         Height          =   300
         Left            =   1620
         TabIndex        =   8
         Top             =   1530
         Width           =   690
         _extentx        =   1217
         _extenty        =   529
         borderstyle     =   0
         bordercolor     =   0
         maxlength       =   0
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         textfont        =   "frmEMSS829.frx":0058
         textfont        =   "frmEMSS829.frx":0084
         alignment       =   2
         alignment       =   2
      End
      Begin EMS.SmartTextBox SmartTextBox1 
         Height          =   300
         Left            =   2745
         TabIndex        =   9
         Top             =   1530
         Width           =   2985
         _extentx        =   7091
         _extenty        =   529
         backcolor       =   14737632
         borderstyle     =   0
         bordercolor     =   0
         maxlength       =   0
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         textfont        =   "frmEMSS829.frx":00B0
         textfont        =   "frmEMSS829.frx":00DC
         alignment       =   2
         alignment       =   2
      End
      Begin EMS.SmartTextBox SmartTextBox3 
         Height          =   300
         Left            =   1620
         TabIndex        =   10
         Top             =   2205
         Width           =   690
         _extentx        =   1217
         _extenty        =   529
         borderstyle     =   0
         bordercolor     =   0
         maxlength       =   0
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         textfont        =   "frmEMSS829.frx":0108
         textfont        =   "frmEMSS829.frx":0134
         alignment       =   2
         alignment       =   2
      End
      Begin EMS.SmartTextBox SmartTextBox4 
         Height          =   300
         Left            =   2745
         TabIndex        =   11
         Top             =   2205
         Width           =   2985
         _extentx        =   7091
         _extenty        =   529
         backcolor       =   14737632
         borderstyle     =   0
         bordercolor     =   0
         maxlength       =   0
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         textfont        =   "frmEMSS829.frx":0160
         textfont        =   "frmEMSS829.frx":018C
         alignment       =   2
         alignment       =   2
      End
      Begin EMS.SmartTextBox SmartTextBox2 
         Height          =   300
         Left            =   1665
         TabIndex        =   15
         Top             =   270
         Width           =   735
         _extentx        =   1296
         _extenty        =   529
         borderstyle     =   0
         bordercolor     =   0
         maxlength       =   0
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         textfont        =   "frmEMSS829.frx":01B8
         textfont        =   "frmEMSS829.frx":01E4
         alignment       =   2
         alignment       =   2
      End
      Begin EMS.SmartTextBox SmartTextBox5 
         Height          =   300
         Left            =   4185
         TabIndex        =   16
         Top             =   270
         Width           =   690
         _extentx        =   1217
         _extenty        =   529
         borderstyle     =   0
         bordercolor     =   0
         maxlength       =   0
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         textfont        =   "frmEMSS829.frx":0210
         textfont        =   "frmEMSS829.frx":023C
         alignment       =   2
         alignment       =   2
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ครั้งที่ :  "
         ForeColor       =   &H00FF0000&
         Height          =   330
         Index           =   1
         Left            =   2565
         TabIndex        =   18
         Top             =   315
         Width           =   1500
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ประจำปีงบประมาณ :  "
         ForeColor       =   &H00FF0000&
         Height          =   330
         Index           =   0
         Left            =   135
         TabIndex        =   17
         Top             =   315
         Width           =   1500
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "สำนักทางหลวง : "
         ForeColor       =   &H00000000&
         Height          =   330
         Left            =   225
         TabIndex        =   13
         Top             =   1575
         Width           =   1320
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "แขวงการทาง : "
         ForeColor       =   &H00000000&
         Height          =   330
         Left            =   0
         TabIndex        =   12
         Top             =   2250
         Width           =   1545
      End
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   225
      TabIndex        =   1
      Top             =   3465
      Width           =   1230
   End
   Begin VB.CommandButton cmdEnd 
      Caption         =   "ออก"
      Height          =   375
      Left            =   4440
      TabIndex        =   0
      Top             =   3465
      Width           =   1230
   End
End
Attribute VB_Name = "frmEMSS829"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS829"
Private Const SCREEN_ID = "EMSS829"
Private Const TITLE_NAME = "รายงานเครื่องจักรฯเสนออนุมัติ"

Private Sub Check2_Click()
   
End Sub

Private Sub chkFile_Click()
End Sub

Private Sub chkToFile_Click()
   If chkToFile.Value Then
      txtToFile.Text = "C:/temp/EMSR806.txt": cmdToFile.Enabled = True: txtToFile.Enabled = False
   Else
      txtToFile.Text = "": cmdToFile.Enabled = True: txtToFile.Enabled = False
   End If

End Sub

Private Sub cmdChoose_Click()
   Unload Me
End Sub

Private Sub cmdEnd_Click()
   Unload frmEMSS829
End Sub

Private Sub cmdToFile_Click()
   cdlToFile.ShowSave
   txtToFile.Text = cdlToFile.FileName
End Sub

Private Sub Form_Activate()
   frmEMSS829.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
End Sub

Private Sub Form_Load()
'   frmMain.lblScreenName.Caption = TITLE_NAME
'   cmdDate.Picture = LoadResPicture("CALENDAR", 0) 'ใส่รูปให้ปฏิทิน
   
End Sub

Private Sub cmdAdd_Click()
'   Call SetButton(Add, frmEMSS829)
End Sub

Private Sub cmdCancel_Click()
'   Call SetButton(Initial, frmEMSS829)
End Sub

Private Sub cmdEdit_Click()
'   Call SetButton(Edit, frmEMSS829)
End Sub

Private Sub cmdExit_Click()
  Unload Me
End Sub

