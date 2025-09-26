VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS362 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7395
   ClientLeft      =   1035
   ClientTop       =   1785
   ClientWidth     =   11790
   LinkTopic       =   "Form1"
   ScaleHeight     =   7395
   ScaleWidth      =   11790
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4440
      TabIndex        =   11
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   8820
      TabIndex        =   13
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   7440
      TabIndex        =   12
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   3060
      TabIndex        =   10
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1680
      TabIndex        =   9
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   300
      TabIndex        =   8
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10200
      TabIndex        =   14
      Top             =   6720
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6615
      Left            =   240
      TabIndex        =   15
      Top             =   45
      Width           =   11295
      Begin VB.Frame Frame6 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   315
         Left            =   900
         TabIndex        =   36
         Top             =   6240
         Width           =   9675
         Begin EMS.SmartTextBox SmartTextBox8 
            Height          =   315
            Index           =   0
            Left            =   660
            TabIndex        =   37
            Top             =   60
            Width           =   1995
            _extentx        =   3519
            _extenty        =   556
            backcolor       =   14737632
            borderwidth     =   0
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            locked          =   -1
            maxlength       =   0
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   ""
            textfont        =   "frmEMSS362.frx":0000
            textfont        =   "frmEMSS362.frx":002C
         End
         Begin EMS.SmartTextBox SmartTextBox40 
            Height          =   315
            Left            =   3360
            TabIndex        =   38
            Top             =   60
            Width           =   1215
            _extentx        =   2143
            _extenty        =   556
            backcolor       =   14737632
            borderwidth     =   0
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            locked          =   -1
            maxlength       =   0
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   ""
            textfont        =   "frmEMSS362.frx":0058
            textfont        =   "frmEMSS362.frx":0084
         End
         Begin EMS.SmartTextBox SmartTextBox41 
            Height          =   315
            Left            =   5460
            TabIndex        =   39
            Top             =   60
            Width           =   1995
            _extentx        =   3519
            _extenty        =   556
            backcolor       =   14737632
            borderwidth     =   0
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            locked          =   -1
            maxlength       =   0
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   ""
            textfont        =   "frmEMSS362.frx":00B0
            textfont        =   "frmEMSS362.frx":00DC
         End
         Begin EMS.SmartTextBox SmartTextBox42 
            Height          =   315
            Left            =   8520
            TabIndex        =   40
            Top             =   60
            Width           =   1155
            _extentx        =   2037
            _extenty        =   556
            backcolor       =   14737632
            borderwidth     =   0
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            locked          =   -1
            maxlength       =   0
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   ""
            textfont        =   "frmEMSS362.frx":0108
            textfont        =   "frmEMSS362.frx":0134
         End
         Begin VB.Label Label38 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   255
            Left            =   4740
            TabIndex        =   44
            Top             =   60
            Width           =   735
         End
         Begin VB.Label Label35 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   7560
            TabIndex        =   43
            Top             =   60
            Width           =   915
         End
         Begin VB.Label Label48 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2700
            TabIndex        =   42
            Top             =   60
            Width           =   855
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
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "รายละเอียดเครื่องจักรกล"
         Height          =   2115
         Left            =   780
         TabIndex        =   24
         Top             =   3360
         Width           =   9915
         Begin EMS.SmartTextBox SmartTextBox3 
            Height          =   315
            Left            =   1920
            TabIndex        =   25
            Top             =   420
            Width           =   1155
            _extentx        =   2037
            _extenty        =   556
            backcolor       =   14737632
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            locked          =   -1
            maxlength       =   0
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   ""
            textfont        =   "frmEMSS362.frx":0160
            textfont        =   "frmEMSS362.frx":018C
         End
         Begin EMS.SmartTextBox SmartTextBox4 
            Height          =   315
            Left            =   3120
            TabIndex        =   26
            Top             =   420
            Width           =   6735
            _extentx        =   11880
            _extenty        =   556
            backcolor       =   14737632
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            locked          =   -1
            maxlength       =   0
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   ""
            textfont        =   "frmEMSS362.frx":01B8
            textfont        =   "frmEMSS362.frx":01E4
         End
         Begin EMS.SmartTextBox SmartTextBox5 
            Height          =   315
            Left            =   1920
            TabIndex        =   27
            Top             =   780
            Width           =   1155
            _extentx        =   2037
            _extenty        =   556
            backcolor       =   14737632
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            locked          =   -1
            maxlength       =   0
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   ""
            textfont        =   "frmEMSS362.frx":0210
            textfont        =   "frmEMSS362.frx":023C
         End
         Begin EMS.SmartTextBox SmartTextBox6 
            Height          =   315
            Left            =   3120
            TabIndex        =   28
            Top             =   780
            Width           =   6735
            _extentx        =   11880
            _extenty        =   556
            backcolor       =   14737632
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            locked          =   -1
            maxlength       =   0
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   ""
            textfont        =   "frmEMSS362.frx":0268
            textfont        =   "frmEMSS362.frx":0294
         End
         Begin EMS.SmartTextBox SmartTextBox7 
            Height          =   315
            Left            =   1920
            TabIndex        =   29
            Top             =   1500
            Width           =   7935
            _extentx        =   13996
            _extenty        =   556
            backcolor       =   14737632
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            locked          =   -1
            maxlength       =   0
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   ""
            textfont        =   "frmEMSS362.frx":02C0
            textfont        =   "frmEMSS362.frx":02EC
         End
         Begin EMS.SmartTextBox txtLocation_id 
            Height          =   315
            Index           =   1
            Left            =   1920
            TabIndex        =   30
            Top             =   1140
            Width           =   1155
            _extentx        =   2037
            _extenty        =   556
            backcolor       =   14737632
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            locked          =   -1
            maxlength       =   0
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   ""
            textfont        =   "frmEMSS362.frx":0318
            textfont        =   "frmEMSS362.frx":0344
         End
         Begin EMS.SmartTextBox txtLocation_name 
            Height          =   315
            Index           =   1
            Left            =   3120
            TabIndex        =   31
            Top             =   1140
            Width           =   6735
            _extentx        =   11880
            _extenty        =   556
            backcolor       =   14737632
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            locked          =   -1
            maxlength       =   0
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   ""
            textfont        =   "frmEMSS362.frx":0370
            textfont        =   "frmEMSS362.frx":039C
         End
         Begin VB.Label Label3 
            BackColor       =   &H00FFFFFF&
            Caption         =   "รหัสเครื่องจักรกล"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   480
            TabIndex        =   35
            Top             =   420
            Width           =   1335
         End
         Begin VB.Label Label4 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ยี่ห้อเครื่องจักรกล"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   480
            TabIndex        =   34
            Top             =   780
            Width           =   1335
         End
         Begin VB.Label Label5 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ทะเบียนเครื่องจักรกล"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   240
            TabIndex        =   33
            Top             =   1500
            Width           =   1515
         End
         Begin VB.Label Label7 
            BackColor       =   &H00FFFFFF&
            Caption         =   "สมรรถนะเครื่องจักรกล"
            ForeColor       =   &H00000000&
            Height          =   255
            Index           =   0
            Left            =   120
            TabIndex        =   32
            Top             =   1140
            Width           =   1635
         End
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         Caption         =   "โอนย้ายศูนย์เครื่องจักรกล"
         Height          =   1980
         Left            =   840
         TabIndex        =   20
         Top             =   1260
         Width           =   9915
         Begin EMS.SmartTextBox txtLocation_id 
            Height          =   315
            Index           =   3
            Left            =   1800
            TabIndex        =   21
            Top             =   720
            Width           =   1155
            _extentx        =   2037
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
            textfont        =   "frmEMSS362.frx":03C8
            textfont        =   "frmEMSS362.frx":03F4
         End
         Begin EMS.SmartTextBox txtLocation_name 
            Height          =   315
            Index           =   3
            Left            =   3000
            TabIndex        =   22
            Top             =   705
            Width           =   6555
            _extentx        =   11562
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0
            locked          =   -1
            maxlength       =   0
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   ""
            textfont        =   "frmEMSS362.frx":0420
            textfont        =   "frmEMSS362.frx":044C
         End
         Begin EMS.SmartTextBox txtLocation_id 
            Height          =   315
            Index           =   2
            Left            =   1800
            TabIndex        =   45
            Top             =   345
            Width           =   1155
            _extentx        =   2037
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
            textfont        =   "frmEMSS362.frx":0478
            textfont        =   "frmEMSS362.frx":04A4
         End
         Begin EMS.SmartTextBox txtLocation_name 
            Height          =   315
            Index           =   2
            Left            =   3000
            TabIndex        =   46
            Top             =   360
            Width           =   6555
            _extentx        =   11562
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0
            locked          =   -1
            maxlength       =   0
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   ""
            textfont        =   "frmEMSS362.frx":04D0
            textfont        =   "frmEMSS362.frx":04FC
         End
         Begin EMS.SmartTextBox SmartTextBox1 
            Height          =   315
            Left            =   1800
            TabIndex        =   49
            Top             =   1080
            Width           =   7950
            _extentx        =   14023
            _extenty        =   556
            backcolor       =   14737632
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            locked          =   -1
            maxlength       =   0
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   ""
            textfont        =   "frmEMSS362.frx":0528
            textfont        =   "frmEMSS362.frx":0554
         End
         Begin EMS.SmartTextBox txtLocation_name 
            Height          =   315
            Index           =   0
            Left            =   1800
            TabIndex        =   52
            Top             =   1440
            Width           =   7950
            _extentx        =   14023
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            locked          =   -1
            maxlength       =   0
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   ""
            textfont        =   "frmEMSS362.frx":0580
            textfont        =   "frmEMSS362.frx":05AC
         End
         Begin VB.Label Label6 
            BackColor       =   &H00FFFFFF&
            Caption         =   "หมายเหตุของผู้รับ"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   360
            TabIndex        =   51
            Top             =   1440
            Width           =   1275
         End
         Begin VB.Label Label9 
            BackColor       =   &H00FFFFFF&
            Caption         =   "เหตุผลการย้าย"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   600
            TabIndex        =   50
            Top             =   1080
            Width           =   1095
         End
         Begin VB.Label Label8 
            BackColor       =   &H00FFFFFF&
            Caption         =   "จากศูนย์เครื่องจักรกล"
            ForeColor       =   &H00000000&
            Height          =   255
            Index           =   1
            Left            =   120
            TabIndex        =   47
            Top             =   345
            Width           =   1695
         End
         Begin VB.Label Label8 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ถึงศูนย์เครื่องจักรกล"
            ForeColor       =   &H00000000&
            Height          =   255
            Index           =   0
            Left            =   240
            TabIndex        =   23
            Top             =   705
            Width           =   1515
         End
      End
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   960
         Left            =   810
         TabIndex        =   16
         Top             =   285
         Width           =   9915
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   1
            Left            =   7200
            Style           =   1  'Graphical
            TabIndex        =   7
            TabStop         =   0   'False
            Top             =   450
            Width           =   315
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   0
            Left            =   7200
            Style           =   1  'Graphical
            TabIndex        =   3
            TabStop         =   0   'False
            Top             =   75
            Visible         =   0   'False
            Width           =   315
         End
         Begin VB.CommandButton Command1 
            Caption         =   "..."
            Height          =   300
            Left            =   3960
            Style           =   1  'Graphical
            TabIndex        =   1
            TabStop         =   0   'False
            Top             =   75
            Width           =   315
         End
         Begin VB.CommandButton cmdIn_id 
            Caption         =   "..."
            Height          =   300
            Left            =   3960
            Style           =   1  'Graphical
            TabIndex        =   5
            TabStop         =   0   'False
            Top             =   435
            Width           =   315
         End
         Begin EMS.SmartTextBox SmartTextBox2 
            Height          =   315
            Left            =   1800
            TabIndex        =   0
            Top             =   75
            Width           =   2115
            _extentx        =   3731
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            maxlength       =   0
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   ""
            textfont        =   "frmEMSS362.frx":05D8
            textfont        =   "frmEMSS362.frx":0604
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   0
            Left            =   6000
            TabIndex        =   2
            Top             =   75
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            BackColor       =   14737632
            Enabled         =   0   'False
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   1
            Left            =   6000
            TabIndex        =   6
            Top             =   450
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            BackColor       =   16777215
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox MaskEdBox1 
            Height          =   300
            Left            =   1800
            TabIndex        =   4
            Top             =   450
            Width           =   2115
            _ExtentX        =   3731
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            PromptInclude   =   0   'False
            MaxLength       =   18
            Mask            =   "##-#####-####-##-#"
            PromptChar      =   "_"
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่รับเครื่องจักรกล"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Index           =   1
            Left            =   4560
            TabIndex        =   48
            Top             =   495
            Width           =   1410
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่โอนเครื่องจักรกล"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Index           =   0
            Left            =   4320
            TabIndex        =   19
            Top             =   120
            Width           =   1650
         End
         Begin VB.Label Label1 
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่ใบโอนย้าย"
            ForeColor       =   &H000000FF&
            Height          =   255
            Index           =   0
            Left            =   420
            TabIndex        =   18
            Top             =   120
            Width           =   1155
         End
         Begin VB.Label Label41 
            BackColor       =   &H00FFFFFF&
            Caption         =   "หมายเลขเครื่องจักรกล"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Index           =   0
            Left            =   60
            TabIndex        =   17
            Top             =   480
            Width           =   1755
         End
      End
   End
End
Attribute VB_Name = "frmEMSS362"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS238"
Private Const TITLE_NAME = "การรับโอนเครื่องจักรกลเพื่อการซ่อม"



Private Sub cmdDate_Click(Index As Integer)
   Call ClickCalendar(mskDate(Index))
End Sub

Private Sub cmdExit_Click()
   Unload Me
End Sub

Private Sub cmdLocation_Click(Index As Integer)

End Sub

Private Sub cmdLocation_From_Click()
'   frmEMSS229.Show 1
End Sub

Private Sub cmdLocation_To_Click()
'   frmEMSS229.Show 1
End Sub


Private Sub cmdSearch_Click()

'   frmEMSS236.Show 1
   
End Sub

Private Sub Command1_Click()
   
'   frmEMSS236.Show 1
   
End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle
   
   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = SCREENNO(MODULE_NAME)
   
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
   Call mLock.init(Me)
   
   Call InitForm_Style(Me)
   
   cmdDate(0).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(1).Picture = LoadResPicture("CALENDAR", 0)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub cmdAdd_Click()
On Error GoTo ErrHandle

'   Call SetButton(Add, frmEMSS238)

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

'   Call SetButton(Initial, frmEMSS238)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle

'   Call SetButton(Edit, frmEMSS238)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set frmEMSS362 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
