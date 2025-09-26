VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS361 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7395
   ClientLeft      =   1710
   ClientTop       =   2310
   ClientWidth     =   11805
   LinkTopic       =   "Form1"
   ScaleHeight     =   7395
   ScaleWidth      =   11805
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4350
      TabIndex        =   25
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10200
      TabIndex        =   24
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   8820
      TabIndex        =   23
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2970
      TabIndex        =   22
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1590
      TabIndex        =   21
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   210
      TabIndex        =   20
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10200
      TabIndex        =   19
      Top             =   6720
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6615
      Left            =   240
      TabIndex        =   0
      Top             =   60
      Width           =   11295
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         Caption         =   "โอนย้ายศูนย์เครื่องจักรกล"
         Height          =   2235
         Left            =   780
         TabIndex        =   39
         Top             =   1260
         Width           =   9915
         Begin VB.CommandButton cmdLocation_From 
            Caption         =   "..."
            Height          =   300
            Left            =   2565
            Style           =   1  'Graphical
            TabIndex        =   41
            Top             =   360
            Width           =   315
         End
         Begin VB.CommandButton cmdLocation_To 
            Caption         =   "..."
            Height          =   300
            Left            =   2565
            Style           =   1  'Graphical
            TabIndex        =   40
            Top             =   720
            Width           =   315
         End
         Begin EMS.SmartTextBox txtLocation_id 
            Height          =   315
            Index           =   3
            Left            =   1680
            TabIndex        =   42
            Top             =   720
            Width           =   885
            _extentx        =   1561
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            maxlength       =   0
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   ""
            textfont        =   "frmEMSS361.frx":0000
            textfont        =   "frmEMSS361.frx":002C
         End
         Begin EMS.SmartTextBox txtLocation_name 
            Height          =   315
            Index           =   3
            Left            =   2925
            TabIndex        =   43
            Top             =   720
            Width           =   6690
            _extentx        =   11800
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
            textfont        =   "frmEMSS361.frx":0058
            textfont        =   "frmEMSS361.frx":0084
         End
         Begin EMS.SmartTextBox txtLocation_id 
            Height          =   315
            Index           =   2
            Left            =   1680
            TabIndex        =   44
            Top             =   360
            Width           =   885
            _extentx        =   1561
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            maxlength       =   0
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   ""
            textfont        =   "frmEMSS361.frx":00B0
            textfont        =   "frmEMSS361.frx":00DC
         End
         Begin EMS.SmartTextBox txtLocation_name 
            Height          =   315
            Index           =   2
            Left            =   2925
            TabIndex        =   45
            Top             =   360
            Width           =   6690
            _extentx        =   11800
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
            textfont        =   "frmEMSS361.frx":0108
            textfont        =   "frmEMSS361.frx":0134
         End
         Begin EMS.SmartTextBox SmartTextBox1 
            Height          =   315
            Left            =   1680
            TabIndex        =   46
            Top             =   1440
            Width           =   8010
            _extentx        =   14129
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
            textfont        =   "frmEMSS361.frx":0160
            textfont        =   "frmEMSS361.frx":018C
         End
         Begin EMS.SmartTextBox txtLocation_name 
            Height          =   315
            Index           =   0
            Left            =   1680
            TabIndex        =   51
            Top             =   1080
            Width           =   8010
            _extentx        =   14129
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
            textfont        =   "frmEMSS361.frx":01B8
            textfont        =   "frmEMSS361.frx":01E4
         End
         Begin VB.Label Label8 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "ถึงศูนย์เครื่องจักรกล"
            ForeColor       =   &H00000000&
            Height          =   255
            Index           =   0
            Left            =   120
            TabIndex        =   50
            Top             =   720
            Width           =   1455
         End
         Begin VB.Label Label8 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "จากศูนย์เครื่องจักรกล"
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   1
            Left            =   120
            TabIndex        =   49
            Top             =   360
            Width           =   1575
         End
         Begin VB.Label Label6 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "หมายเหตุของผู้รับ"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   300
            TabIndex        =   48
            Top             =   1440
            Width           =   1275
         End
         Begin VB.Label Label9 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "หมายเหตุของผู้โอน"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   180
            TabIndex        =   47
            Top             =   1080
            Width           =   1395
         End
      End
      Begin VB.Frame Frame6 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   315
         Left            =   900
         TabIndex        =   26
         Top             =   6240
         Width           =   9675
         Begin EMS.SmartTextBox SmartTextBox8 
            Height          =   315
            Index           =   0
            Left            =   660
            TabIndex        =   27
            Top             =   15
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
            textfont        =   "frmEMSS361.frx":0210
            textfont        =   "frmEMSS361.frx":023C
         End
         Begin EMS.SmartTextBox SmartTextBox40 
            Height          =   315
            Left            =   3360
            TabIndex        =   28
            Top             =   15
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
            textfont        =   "frmEMSS361.frx":0268
            textfont        =   "frmEMSS361.frx":0294
         End
         Begin EMS.SmartTextBox SmartTextBox41 
            Height          =   315
            Left            =   5460
            TabIndex        =   29
            Top             =   15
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
            textfont        =   "frmEMSS361.frx":02C0
            textfont        =   "frmEMSS361.frx":02EC
         End
         Begin EMS.SmartTextBox SmartTextBox42 
            Height          =   315
            Left            =   8520
            TabIndex        =   30
            Top             =   15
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
            textfont        =   "frmEMSS361.frx":0318
            textfont        =   "frmEMSS361.frx":0344
         End
         Begin VB.Label Label38 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   255
            Left            =   4740
            TabIndex        =   34
            Top             =   15
            Width           =   735
         End
         Begin VB.Label Label35 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   7560
            TabIndex        =   33
            Top             =   15
            Width           =   915
         End
         Begin VB.Label Label48 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2700
            TabIndex        =   32
            Top             =   15
            Width           =   855
         End
         Begin VB.Label Label49 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   255
            Left            =   120
            TabIndex        =   31
            Top             =   15
            Width           =   555
         End
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "รายละเอียดเครื่องจักรกล"
         Height          =   2115
         Left            =   780
         TabIndex        =   7
         Top             =   3660
         Width           =   9870
         Begin EMS.SmartTextBox SmartTextBox3 
            Height          =   315
            Left            =   1800
            TabIndex        =   8
            Top             =   420
            Width           =   840
            _extentx        =   1482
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
            textfont        =   "frmEMSS361.frx":0370
            textfont        =   "frmEMSS361.frx":039C
         End
         Begin EMS.SmartTextBox SmartTextBox4 
            Height          =   315
            Left            =   2760
            TabIndex        =   9
            Top             =   420
            Width           =   7050
            _extentx        =   12435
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
            textfont        =   "frmEMSS361.frx":03C8
            textfont        =   "frmEMSS361.frx":03F4
         End
         Begin EMS.SmartTextBox SmartTextBox5 
            Height          =   315
            Left            =   1800
            TabIndex        =   10
            Top             =   780
            Width           =   840
            _extentx        =   1482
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
            textfont        =   "frmEMSS361.frx":0420
            textfont        =   "frmEMSS361.frx":044C
         End
         Begin EMS.SmartTextBox SmartTextBox6 
            Height          =   315
            Left            =   2760
            TabIndex        =   11
            Top             =   780
            Width           =   7050
            _extentx        =   12435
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
            textfont        =   "frmEMSS361.frx":0478
            textfont        =   "frmEMSS361.frx":04A4
         End
         Begin EMS.SmartTextBox SmartTextBox7 
            Height          =   315
            Left            =   1800
            TabIndex        =   12
            Top             =   1500
            Width           =   2175
            _extentx        =   3836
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
            textfont        =   "frmEMSS361.frx":04D0
            textfont        =   "frmEMSS361.frx":04FC
         End
         Begin EMS.SmartTextBox txtLocation_id 
            Height          =   315
            Index           =   1
            Left            =   1800
            TabIndex        =   13
            Top             =   1140
            Width           =   840
            _extentx        =   1482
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
            textfont        =   "frmEMSS361.frx":0528
            textfont        =   "frmEMSS361.frx":0554
         End
         Begin EMS.SmartTextBox txtLocation_name 
            Height          =   315
            Index           =   1
            Left            =   2760
            TabIndex        =   14
            Top             =   1140
            Width           =   7050
            _extentx        =   12435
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
            textfont        =   "frmEMSS361.frx":0580
            textfont        =   "frmEMSS361.frx":05AC
         End
         Begin VB.Label Label3 
            BackColor       =   &H00FFFFFF&
            Caption         =   "รหัสเครื่องจักรกล"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   240
            TabIndex        =   18
            Top             =   420
            Width           =   1335
         End
         Begin VB.Label Label4 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ยี่ห้อเครื่องจักรกล"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   240
            TabIndex        =   17
            Top             =   780
            Width           =   1335
         End
         Begin VB.Label Label5 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ทะเบียนเครื่องจักรกล"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   120
            TabIndex        =   16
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
            TabIndex        =   15
            Top             =   1140
            Width           =   1755
         End
      End
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "เงื่อนไข"
         Height          =   1080
         Left            =   780
         TabIndex        =   1
         Top             =   330
         Width           =   10000
         Begin VB.OptionButton Option2 
            BackColor       =   &H00FFFFFF&
            Caption         =   "โอนกลับ"
            Height          =   300
            Left            =   7440
            TabIndex        =   53
            Top             =   420
            Width           =   2055
         End
         Begin VB.OptionButton Option1 
            BackColor       =   &H00FFFFFF&
            Caption         =   "โอนให้หน่วยงานอื่นซ่อม"
            Height          =   300
            Left            =   7440
            TabIndex        =   52
            Top             =   120
            Value           =   -1  'True
            Width           =   2055
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   0
            Left            =   6180
            Style           =   1  'Graphical
            TabIndex        =   36
            Top             =   30
            Width           =   315
         End
         Begin VB.CommandButton cmdNO 
            Caption         =   "..."
            Height          =   300
            Left            =   3900
            Style           =   1  'Graphical
            TabIndex        =   35
            Top             =   30
            Width           =   315
         End
         Begin VB.CommandButton cmdIn_id 
            Caption         =   "..."
            Height          =   300
            Left            =   3900
            Style           =   1  'Graphical
            TabIndex        =   2
            Top             =   390
            Width           =   315
         End
         Begin EMS.SmartTextBox SmartTextBox2 
            Height          =   315
            Left            =   1740
            TabIndex        =   3
            Top             =   30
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
            textfont        =   "frmEMSS361.frx":05D8
            textfont        =   "frmEMSS361.frx":0604
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   0
            Left            =   4980
            TabIndex        =   37
            Top             =   30
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox MaskEdBox1 
            Height          =   300
            Left            =   1740
            TabIndex        =   38
            Top             =   405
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
            BackColor       =   &H00FFFFFF&
            Caption         =   "ลงวันที่"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Index           =   0
            Left            =   4440
            TabIndex        =   6
            Top             =   75
            Width           =   555
         End
         Begin VB.Label Label1 
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่ใบโอนย้าย"
            ForeColor       =   &H000000FF&
            Height          =   255
            Index           =   0
            Left            =   300
            TabIndex        =   5
            Top             =   75
            Width           =   1155
         End
         Begin VB.Label Label41 
            BackColor       =   &H00FFFFFF&
            Caption         =   "หมายเลขเครื่องจักรกล"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Index           =   0
            Left            =   60
            TabIndex        =   4
            Top             =   420
            Width           =   1725
         End
      End
   End
End
Attribute VB_Name = "frmEMSS361"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mMode As Enum_ScrMode

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS203"
Private Const TITLE_NAME = "การโอนย้ายเครื่องจักรกล"

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle

   Call ClickCalendar(mskDate(Index))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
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

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

   Unload Me
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdLocation_Click(Index As Integer)

End Sub


Private Sub cmdIn_id_Click()

End Sub

Private Sub cmdLocation_From_Click()
'   frmEMSS229.Show 1
End Sub

Private Sub cmdLocation_To_Click()
'   frmEMSS229.Show 1
End Sub

Private Sub cmdNO_Click()
On Error GoTo ErrHandle

'   frmEMSS236.Show 1

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdNO_Click")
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

   If mMode = Add Then
   
   ElseIf mMode = Edit Then
   
   End If

   mMode = Ready
   Call SetMode(Me, mMode)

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

'   frmEMSS236.Show 1
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearch_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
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
  
  mMode = Add
  Call SetMode(Me, mMode)
  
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
   
   mMode = Edit
   Call SetMode(Me, mMode)
   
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
   Set frmEMSS361 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
