VERSION 5.00
Begin VB.Form frmEMSS314a 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   $"frmEMSS314a.frx":0000
   ClientHeight    =   6900
   ClientLeft      =   945
   ClientTop       =   2280
   ClientWidth     =   11655
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6900
   ScaleWidth      =   11655
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   300
      Left            =   10500
      TabIndex        =   31
      Top             =   6540
      Width           =   1100
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   300
      Left            =   9360
      TabIndex        =   30
      Top             =   6540
      Width           =   1100
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   5895
      Left            =   150
      TabIndex        =   32
      Top             =   120
      Width           =   11400
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   5115
         Left            =   120
         TabIndex        =   37
         Top             =   660
         Width           =   11000
         Begin VB.Frame fraSP3 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ยานพาหนะ มีมิเตอร์บอกอายุการใช้งานเป็นกิโลเมตร"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   795
            Left            =   960
            TabIndex        =   20
            Top             =   3180
            Width           =   9375
            Begin VB.CheckBox chkSD3 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               Caption         =   "31"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   300
               Index           =   0
               Left            =   400
               TabIndex        =   21
               Top             =   360
               Width           =   510
            End
            Begin VB.CheckBox chkSD3 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               Caption         =   "32"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   300
               Index           =   1
               Left            =   1400
               TabIndex        =   22
               Top             =   360
               Width           =   510
            End
            Begin VB.CheckBox chkSD3 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               Caption         =   "33"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   300
               Index           =   2
               Left            =   2400
               TabIndex        =   23
               Top             =   360
               Width           =   510
            End
            Begin VB.CheckBox chkSD3 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               Caption         =   "34"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   300
               Index           =   3
               Left            =   3400
               TabIndex        =   24
               Top             =   360
               Width           =   510
            End
            Begin VB.CheckBox chkSD3 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               Caption         =   "35"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   300
               Index           =   4
               Left            =   4400
               TabIndex        =   25
               Top             =   360
               Width           =   510
            End
            Begin VB.CheckBox chkSD3 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               Caption         =   "36"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   300
               Index           =   5
               Left            =   5400
               TabIndex        =   26
               Top             =   360
               Width           =   510
            End
            Begin VB.CheckBox chkSD3 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               Caption         =   "37"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   300
               Index           =   6
               Left            =   6400
               TabIndex        =   27
               Top             =   360
               Width           =   510
            End
            Begin VB.CheckBox chkSD3 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               Caption         =   "38"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   300
               Index           =   7
               Left            =   7380
               TabIndex        =   28
               Top             =   360
               Width           =   510
            End
            Begin VB.CheckBox chkSD3 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               Caption         =   "39"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   300
               Index           =   8
               Left            =   8400
               TabIndex        =   29
               Top             =   360
               Width           =   510
            End
         End
         Begin VB.Frame fraSP2 
            BackColor       =   &H00FFFFFF&
            Caption         =   "เครื่องจักรกลขนาดเล็ก ไม่มีมิเตอร์บอกอายุการใช้งาน"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   795
            Left            =   960
            TabIndex        =   10
            Top             =   1860
            Width           =   9375
            Begin VB.CheckBox chkSD2 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               Caption         =   "21"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   300
               Index           =   0
               Left            =   400
               TabIndex        =   11
               Top             =   360
               Width           =   510
            End
            Begin VB.CheckBox chkSD2 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               Caption         =   "22"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   300
               Index           =   1
               Left            =   1400
               TabIndex        =   12
               Top             =   360
               Width           =   510
            End
            Begin VB.CheckBox chkSD2 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               Caption         =   "23"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   300
               Index           =   2
               Left            =   2400
               TabIndex        =   13
               Top             =   360
               Width           =   510
            End
            Begin VB.CheckBox chkSD2 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               Caption         =   "24"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   300
               Index           =   3
               Left            =   3400
               TabIndex        =   14
               Top             =   360
               Width           =   510
            End
            Begin VB.CheckBox chkSD2 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               Caption         =   "25"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   300
               Index           =   4
               Left            =   4400
               TabIndex        =   15
               Top             =   360
               Width           =   510
            End
            Begin VB.CheckBox chkSD2 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               Caption         =   "26"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   300
               Index           =   5
               Left            =   5400
               TabIndex        =   16
               Top             =   360
               Width           =   510
            End
            Begin VB.CheckBox chkSD2 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               Caption         =   "27"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   300
               Index           =   6
               Left            =   6400
               TabIndex        =   17
               Top             =   360
               Width           =   510
            End
            Begin VB.CheckBox chkSD2 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               Caption         =   "28"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   300
               Index           =   7
               Left            =   7400
               TabIndex        =   18
               Top             =   360
               Width           =   510
            End
            Begin VB.CheckBox chkSD2 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               Caption         =   "29"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   300
               Index           =   8
               Left            =   8400
               TabIndex        =   19
               Top             =   360
               Width           =   510
            End
         End
         Begin VB.Frame fraSP1 
            BackColor       =   &H00FFFFFF&
            Caption         =   "เครื่องจักรกล มีมิเตอร์บอกอายุการใช้งานเป็นชั่วโมง"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   795
            Left            =   960
            TabIndex        =   0
            Top             =   420
            Width           =   9375
            Begin VB.CheckBox chkSD1 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               Caption         =   "19"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   300
               Index           =   8
               Left            =   8400
               TabIndex        =   9
               Top             =   360
               Width           =   510
            End
            Begin VB.CheckBox chkSD1 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               Caption         =   "18"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   300
               Index           =   7
               Left            =   7400
               TabIndex        =   8
               Top             =   360
               Width           =   510
            End
            Begin VB.CheckBox chkSD1 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               Caption         =   "17"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   300
               Index           =   6
               Left            =   6400
               TabIndex        =   7
               Top             =   360
               Width           =   510
            End
            Begin VB.CheckBox chkSD1 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               Caption         =   "16"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   300
               Index           =   5
               Left            =   5400
               TabIndex        =   6
               Top             =   360
               Width           =   510
            End
            Begin VB.CheckBox chkSD1 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               Caption         =   "15"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   300
               Index           =   4
               Left            =   4400
               TabIndex        =   5
               Top             =   360
               Width           =   510
            End
            Begin VB.CheckBox chkSD1 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               Caption         =   "14"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   300
               Index           =   3
               Left            =   3400
               TabIndex        =   4
               Top             =   360
               Width           =   510
            End
            Begin VB.CheckBox chkSD1 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               Caption         =   "13"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   300
               Index           =   2
               Left            =   2400
               TabIndex        =   3
               Top             =   360
               Width           =   510
            End
            Begin VB.CheckBox chkSD1 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               Caption         =   "12"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   300
               Index           =   1
               Left            =   1400
               TabIndex        =   2
               Top             =   360
               Width           =   510
            End
            Begin VB.CheckBox chkSD1 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               Caption         =   "11"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   300
               Index           =   0
               Left            =   400
               TabIndex        =   1
               Top             =   360
               Width           =   510
            End
         End
      End
      Begin VB.Label lblHead 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ศูนย์เครื่องจักรกล :"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   210
         TabIndex        =   39
         Top             =   180
         Width           =   1305
      End
      Begin VB.Label lblOrgName 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "330 : สำนักทางหลวงที่13 (ประจวบคีรีขันธ์)"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   240
         Left            =   1560
         TabIndex        =   38
         Top             =   180
         Width           =   3060
      End
   End
   Begin EMS.SmartTextBox txtUpdateDate 
      Height          =   315
      Left            =   4710
      TabIndex        =   33
      TabStop         =   0   'False
      Top             =   6150
      Width           =   1605
      _ExtentX        =   2831
      _ExtentY        =   556
      BorderStyle     =   0
      BorderColor     =   0
      DisableBackColor=   14936298
      DisableForeColor=   0
      Enabled         =   0   'False
      MaxValue        =   0
      MaxLength       =   0
      ScrollBars      =   0
      TabOnEnter      =   0   'False
      Text            =   "01/10/2546 08:30:00"
      ForeColor       =   -2147483630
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
   Begin EMS.SmartTextBox txtUpdater 
      Height          =   315
      Left            =   1830
      TabIndex        =   34
      TabStop         =   0   'False
      Top             =   6150
      Width           =   1620
      _ExtentX        =   2858
      _ExtentY        =   556
      BorderStyle     =   0
      BorderColor     =   0
      DisableBackColor=   14936298
      DisableForeColor=   0
      Enabled         =   0   'False
      MaxValue        =   0
      MaxLength       =   0
      ScrollBars      =   0
      TabOnEnter      =   0   'False
      Text            =   "LOGIN_NAME"
      ForeColor       =   -2147483630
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
   Begin VB.Label lblUpdater 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "ผู้ปรับปรุง"
      Height          =   375
      Left            =   990
      TabIndex        =   36
      Top             =   6150
      Width           =   735
   End
   Begin VB.Label lblUpdateDate 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "วันที่ปรับปรุง"
      Height          =   375
      Left            =   3630
      TabIndex        =   35
      Top             =   6150
      Width           =   975
   End
End
Attribute VB_Name = "frmEMSS314a"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mOrgId As String
Private mOrgID_List As String
Private mSP_ID(3) As String

Private mScreenNo As String
Private Const MODULE_NAME = "frmEMSS314A"
Private mLock As New clsLockUI
Private Const TITLE_NAME = "กำหนดสิทธิ์การให้บริการกับรหัสบริการ"

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle

   Unload Me
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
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

   Dim blnUnload As Boolean

   blnUnload = False
   If Not UpdateE3_Permission Then
      GoTo BEFORE_EXIT
   End If
   blnUnload = True
   Call frmEMSS314.ListE3_Permission(mOrgID_List)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   If blnUnload Then
      Unload Me
   End If
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSave_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle

   frmMain.cStatusBar1.FormNo = mScreenNo
   frmMain.lblScreenName.Caption = TITLE_NAME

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

   mScreenNo = SCREENNO(MODULE_NAME) & "-P"
   Me.tag = mScreenNo
   cmdSave.tag = "SAVE"
   Call InitForm_Style(Me)
   
   Call ListCheckBox
   mOrgId = frmEMSS314.OrgID
   mOrgID_List = frmEMSS314.OrgID_List
   mSP_ID(1) = frmEMSS314.SP_ID1
   mSP_ID(2) = frmEMSS314.SP_ID2
   mSP_ID(3) = frmEMSS314.SP_ID3
   lblOrgName.Caption = frmEMSS314.OrgName
   txtUpdateDate.Text = frmEMSS314.UpdateDate
   txtUpdater.Text = frmEMSS314.UpdateUser
   fraSP1.Caption = frmEMSS314.SP_DESC1
   fraSP2.Caption = frmEMSS314.SP_DESC2
   fraSP3.Caption = frmEMSS314.SP_DESC3

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set frmEMSS314a = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ListCheckBox()
On Error GoTo ErrHandle

   Dim i As Long
   Dim aData1() As String
   Dim aData2() As String
   Dim aData3() As String
   aData1 = frmEMSS314.Status1
   aData2 = frmEMSS314.Status2
   aData3 = frmEMSS314.Status3
   For i = 0 To 8
      chkSD1(i).value = val(aData1(i + 1))
      chkSD2(i).value = val(aData2(i + 1))
      chkSD3(i).value = val(aData3(i + 1))
   Next i

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ListCheckBox")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function UpdateE3_Permission() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim i As Long
   Dim j As Long

   UpdateE3_Permission = False

   strServiceName = "E3_UpdPermission"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", mOrgId) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "ROW_COUNT", SP_COUNT) Then
      GoTo BEFORE_EXIT
   End If
   
   For i = 1 To SP_COUNT
      If Not SASDAddVar_Array(gSASc, lngSin, "SP_ID", mSP_ID(i), i - 1) Then
         GoTo BEFORE_EXIT
      End If
   Next i
   
   For j = 0 To 8
      If Not SASDAddVar_Array(gSASc, lngSin, "CODE" & CStr(j + 1) & "_STATUS", ReplaceChkReverse(chkSD1(j).value), 0) Then
         GoTo BEFORE_EXIT
      End If
      If Not SASDAddVar_Array(gSASc, lngSin, "CODE" & CStr(j + 1) & "_STATUS", ReplaceChkReverse(chkSD2(j).value), 1) Then
         GoTo BEFORE_EXIT
      End If
      If Not SASDAddVar_Array(gSASc, lngSin, "CODE" & CStr(j + 1) & "_STATUS", ReplaceChkReverse(chkSD3(j).value), 2) Then
         GoTo BEFORE_EXIT
      End If
   Next j
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Update(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   UpdateE3_Permission = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UpdateE3_Permission")
   err.Raise gErrhandler.LastErrNo, "UpdateE3_Permission", gErrhandler.LastErrMsg
End Function

Private Function ReplaceChkReverse(pVariant As Variant) As String
   pVariant = CLng(pVariant)
   If pVariant = 1 Then
      ReplaceChkReverse = "Y"
   Else
      ReplaceChkReverse = "N"
   End If
End Function
