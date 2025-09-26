VERSION 5.00
Begin VB.Form frmEMSS232_1 
   BackColor       =   &H8000000E&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Form1"
   ClientHeight    =   2280
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5520
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2280
   ScaleWidth      =   5520
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton Command1 
      Caption         =   "..."
      Height          =   300
      Left            =   2205
      Style           =   1  'Graphical
      TabIndex        =   10
      TabStop         =   0   'False
      Top             =   1440
      Width           =   375
   End
   Begin VB.CommandButton cmdEng_id 
      Caption         =   "..."
      Height          =   300
      Left            =   2205
      TabIndex        =   6
      TabStop         =   0   'False
      Top             =   630
      Width           =   375
   End
   Begin VB.CommandButton cmdRent 
      Caption         =   "..."
      Height          =   300
      Left            =   2205
      Style           =   1  'Graphical
      TabIndex        =   2
      TabStop         =   0   'False
      Top             =   1035
      Width           =   375
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "ตกลง"
      Height          =   375
      Left            =   2700
      TabIndex        =   1
      Top             =   1845
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   4095
      TabIndex        =   0
      Top             =   1845
      Width           =   1335
   End
   Begin EMS.SmartTextBox txtRent_name 
      Height          =   315
      Left            =   2625
      TabIndex        =   3
      TabStop         =   0   'False
      Top             =   1035
      Width           =   2805
      _ExtentX        =   4948
      _ExtentY        =   556
      BackColor       =   14737632
      BorderStyle     =   0
      BorderColor     =   0
      DisableForeColor=   0
      Enabled         =   0   'False
      Locked          =   -1  'True
      MaxValue        =   0
      MaxLength       =   0
      ScrollBars      =   0
      TabOnEnter      =   0   'False
      Text            =   "รถปิคอัพหลังคาอลูมิเนียม"
      Alignment       =   0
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
   Begin EMS.SmartTextBox txtRent_id 
      Height          =   315
      Left            =   1440
      TabIndex        =   4
      Top             =   1035
      Width           =   735
      _ExtentX        =   1296
      _ExtentY        =   556
      BorderStyle     =   0
      BorderColor     =   0
      DisableForeColor=   0
      MaxValue        =   0
      MaxLength       =   2
      ScrollBars      =   0
      TabOnEnter      =   0   'False
      Text            =   "01"
      Alignment       =   0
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
   Begin EMS.SmartTextBox txtEng_id 
      Height          =   315
      Left            =   1440
      TabIndex        =   7
      Top             =   630
      Width           =   735
      _ExtentX        =   1296
      _ExtentY        =   556
      BorderStyle     =   0
      BorderColor     =   0
      DisableForeColor=   0
      MaxValue        =   0
      MaxLength       =   2
      ScrollBars      =   0
      TabOnEnter      =   0   'False
      Text            =   "44"
      Alignment       =   0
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
   Begin EMS.SmartTextBox txtEng_name 
      Height          =   315
      Left            =   2625
      TabIndex        =   8
      TabStop         =   0   'False
      Top             =   630
      Width           =   2805
      _ExtentX        =   4948
      _ExtentY        =   556
      BackColor       =   14737632
      BorderStyle     =   0
      BorderColor     =   0
      DisableForeColor=   0
      Enabled         =   0   'False
      Locked          =   -1  'True
      MaxValue        =   0
      MaxLength       =   0
      ScrollBars      =   0
      TabOnEnter      =   0   'False
      Text            =   "รถบรรทุกปิคอัพเล็ก"
      Alignment       =   0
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
   Begin EMS.SmartTextBox SmartTextBox1 
      Height          =   315
      Left            =   2625
      TabIndex        =   11
      TabStop         =   0   'False
      Top             =   1440
      Width           =   2805
      _ExtentX        =   4948
      _ExtentY        =   556
      BackColor       =   14737632
      BorderStyle     =   0
      BorderColor     =   0
      DisableForeColor=   0
      Enabled         =   0   'False
      Locked          =   -1  'True
      MaxValue        =   0
      MaxLength       =   0
      ScrollBars      =   0
      TabOnEnter      =   0   'False
      Text            =   "รถปิคอัพขับเคลื่อน 4 ล้อ"
      Alignment       =   0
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
   Begin EMS.SmartTextBox SmartTextBox2 
      Height          =   315
      Left            =   1440
      TabIndex        =   12
      Top             =   1440
      Width           =   735
      _ExtentX        =   1296
      _ExtentY        =   556
      BorderStyle     =   0
      BorderColor     =   0
      DisableForeColor=   0
      MaxValue        =   0
      MaxLength       =   2
      ScrollBars      =   0
      TabOnEnter      =   0   'False
      Text            =   "03"
      Alignment       =   0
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
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackColor       =   &H80000014&
      Caption         =   "อัตราค่าเช่ากรมทางกลวง"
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
      Left            =   1440
      TabIndex        =   14
      Top             =   270
      Width           =   1890
   End
   Begin VB.Label Label2 
      Alignment       =   1  'Right Justify
      BackColor       =   &H80000014&
      Caption         =   "ถึง"
      ForeColor       =   &H00FF0000&
      Height          =   255
      Left            =   405
      TabIndex        =   13
      Top             =   1485
      Width           =   960
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      BackColor       =   &H80000014&
      Caption         =   "รหัสเครื่องจักรกล"
      ForeColor       =   &H00FF0000&
      Height          =   255
      Left            =   90
      TabIndex        =   9
      Top             =   630
      Width           =   1275
   End
   Begin VB.Label Label8 
      Alignment       =   1  'Right Justify
      BackColor       =   &H80000014&
      Caption         =   "กลุ่มเครื่องจักรกล"
      ForeColor       =   &H00FF0000&
      Height          =   255
      Left            =   60
      TabIndex        =   5
      Top             =   1080
      Width           =   1305
   End
End
Attribute VB_Name = "frmEMSS232_1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS232_1"
Private Const SCREEN_ID = "EMSS232_1"
Private Const TITLE_NAME = "เพิ่มอัตราค่าเช่า"
Private mOk As Boolean
Private mIsInside As Boolean
Public Property Get OK() As Boolean
   OK = mOk
End Property

Public Property Get IsInSide() As Boolean
   IsInSide = mIsInside
End Property

Private Sub cmdCancel_Click()
   Unload Me
End Sub

Private Sub cmdOK_Click()
   Unload Me
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call InitForm_Style(Me, True, True, True)
   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
   mOk = False
   mIsInside = True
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

