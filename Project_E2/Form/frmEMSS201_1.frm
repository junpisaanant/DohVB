VERSION 5.00
Begin VB.Form frmEMSS201_1 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "แสดงรายละเอียดอัตราค่าเช่า"
   ClientHeight    =   2490
   ClientLeft      =   105
   ClientTop       =   675
   ClientWidth     =   8505
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2490
   ScaleWidth      =   8505
   StartUpPosition =   1  'CenterOwner
   Begin EMS.SmartTextBox mskDohNo 
      Height          =   315
      Left            =   1935
      TabIndex        =   16
      TabStop         =   0   'False
      Top             =   135
      Width           =   1875
      _ExtentX        =   3307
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
   Begin VB.CommandButton cmdEnd 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   7140
      TabIndex        =   0
      Top             =   2040
      Width           =   1230
   End
   Begin EMS.SmartTextBox txtRentRate 
      Height          =   315
      Left            =   1935
      TabIndex        =   2
      TabStop         =   0   'False
      Top             =   1590
      Width           =   1140
      _ExtentX        =   2011
      _ExtentY        =   556
      Alignment       =   1
      BorderStyle     =   0
      BorderColor     =   0
      DisableForeColor=   0
      Enabled         =   0   'False
      Locked          =   -1  'True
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
   Begin EMS.SmartTextBox txtFlagRateDoh 
      Height          =   315
      Left            =   1935
      TabIndex        =   3
      TabStop         =   0   'False
      Top             =   510
      Width           =   2445
      _ExtentX        =   4313
      _ExtentY        =   556
      BorderStyle     =   0
      BorderColor     =   0
      DisableForeColor=   0
      Enabled         =   0   'False
      Locked          =   -1  'True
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
   Begin EMS.SmartTextBox txtRateBookName 
      Height          =   315
      Left            =   5925
      TabIndex        =   4
      TabStop         =   0   'False
      Top             =   870
      Width           =   2445
      _ExtentX        =   4313
      _ExtentY        =   556
      BorderStyle     =   0
      BorderColor     =   0
      DisableForeColor=   0
      Enabled         =   0   'False
      Locked          =   -1  'True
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
   Begin EMS.SmartTextBox txtDriverRate 
      Height          =   315
      Left            =   5925
      TabIndex        =   5
      TabStop         =   0   'False
      Top             =   1590
      Width           =   1140
      _ExtentX        =   2011
      _ExtentY        =   556
      Alignment       =   1
      BorderStyle     =   0
      BorderColor     =   0
      DisableForeColor=   0
      Enabled         =   0   'False
      Locked          =   -1  'True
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
   Begin EMS.SmartTextBox txtRateStepNo 
      Height          =   315
      Left            =   5925
      TabIndex        =   6
      TabStop         =   0   'False
      Top             =   1230
      Width           =   825
      _ExtentX        =   1455
      _ExtentY        =   556
      Alignment       =   1
      BorderStyle     =   0
      BorderColor     =   0
      DisableForeColor=   0
      Enabled         =   0   'False
      Locked          =   -1  'True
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
   Begin EMS.SmartTextBox txtRentTypeName 
      Height          =   315
      Left            =   5925
      TabIndex        =   7
      TabStop         =   0   'False
      Top             =   510
      Width           =   2445
      _ExtentX        =   4313
      _ExtentY        =   556
      BorderStyle     =   0
      BorderColor     =   0
      DisableForeColor=   0
      Enabled         =   0   'False
      Locked          =   -1  'True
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
   Begin EMS.SmartTextBox txtRateDocNo 
      Height          =   315
      Left            =   1935
      TabIndex        =   17
      TabStop         =   0   'False
      Top             =   870
      Width           =   2445
      _ExtentX        =   4313
      _ExtentY        =   556
      BorderStyle     =   0
      BorderColor     =   0
      DisableForeColor=   0
      Enabled         =   0   'False
      Locked          =   -1  'True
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
   Begin EMS.SmartTextBox txtMonthRateStep 
      Height          =   315
      Left            =   1935
      TabIndex        =   20
      TabStop         =   0   'False
      Top             =   1230
      Width           =   1140
      _ExtentX        =   2011
      _ExtentY        =   556
      Alignment       =   1
      BorderStyle     =   0
      BorderColor     =   0
      DisableForeColor=   0
      Enabled         =   0   'False
      Locked          =   -1  'True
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
   Begin EMS.SmartTextBox txtOTRate 
      Height          =   315
      Left            =   1935
      TabIndex        =   23
      TabStop         =   0   'False
      Top             =   1950
      Width           =   1140
      _ExtentX        =   2011
      _ExtentY        =   556
      Alignment       =   1
      BorderStyle     =   0
      BorderColor     =   0
      DisableForeColor=   0
      Enabled         =   0   'False
      Locked          =   -1  'True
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
   Begin VB.Label lblOTUnit 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      Caption         =   "บาท/ชั่วโมง"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   3150
      TabIndex        =   24
      Top             =   1950
      Width           =   810
   End
   Begin VB.Label lblOT 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      Caption         =   "อัตราค่าเช่าเกินเวลา"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   435
      TabIndex        =   22
      Top             =   1950
      Width           =   1425
   End
   Begin VB.Label Label3 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      Caption         =   "เดือน"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   3135
      TabIndex        =   21
      Top             =   1260
      Width           =   390
   End
   Begin VB.Label Label2 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      Caption         =   "ขั้นอัตราค่าเช่า"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   855
      TabIndex        =   19
      Top             =   1260
      Width           =   1005
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      Caption         =   "ชื่อบัญชีค่าเช่า"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   885
      TabIndex        =   18
      Top             =   900
      Width           =   975
   End
   Begin VB.Label lblUnit2 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      Caption         =   "บาท/เดือน"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   7125
      TabIndex        =   15
      Top             =   1590
      Width           =   750
   End
   Begin VB.Label Label15 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      Caption         =   "อัตราพนักงานขับ/ควบคุม"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   4080
      TabIndex        =   14
      Top             =   1590
      Width           =   1755
   End
   Begin VB.Label Label18 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      Caption         =   "ประเภทค่าเช่า"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   4860
      TabIndex        =   13
      Top             =   540
      Width           =   990
   End
   Begin VB.Label Label19 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      Caption         =   "อัตราค่าเช่า"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   1065
      TabIndex        =   12
      Top             =   1590
      Width           =   795
   End
   Begin VB.Label lblUnit1 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      Caption         =   "บาท/เดือน"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   3135
      TabIndex        =   11
      Top             =   1590
      Width           =   750
   End
   Begin VB.Label Label24 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      Caption         =   "บัญชีค่าเช่าใน/นอกกรม"
      ForeColor       =   &H00000000&
      Height          =   255
      Left            =   75
      TabIndex        =   10
      Top             =   540
      Width           =   1785
   End
   Begin VB.Label Label28 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      Caption         =   "คิดจากบัญชีค่าเช่า"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   4590
      TabIndex        =   9
      Top             =   900
      Width           =   1260
   End
   Begin VB.Label Label31 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      Caption         =   "ขั้นที่"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   5520
      TabIndex        =   8
      Top             =   1260
      Width           =   315
   End
   Begin VB.Label Label11 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      Caption         =   "หมายเลขเครื่องจักรกล"
      ForeColor       =   &H00000000&
      Height          =   255
      Left            =   270
      TabIndex        =   1
      Top             =   180
      Width           =   1575
   End
End
Attribute VB_Name = "frmEMSS201_1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS201_1"
Private Const SCREEN_ID = "EMSS201_1"
Private Const TITLE_NAME = "แสดงรายละเอียดอัตราค่าเช่า"

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call InitForm_Style(Me, True, True, True)

   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
   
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

Private Sub Form_Unload(Cancel As Integer)
   Set frmEMSS201_1 = Nothing
End Sub

Private Sub cmdEnd_Click()
   Unload Me
End Sub


