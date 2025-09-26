VERSION 5.00
Begin VB.Form frmEMSS280 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form2"
   ClientHeight    =   7305
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   12390
   LinkTopic       =   "Form2"
   ScaleHeight     =   7305
   ScaleWidth      =   12390
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10440
      TabIndex        =   40
      Top             =   6645
      Width           =   1275
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10440
      TabIndex        =   10
      Top             =   6645
      Width           =   1275
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9045
      TabIndex        =   9
      Top             =   6645
      Width           =   1275
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   0
      TabIndex        =   8
      Top             =   6645
      Width           =   1275
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6615
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11715
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   405
         Left            =   180
         TabIndex        =   11
         Top             =   6165
         Width           =   11055
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   600
            TabIndex        =   12
            TabStop         =   0   'False
            Top             =   45
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            BackColor       =   14737632
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Locked          =   -1  'True
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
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
         Begin EMS.SmartTextBox txtCreateDate 
            Height          =   315
            Left            =   3540
            TabIndex        =   13
            TabStop         =   0   'False
            Top             =   45
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   556
            Alignment       =   2
            BackColor       =   14737632
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Locked          =   -1  'True
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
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
         Begin EMS.SmartTextBox txtUpdateUser 
            Height          =   315
            Left            =   6240
            TabIndex        =   14
            TabStop         =   0   'False
            Top             =   45
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            BackColor       =   14737632
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Locked          =   -1  'True
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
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
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9180
            TabIndex        =   15
            TabStop         =   0   'False
            Top             =   45
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   556
            Alignment       =   2
            BackColor       =   14737632
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Locked          =   -1  'True
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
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
         Begin VB.Label lblUpdateUser 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   255
            Left            =   5520
            TabIndex        =   19
            Top             =   90
            Width           =   735
         End
         Begin VB.Label lblUpdateDate 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8220
            TabIndex        =   18
            Top             =   90
            Width           =   915
         End
         Begin VB.Label lblCreateDate 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2880
            TabIndex        =   17
            Top             =   90
            Width           =   855
         End
         Begin VB.Label lblCreateUser 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   255
            Left            =   60
            TabIndex        =   16
            Top             =   90
            Width           =   555
         End
      End
      Begin EMS.SmartTextBox txtDataFrom4 
         Height          =   315
         Left            =   6915
         TabIndex        =   20
         Top             =   1215
         Width           =   1545
         _ExtentX        =   2725
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxLength       =   50
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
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
      Begin EMS.SmartTextBox txtDataFrom2 
         Height          =   315
         Left            =   6915
         TabIndex        =   21
         Top             =   855
         Width           =   1545
         _ExtentX        =   2725
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxLength       =   50
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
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
      Begin EMS.SmartTextBox txtDataFrom7 
         Height          =   315
         Left            =   2100
         TabIndex        =   22
         Top             =   1935
         Width           =   1545
         _ExtentX        =   2725
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   50
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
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
      Begin EMS.SmartTextBox txtDataFrom6 
         Height          =   315
         Left            =   6915
         TabIndex        =   23
         Top             =   1575
         Width           =   1545
         _ExtentX        =   2725
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxLength       =   50
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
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
      Begin EMS.SmartTextBox txtDataFrom5 
         Height          =   315
         Left            =   2100
         TabIndex        =   24
         Top             =   1575
         Width           =   1545
         _ExtentX        =   2725
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxLength       =   50
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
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
      Begin EMS.SmartTextBox txtDataFrom3 
         Height          =   315
         Left            =   2100
         TabIndex        =   25
         Top             =   1215
         Width           =   1545
         _ExtentX        =   2725
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxLength       =   50
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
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
      Begin EMS.SmartTextBox txtDataFrom1 
         Height          =   315
         Left            =   2100
         TabIndex        =   26
         Top             =   855
         Width           =   1545
         _ExtentX        =   2725
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxLength       =   50
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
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
      Begin EMS.SmartTextBox txtDataTo1 
         Height          =   315
         Left            =   3990
         TabIndex        =   1
         Top             =   855
         Width           =   1545
         _ExtentX        =   2725
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxLength       =   50
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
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
      Begin EMS.SmartTextBox txtDataTo2 
         Height          =   315
         Left            =   8805
         TabIndex        =   2
         Top             =   855
         Width           =   1545
         _ExtentX        =   2725
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxLength       =   50
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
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
      Begin EMS.SmartTextBox txtDataTo3 
         Height          =   315
         Left            =   3990
         TabIndex        =   3
         Top             =   1215
         Width           =   1545
         _ExtentX        =   2725
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxLength       =   50
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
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
      Begin EMS.SmartTextBox txtDataTo4 
         Height          =   315
         Left            =   8805
         TabIndex        =   4
         Top             =   1215
         Width           =   1545
         _ExtentX        =   2725
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxLength       =   50
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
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
      Begin EMS.SmartTextBox txtDataTo5 
         Height          =   315
         Left            =   3990
         TabIndex        =   5
         Top             =   1575
         Width           =   1545
         _ExtentX        =   2725
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxLength       =   50
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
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
      Begin EMS.SmartTextBox txtDataTo6 
         Height          =   315
         Left            =   8805
         TabIndex        =   6
         Top             =   1575
         Width           =   1545
         _ExtentX        =   2725
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxLength       =   50
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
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
      Begin EMS.SmartTextBox txtDataTo7 
         Height          =   315
         Left            =   3990
         TabIndex        =   7
         Top             =   1935
         Width           =   1545
         _ExtentX        =   2725
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxLength       =   50
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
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
      Begin VB.Label lblDataTo1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "เป็น"
         Height          =   255
         Left            =   3600
         TabIndex        =   41
         Top             =   840
         Width           =   375
      End
      Begin VB.Label lblDataTo7 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "เป็น"
         Height          =   255
         Left            =   3600
         TabIndex        =   39
         Top             =   1920
         Width           =   375
      End
      Begin VB.Label lblDataTo6 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "เป็น"
         Height          =   255
         Left            =   8400
         TabIndex        =   38
         Top             =   1560
         Width           =   375
      End
      Begin VB.Label lblDataTo5 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "เป็น"
         Height          =   255
         Left            =   3600
         TabIndex        =   37
         Top             =   1560
         Width           =   375
      End
      Begin VB.Label lblDataTo4 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "เป็น"
         Height          =   255
         Left            =   8400
         TabIndex        =   36
         Top             =   1200
         Width           =   375
      End
      Begin VB.Label lblDataTo2 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "เป็น"
         Height          =   255
         Left            =   8400
         TabIndex        =   35
         Top             =   840
         Width           =   375
      End
      Begin VB.Label lblDataTo3 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "เป็น"
         Height          =   255
         Left            =   3600
         TabIndex        =   34
         Top             =   1200
         Width           =   375
      End
      Begin VB.Label lblDataFrom6 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "จากเดิม"
         Height          =   255
         Left            =   6240
         TabIndex        =   33
         Top             =   1560
         Width           =   615
      End
      Begin VB.Label lblDataFrom4 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "จากเดิม"
         Height          =   255
         Left            =   6240
         TabIndex        =   32
         Top             =   1200
         Width           =   615
      End
      Begin VB.Label lblDataFrom7 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "จากเดิม"
         Height          =   255
         Left            =   1440
         TabIndex        =   31
         Top             =   1920
         Width           =   615
      End
      Begin VB.Label lblDataFrom5 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "จากเดิม"
         Height          =   255
         Left            =   1440
         TabIndex        =   30
         Top             =   1560
         Width           =   615
      End
      Begin VB.Label lblDataFrom3 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "จากเดิม"
         Height          =   255
         Left            =   1440
         TabIndex        =   29
         Top             =   1200
         Width           =   615
      End
      Begin VB.Label lblDataFrom2 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "จากเดิม"
         Height          =   255
         Left            =   6240
         TabIndex        =   28
         Top             =   840
         Width           =   615
      End
      Begin VB.Label lblDataFrom1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "จากเดิม"
         Height          =   255
         Left            =   1440
         TabIndex        =   27
         Top             =   840
         Width           =   615
      End
   End
End
Attribute VB_Name = "frmEMSS280"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmEMSS280"
Private Const SCREEN_ID = "EMSS280"
Private Const TITLE_NAME = "ข้อมูลตำแหน่งผู้รับผิดชอบในใบ พ.1-26 สำหรับงานเช่า"

Private mP126Position1 As String
Private mP126Position2 As String
Private mP126Position3 As String
Private mP126Position4 As String
Private mP126Position5 As String
Private mP126Position6 As String
Private mP126Position7 As String

Private mDataFrom1 As String
Private mDataFrom2 As String
Private mDataFrom3 As String
Private mDataFrom4 As String
Private mDataFrom5 As String
Private mDataFrom6 As String
Private mDataFrom7 As String

Private mDataTo1 As String
Private mDataTo2 As String
Private mDataTo3 As String
Private mDataTo4 As String
Private mDataTo5 As String
Private mDataTo6 As String
Private mDataTo7 As String

Private mCreateUser As String
Private mCreateDate As String
Private mUpdateUser As String
Private mUpdateDate As String

Private mLock As clsLockUI
Private iMode As Enum_ScrMode
Private bFromLoad As Boolean



Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Me.tag = SCREEN_ID
   cmdEdit.tag = "EDIT"
   Call InitForm_Style(Me, True, True)
   
   iMode = Ready
   
   If Not LoadData Then GoTo BEFORE_EXIT
   
   Call FieldData
   Call SetModeText
   
   cmdSave.Visible = False
   cmdCancel.Visible = False
   cmdExit.Visible = True
   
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


Private Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim pData() As String
Dim i As Long
Dim pCode As String
Dim pMsg As String

   LoadData = False
   
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSASc, "E2_LstP126Position", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'If Not SASDShow_Return_Get(gSASc, rcode) Then GoTo BEFORE_EXIT
   
   pCode = gSASc.SASDGetValue(rcode, "RET_CODE")
   pMsg = gSASc.SASDGetValue(rcode, "RET_MSG")

   If pCode <> 0 Then
      If pCode = RET_DATA_NOT_FOUND Then
         If bFromLoad = True Then GoTo BEFORE_EXIT
         gDetail = pMsg
         MsgBox GetMsg(No_Data_Found), vbExclamation, MSG_TITLE_EXCLAMATION
      Else
         gDetail = pMsg
         MsgBox GetMsg(Load_Data_Fail), vbExclamation
      End If
      GoTo BEFORE_EXIT
   End If

   sData = gSASc.SASDGetValue(rcode, "ROW_COUNT")
   RowCount = val(sData)

   'ReDim pData(CONST_COL_COUNT - 1) As String
   
   i = 0
   
   mP126Position1 = gSASc.SASDGetValue(rcode, "P126_POS_CODE" & "[" & i & "]")
   mDataFrom1 = gSASc.SASDGetValue(rcode, "FROM_NAME" & "[" & i & "]")
   mDataTo1 = gSASc.SASDGetValue(rcode, "TO_NAME" & "[" & i & "]")
   i = i + 1
   
   mP126Position2 = gSASc.SASDGetValue(rcode, "P126_POS_CODE" & "[" & i & "]")
   mDataFrom2 = gSASc.SASDGetValue(rcode, "FROM_NAME" & "[" & i & "]")
   mDataTo2 = gSASc.SASDGetValue(rcode, "TO_NAME" & "[" & i & "]")
   i = i + 1
   
   mP126Position3 = gSASc.SASDGetValue(rcode, "P126_POS_CODE" & "[" & i & "]")
   mDataFrom3 = gSASc.SASDGetValue(rcode, "FROM_NAME" & "[" & i & "]")
   mDataTo3 = gSASc.SASDGetValue(rcode, "TO_NAME" & "[" & i & "]")
   i = i + 1
   
   mP126Position4 = gSASc.SASDGetValue(rcode, "P126_POS_CODE" & "[" & i & "]")
   mDataFrom4 = gSASc.SASDGetValue(rcode, "FROM_NAME" & "[" & i & "]")
   mDataTo4 = gSASc.SASDGetValue(rcode, "TO_NAME" & "[" & i & "]")
   i = i + 1
   
   mP126Position5 = gSASc.SASDGetValue(rcode, "P126_POS_CODE" & "[" & i & "]")
   mDataFrom5 = gSASc.SASDGetValue(rcode, "FROM_NAME" & "[" & i & "]")
   mDataTo5 = gSASc.SASDGetValue(rcode, "TO_NAME" & "[" & i & "]")
   i = i + 1
   
   mP126Position6 = gSASc.SASDGetValue(rcode, "P126_POS_CODE" & "[" & i & "]")
   mDataFrom6 = gSASc.SASDGetValue(rcode, "FROM_NAME" & "[" & i & "]")
   mDataTo6 = gSASc.SASDGetValue(rcode, "TO_NAME" & "[" & i & "]")
   i = i + 1
   
   mP126Position7 = gSASc.SASDGetValue(rcode, "P126_POS_CODE" & "[" & i & "]")
   mDataFrom7 = gSASc.SASDGetValue(rcode, "FROM_NAME" & "[" & i & "]")
   mDataTo7 = gSASc.SASDGetValue(rcode, "TO_NAME" & "[" & i & "]")
   
   mCreateUser = gSASc.SASDGetValue(rcode, "CREATE_USER" & "[" & i & "]")
   mCreateDate = gSASc.SASDGetValue(rcode, "CREATE_DATETIME" & "[" & i & "]")
   mUpdateUser = gSASc.SASDGetValue(rcode, "UPDATE_USER" & "[" & i & "]")
   mUpdateDate = gSASc.SASDGetValue(rcode, "UPDATE_DATETIME" & "[" & i & "]")
   
   LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function


Private Sub FieldData()
On Error GoTo ErrHandle

   
   txtDataFrom1.Text = mDataFrom1
   txtDataTo1.Text = mDataTo1
   
   txtDataFrom2.Text = mDataFrom2
   txtDataTo2.Text = mDataTo2
   
   txtDataFrom3.Text = mDataFrom3
   txtDataTo3.Text = mDataTo3
   
   txtDataFrom4.Text = mDataFrom4
   txtDataTo4.Text = mDataTo4
   
   txtDataFrom5.Text = mDataFrom5
   txtDataTo5.Text = mDataTo5
   
   txtDataFrom6.Text = mDataFrom6
   txtDataTo6.Text = mDataTo6
   
   txtDataFrom7.Text = mDataFrom7
   txtDataTo7.Text = mDataTo7
   
   txtCreateUser.Text = mCreateUser
   txtCreateDate.Text = mCreateDate
   txtUpdateUser.Text = mUpdateUser
   txtUpdateDate.Text = mUpdateDate
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FieldData")
   Err.Raise gErrhandler.LastErrNo, "FieldData", gErrhandler.LastErrMsg
End Sub



Private Sub SetModeText()
On Error GoTo ErrHandle

   If iMode = Ready Then
      txtDataTo1.enabled = False
      txtDataTo2.enabled = False
      txtDataTo3.enabled = False
      txtDataTo4.enabled = False
      txtDataTo5.enabled = False
      txtDataTo6.enabled = False
      txtDataTo7.enabled = False
   Else
      txtDataTo1.enabled = True
      txtDataTo2.enabled = True
      txtDataTo3.enabled = True
      txtDataTo4.enabled = True
      txtDataTo5.enabled = True
      txtDataTo6.enabled = True
      txtDataTo7.enabled = True
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetModeText")
   Err.Raise gErrhandler.LastErrNo, "FieldData", gErrhandler.LastErrMsg
End Sub

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
Dim sData As String
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not ValidateData Then GoTo BEFORE_EXIT
   Call EditData

   iMode = Ready
   Call SetModeText
   
   cmdEdit.enabled = True
   cmdSave.Visible = False
   cmdCancel.Visible = False
   cmdExit.Visible = True
   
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


Private Sub cmdEdit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   iMode = edit
   Call SetModeText
   cmdEdit.enabled = False
   cmdSave.Visible = True
   cmdCancel.Visible = True
   cmdExit.Visible = False
   
   mLock.UnlockUI
   txtDataTo1.SetFocus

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

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   iMode = Ready
   
   Call FieldData
   Call SetModeText
   
   cmdEdit.enabled = True
   cmdSave.Visible = False
   cmdCancel.Visible = False
   cmdExit.Visible = True

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdClose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Unload Me

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdClose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
   ValidateData = False
   
   If Trim$(txtDataFrom1.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblDataFrom1.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtDataFrom1.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(txtDataTo1.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblDataTo1.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtDataTo1.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtDataFrom2.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblDataFrom2.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtDataFrom2.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(txtDataTo2.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblDataTo2.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtDataTo2.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtDataFrom3.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblDataFrom3.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtDataFrom3.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(txtDataTo3.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblDataTo3.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtDataTo3.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Trim$(txtDataFrom4.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblDataFrom4.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtDataFrom4.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(txtDataTo4.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblDataTo4.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtDataTo4.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtDataFrom5.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblDataFrom5.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtDataFrom5.SetFocus
      GoTo BEFORE_EXIT
   End If
      If Trim$(txtDataTo5.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblDataTo5.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtDataTo5.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtDataFrom6.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblDataFrom6.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtDataFrom6.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(txtDataTo6.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblDataTo6.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtDataTo6.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtDataFrom7.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblDataFrom7.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtDataFrom7.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(txtDataTo7.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblDataTo7.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtDataTo7.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   ValidateData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function


Private Function EditData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sCode As String, sSName As String, sStatus As String, sMark As String
Dim user_id As String
Dim sID As String
Dim sData As String
Dim RowCount As Long
Dim pData() As String
Dim pMsgDetail  As String
Dim pMsg As String
Dim pCode As String
Dim i As Long
   EditData = False
   
   RowCount = 0

   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, pSASD, "ORG_CENTER", gOrgCenter.Org_Center_Y_Code) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar_Array(gSASc, pSASD, "P126_POS_CODE", mP126Position1, RowCount) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSASc, pSASD, "TO_NAME", txtDataTo1.Text, RowCount) Then GoTo BEFORE_EXIT
   RowCount = RowCount + 1
   
   If Not SASDAddVar_Array(gSASc, pSASD, "P126_POS_CODE", mP126Position2, RowCount) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSASc, pSASD, "TO_NAME", txtDataTo2.Text, RowCount) Then GoTo BEFORE_EXIT
   RowCount = RowCount + 1
   
   If Not SASDAddVar_Array(gSASc, pSASD, "P126_POS_CODE", mP126Position3, RowCount) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSASc, pSASD, "TO_NAME", txtDataTo3.Text, RowCount) Then GoTo BEFORE_EXIT
   RowCount = RowCount + 1
   
   If Not SASDAddVar_Array(gSASc, pSASD, "P126_POS_CODE", mP126Position4, RowCount) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSASc, pSASD, "TO_NAME", txtDataTo4.Text, RowCount) Then GoTo BEFORE_EXIT
   RowCount = RowCount + 1
   
   If Not SASDAddVar_Array(gSASc, pSASD, "P126_POS_CODE", mP126Position5, RowCount) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSASc, pSASD, "TO_NAME", txtDataTo5.Text, RowCount) Then GoTo BEFORE_EXIT
   RowCount = RowCount + 1
   
   If Not SASDAddVar_Array(gSASc, pSASD, "P126_POS_CODE", mP126Position6, RowCount) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSASc, pSASD, "TO_NAME", txtDataTo6.Text, RowCount) Then GoTo BEFORE_EXIT
   RowCount = RowCount + 1
   
   If Not SASDAddVar_Array(gSASc, pSASD, "P126_POS_CODE", mP126Position7, RowCount) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSASc, pSASD, "TO_NAME", txtDataTo7.Text, RowCount) Then GoTo BEFORE_EXIT
   RowCount = RowCount + 1
   
   If Not SASDAddVar(gSASc, pSASD, "ROW_COUNT", RowCount) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", gUserName) Then GoTo BEFORE_EXIT

   If Not CallService(gSASc, "E2_UpdP126Position", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT

   pCode = gSASc.SASDGetValue(rcode, "RET_CODE")
   pMsg = gSASc.SASDGetValue(rcode, "RET_MSG")
   pMsgDetail = gSASc.SASDGetValue(rcode, "RET_MSG_TH")
   
   If pCode <> 0 Then
      Select Case val(pCode)
         Case RET_INVALID_NOT_NULL To RET_INVALID_FORMAT ' 1001-1002
            gDetail = pMsg
            Call MsgBox(GetMsg(Invalid_Data), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_DUPLICATE_DATA ' 1003
            gDetail = pMsg
            Call MsgBox(GetMsg(Duplicate_Data, pMsgDetail), vbCritical, MSG_TITLE_INFORMATION)
            GoTo BEFORE_EXIT
         Case RET_DATA_NOT_FOUND ' 1004
            gDetail = pMsg
            MsgBox GetMsg(No_Data_Found), vbExclamation, MSG_TITLE_EXCLAMATION
            GoTo BEFORE_EXIT
         Case RET_INVALID_PRECONDITION ' 1005
            gDetail = pMsg
            Call MsgBox(GetMsg(Invalid_Data, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_INVALID_DATABASE ' 1006
            gDetail = pMsg
            Call MsgBox(GetMsg(edit_Data_Fail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_OVER_MAX_LIMIT_ROW ' 1007
      End Select
   End If

   'Call Message Show Edit Data Complete
   Call GetResMsg(0, GetMsg(Edit_Data_Ready), , vbExclamation, MSG_TITLE_INFORMATION)

   mDataFrom1 = txtDataFrom1.Text
   mDataTo1 = txtDataTo1.Text
   mDataFrom2 = txtDataFrom2.Text
   mDataTo2 = txtDataTo2.Text
   mDataFrom3 = txtDataFrom3.Text
   mDataTo3 = txtDataTo3.Text
   mDataFrom4 = txtDataFrom4.Text
   mDataTo4 = txtDataTo4.Text
   mDataFrom5 = txtDataFrom5.Text
   mDataTo5 = txtDataTo5.Text
   mDataFrom6 = txtDataFrom6.Text
   mDataTo6 = txtDataTo5.Text
   mDataFrom7 = txtDataFrom7.Text
   mDataTo7 = txtDataTo7.Text
   
   
   EditData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "EditData")
   Err.Raise gErrhandler.LastErrNo, "EditData", gErrhandler.LastErrMsg
End Function

