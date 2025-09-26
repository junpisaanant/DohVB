VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS311a 
   Caption         =   "สำเนารูปแบบบริการ [EMSS311_1]"
   ClientHeight    =   4935
   ClientLeft      =   3690
   ClientTop       =   4215
   ClientWidth     =   5775
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   4935
   ScaleWidth      =   5775
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   300
      Left            =   4560
      TabIndex        =   6
      Top             =   4560
      Width           =   1100
   End
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   300
      Left            =   120
      TabIndex        =   5
      Top             =   4560
      Width           =   1100
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "สำเนารูปแบบบริการจาก"
      Height          =   1095
      Left            =   120
      TabIndex        =   7
      Top             =   120
      Width           =   5535
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   4320
         TabIndex        =   3
         Top             =   600
         Width           =   1100
      End
      Begin VB.CommandButton cmdFind 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   4320
         TabIndex        =   2
         Top             =   240
         Width           =   1100
      End
      Begin EMS.SmartTextBox txtServiceType 
         Height          =   315
         Left            =   1560
         TabIndex        =   0
         Top             =   240
         Width           =   2415
         _ExtentX        =   4260
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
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
      Begin EMS.SmartTextBox txtServiceName 
         Height          =   315
         Left            =   1560
         TabIndex        =   1
         Top             =   600
         Width           =   2415
         _ExtentX        =   4260
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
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
      Begin VB.Label Label10 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ชื่อ"
         Height          =   375
         Left            =   120
         TabIndex        =   9
         Top             =   600
         Width           =   1215
      End
      Begin VB.Label Label8 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสรูปแบบบริการ"
         Height          =   375
         Left            =   120
         TabIndex        =   8
         Top             =   240
         Width           =   1455
      End
   End
   Begin GridEX20.GridEX grd 
      Height          =   3135
      Left            =   120
      TabIndex        =   4
      Top             =   1320
      Width           =   5565
      _ExtentX        =   9816
      _ExtentY        =   5530
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      MethodHoldFields=   -1  'True
      AllowColumnDrag =   0   'False
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "frmEMSS311a.frx":0000
      Column(2)       =   "frmEMSS311a.frx":0134
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS311a.frx":0254
      FormatStyle(2)  =   "frmEMSS311a.frx":03B0
      FormatStyle(3)  =   "frmEMSS311a.frx":0460
      FormatStyle(4)  =   "frmEMSS311a.frx":0514
      FormatStyle(5)  =   "frmEMSS311a.frx":05EC
      FormatStyle(6)  =   "frmEMSS311a.frx":06A4
      ImageCount      =   0
      PrinterProperties=   "frmEMSS311a.frx":0784
   End
End
Attribute VB_Name = "frmEMSS311a"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const TITLE_NAME As String = "สำเนารูปแแบบริการ"
Private Const MODULE_NAME As String = "frmEMSS311a"
Private mLock As clsLockUI

Private Sub cmdClear_Click()
On Error GoTo ErrHandle
   
   txtServiceName.Text = ""
   txtServiceType.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClose_Click()
On Error GoTo ErrHandle
   
   Me.Hide
   Unload Me: frmMain.lblScreenName.Caption = "*" 'แก้ปัญหาเฉพาะหน้า Tab หาย
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdFind_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFind_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSelect_Click()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSelect_Click")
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
   Me.Caption = TITLE_NAME & " [" & SCREENNO(MODULE_NAME) & "]"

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
   Set frmEMSS311a = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
