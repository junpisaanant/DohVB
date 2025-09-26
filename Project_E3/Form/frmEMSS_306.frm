VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS_306 
   BackColor       =   &H00FFFFFF&
   Caption         =   "ค้นหาหน่วยงาน"
   ClientHeight    =   4935
   ClientLeft      =   4005
   ClientTop       =   3570
   ClientWidth     =   5775
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   4935
   ScaleWidth      =   5775
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      ForeColor       =   &H00000000&
      Height          =   1065
      Left            =   60
      TabIndex        =   3
      Top             =   60
      Width           =   5655
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   4215
         TabIndex        =   5
         Top             =   645
         Width           =   1335
      End
      Begin VB.CommandButton cmdFind 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   4215
         TabIndex        =   4
         Top             =   285
         Width           =   1335
      End
      Begin EMS.SmartTextBox txtID 
         Height          =   315
         Left            =   1200
         TabIndex        =   6
         Top             =   300
         Width           =   1875
         _ExtentX        =   3307
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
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
      Begin EMS.SmartTextBox txtName 
         Height          =   315
         Left            =   1200
         TabIndex        =   7
         Top             =   660
         Width           =   2880
         _ExtentX        =   5080
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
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
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ชื่อหน่วยงาน"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   180
         TabIndex        =   9
         Top             =   660
         Width           =   945
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "รหัสหน่วยงาน"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   180
         TabIndex        =   8
         Top             =   300
         Width           =   975
      End
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   300
      Left            =   4560
      TabIndex        =   2
      Top             =   4560
      Width           =   1100
   End
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   300
      Left            =   120
      TabIndex        =   1
      Top             =   4560
      Width           =   1100
   End
   Begin GridEX20.GridEX grdData 
      Height          =   3255
      Left            =   120
      TabIndex        =   0
      Top             =   1200
      Width           =   5565
      _ExtentX        =   9816
      _ExtentY        =   5741
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      MethodHoldFields=   -1  'True
      AllowColumnDrag =   0   'False
      ForeColorInfoText=   8421504
      BackColorInfoText=   14737632
      ForeColorHeader =   0
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      BackColorGBBox  =   8421504
      BackColorHeader =   14737632
      DataMode        =   99
      GridLinesColor  =   8421504
      BackColorBkg    =   16777215
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "frmEMSS_306.frx":0000
      Column(2)       =   "frmEMSS_306.frx":012C
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS_306.frx":0234
      FormatStyle(2)  =   "frmEMSS_306.frx":036C
      FormatStyle(3)  =   "frmEMSS_306.frx":041C
      FormatStyle(4)  =   "frmEMSS_306.frx":04D0
      FormatStyle(5)  =   "frmEMSS_306.frx":0584
      FormatStyle(6)  =   "frmEMSS_306.frx":063C
      ImageCount      =   0
      PrinterProperties=   "frmEMSS_306.frx":071C
   End
End
Attribute VB_Name = "frmEMSS_306"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const TITLE_NAME As String = "ข้อมูลหน่วยงาน"
Private Const MODULE_NAME As String = "frmEMSS_306"
Private mLock As clsLockUI

Private Sub cmdClear_Click()
On Error GoTo ErrHandle

   txtID.Text = ""
   txtName.Text = ""
   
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

   Unload Me
   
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
   Call CenterForm(Me)
   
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

   Set mLock = New clsLockUI
   Set frmEMSS_306 = Nothing
   
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   
   Me.Caption = TITLE_NAME & " [" & SCREENNO(MODULE_NAME) & "]"

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
