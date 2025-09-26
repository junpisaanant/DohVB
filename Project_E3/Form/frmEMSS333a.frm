VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS333a 
   Caption         =   "ค้นหาเลขที่อ้างอิงการสั่งการซ่อมบำรุง"
   ClientHeight    =   4935
   ClientLeft      =   1605
   ClientTop       =   3690
   ClientWidth     =   8310
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   4935
   ScaleWidth      =   8310
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   300
      Left            =   7140
      TabIndex        =   5
      Top             =   4560
      Width           =   1100
   End
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   300
      Left            =   120
      TabIndex        =   4
      Top             =   4560
      Width           =   1100
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ค้นหา"
      Height          =   1395
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   8055
      Begin VB.CommandButton cmdMachineID 
         Caption         =   "..."
         Height          =   300
         Left            =   3420
         TabIndex        =   14
         Top             =   960
         Width           =   300
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   1
         Left            =   5040
         Style           =   1  'Graphical
         TabIndex        =   11
         Top             =   600
         Width           =   300
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   0
         Left            =   3060
         Style           =   1  'Graphical
         TabIndex        =   8
         Top             =   600
         Width           =   300
      End
      Begin VB.CommandButton cmdFind 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   6780
         TabIndex        =   6
         Top             =   240
         Width           =   1100
      End
      Begin EMS.SmartTextBox txtP608ID 
         Height          =   315
         Left            =   1740
         TabIndex        =   1
         Top             =   240
         Width           =   1635
         _ExtentX        =   2884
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
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   0
         Left            =   1740
         TabIndex        =   9
         Top             =   600
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   1
         Left            =   3720
         TabIndex        =   12
         Top             =   600
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskMachineID 
         Height          =   300
         Left            =   1740
         TabIndex        =   15
         Top             =   960
         Width           =   1635
         _ExtentX        =   2884
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   18
         Mask            =   "##-#####-####-##-#"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtP405ID 
         Height          =   315
         Left            =   4440
         TabIndex        =   17
         Top             =   240
         Width           =   1635
         _ExtentX        =   2884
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
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   6780
         TabIndex        =   7
         Top             =   600
         Width           =   1100
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่ พ.4-05"
         Height          =   255
         Left            =   3480
         TabIndex        =   18
         Top             =   240
         Width           =   915
      End
      Begin VB.Label lblMachineID 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเลขเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   0
         TabIndex        =   16
         Top             =   960
         Width           =   1605
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         Height          =   255
         Index           =   1
         Left            =   3420
         TabIndex        =   13
         Top             =   600
         Width           =   255
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ พ.6-01"
         Height          =   255
         Index           =   0
         Left            =   360
         TabIndex        =   10
         Top             =   600
         Width           =   1335
      End
      Begin VB.Label lblP608ID 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่ พ.6-01"
         Height          =   255
         Left            =   720
         TabIndex        =   2
         Top             =   240
         Width           =   975
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   2895
      Left            =   120
      TabIndex        =   3
      Top             =   1560
      Width           =   8085
      _ExtentX        =   14261
      _ExtentY        =   5106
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
      ColumnsCount    =   6
      Column(1)       =   "frmEMSS333a.frx":0000
      Column(2)       =   "frmEMSS333a.frx":014C
      Column(3)       =   "frmEMSS333a.frx":0254
      Column(4)       =   "frmEMSS333a.frx":035C
      Column(5)       =   "frmEMSS333a.frx":0490
      Column(6)       =   "frmEMSS333a.frx":05AC
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS333a.frx":06C4
      FormatStyle(2)  =   "frmEMSS333a.frx":0820
      FormatStyle(3)  =   "frmEMSS333a.frx":08D0
      FormatStyle(4)  =   "frmEMSS333a.frx":0984
      FormatStyle(5)  =   "frmEMSS333a.frx":0A5C
      FormatStyle(6)  =   "frmEMSS333a.frx":0B14
      ImageCount      =   0
      PrinterProperties=   "frmEMSS333a.frx":0BF4
   End
End
Attribute VB_Name = "frmEMSS333a"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const TITLE_NAME As String = "ค้นหาเลขที่อ้างอิงการสั่งการซ่อมบำรุง"
Private Const MODULE_NAME As String = "frmEMSS333a"
Private mLock As clsLockUI

Private Sub cmdClear_Click()
On Error GoTo ErrHandle

   txtP405ID.Text = ""
   txtP608ID.Text = ""
   mskDate(0).Text = "__/__/____"
   mskDate(1).Text = "__/__/____"
   mskMachineID.Text = "__/__/____"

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

Private Sub cmdDate_Click(index As Integer)
On Error GoTo ErrHandle

   Call ClickCalendar(mskDate(index))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Click")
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

Private Sub cmdMachineID_Click()
On Error GoTo ErrHandle

   frmEMSS_301.show vbModal
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdMachineID_Click")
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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set frmEMSS333a = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
