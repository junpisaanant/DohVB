VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS352a 
   BackColor       =   &H00FFFFFF&
   Caption         =   "เปรียบเทียบจำนวนน้ำมันคงเหลือ"
   ClientHeight    =   4935
   ClientLeft      =   1905
   ClientTop       =   3930
   ClientWidth     =   8310
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   4935
   ScaleWidth      =   8310
   Begin VB.CommandButton cmdOK 
      Caption         =   "ปรับปรุง"
      Height          =   300
      Left            =   120
      TabIndex        =   4
      Top             =   4560
      Width           =   1100
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "ยกเลิก"
      Height          =   300
      Left            =   7140
      TabIndex        =   1
      Top             =   4560
      Width           =   1100
   End
   Begin GridEX20.GridEX grd 
      Height          =   4035
      Left            =   120
      TabIndex        =   0
      Top             =   420
      Width           =   8085
      _ExtentX        =   14261
      _ExtentY        =   7117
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
      ColumnsCount    =   5
      Column(1)       =   "frmEMSS352a.frx":0000
      Column(2)       =   "frmEMSS352a.frx":0148
      Column(3)       =   "frmEMSS352a.frx":026C
      Column(4)       =   "frmEMSS352a.frx":0384
      Column(5)       =   "frmEMSS352a.frx":04C0
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS352a.frx":05D8
      FormatStyle(2)  =   "frmEMSS352a.frx":0734
      FormatStyle(3)  =   "frmEMSS352a.frx":07E4
      FormatStyle(4)  =   "frmEMSS352a.frx":0898
      FormatStyle(5)  =   "frmEMSS352a.frx":0970
      FormatStyle(6)  =   "frmEMSS352a.frx":0A28
      ImageCount      =   0
      PrinterProperties=   "frmEMSS352a.frx":0B08
   End
   Begin EMS.SmartTextBox txtP607 
      Height          =   300
      Left            =   1170
      TabIndex        =   2
      Top             =   60
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   556
      BorderStyle     =   0
      BorderColor     =   0
      DisableBackColor=   14936298
      DisableForeColor=   0
      MaxValue        =   0
      MaxLength       =   0
      MultiLine       =   -1  'True
      ScrollBars      =   0
      TabOnEnter      =   0   'False
      Text            =   " "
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
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "อ้างอิง พ.6-07"
      Height          =   255
      Left            =   120
      TabIndex        =   3
      Top             =   90
      Width           =   975
   End
End
Attribute VB_Name = "frmEMSS352a"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const TITLE_NAME As String = "เปรียบเทียบจำนวนน้ำมันคงเหลือ"
Private Const MODULE_NAME As String = "frmEMSS352a"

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

Private Sub cmdOK_Click()
On Error GoTo ErrHandle
   
   Unload Me
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdOK_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle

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

   Set frmEMSS352 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
