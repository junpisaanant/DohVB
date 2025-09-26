VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS352c 
   BackColor       =   &H00FFFFFF&
   Caption         =   "ค้นหาเลขที่ใบสั่งจ่ายน้ำมันในการตัดจ่ายน้ำมัน"
   ClientHeight    =   4935
   ClientLeft      =   1245
   ClientTop       =   5220
   ClientWidth     =   8310
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   ScaleHeight     =   4935
   ScaleWidth      =   8310
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   300
      Left            =   7140
      TabIndex        =   2
      Top             =   4560
      Width           =   1100
   End
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   300
      Left            =   150
      TabIndex        =   1
      Top             =   4560
      Width           =   1100
   End
   Begin GridEX20.GridEX grd 
      Height          =   4395
      Left            =   120
      TabIndex        =   0
      Top             =   60
      Width           =   8085
      _ExtentX        =   14261
      _ExtentY        =   7752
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
      ColumnsCount    =   4
      Column(1)       =   "frmEMSS352c.frx":0000
      Column(2)       =   "frmEMSS352c.frx":0158
      Column(3)       =   "frmEMSS352c.frx":0294
      Column(4)       =   "frmEMSS352c.frx":03B4
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS352c.frx":04D4
      FormatStyle(2)  =   "frmEMSS352c.frx":0630
      FormatStyle(3)  =   "frmEMSS352c.frx":06E0
      FormatStyle(4)  =   "frmEMSS352c.frx":0794
      FormatStyle(5)  =   "frmEMSS352c.frx":086C
      FormatStyle(6)  =   "frmEMSS352c.frx":0924
      ImageCount      =   0
      PrinterProperties=   "frmEMSS352c.frx":0A04
   End
End
Attribute VB_Name = "frmEMSS352c"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const TITLE_NAME As String = "ค้นหาเลขที่ใบสั่งจ่ายน้ำมันในการตัดจ่ายน้ำมัน"
Private Const MODULE_NAME As String = "frmEMSS352c"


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

   Set frmEMSS352c = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
