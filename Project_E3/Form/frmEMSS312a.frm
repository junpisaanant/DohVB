VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS312a 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   $"frmEMSS312a.frx":0000
   ClientHeight    =   6150
   ClientLeft      =   2640
   ClientTop       =   3285
   ClientWidth     =   6240
   ControlBox      =   0   'False
   LinkTopic       =   "Form2"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6150
   ScaleWidth      =   6240
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdFind 
      Caption         =   "ค้นหา"
      Height          =   300
      Left            =   5580
      TabIndex        =   6
      Top             =   300
      Width           =   615
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   300
      Left            =   60
      TabIndex        =   1
      Top             =   5760
      Width           =   1100
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   300
      Left            =   5100
      TabIndex        =   0
      Top             =   5760
      Width           =   1100
   End
   Begin EMS.SmartTextBox txtBrandID 
      Height          =   315
      Left            =   480
      TabIndex        =   2
      Top             =   300
      Width           =   615
      _ExtentX        =   1085
      _ExtentY        =   556
      BackColor       =   12632319
      BorderStyle     =   0
      BorderColor     =   0
      DisableBackColor=   14936298
      DisableForeColor=   0
      MaxValue        =   0
      MaxLength       =   0
      ScrollBars      =   0
      TabOnEnter      =   0   'False
      Text            =   ""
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
   Begin EMS.SmartTextBox txtBrandName 
      Height          =   315
      Left            =   1080
      TabIndex        =   3
      Top             =   300
      Width           =   2895
      _ExtentX        =   5106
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
   Begin EMS.SmartTextBox txtRelease 
      Height          =   315
      Left            =   4020
      TabIndex        =   4
      Top             =   300
      Width           =   1515
      _ExtentX        =   2672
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
   Begin GridEX20.GridEX grd 
      Height          =   5055
      Left            =   60
      TabIndex        =   5
      Top             =   660
      Width           =   6135
      _ExtentX        =   10821
      _ExtentY        =   8916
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
      Column(1)       =   "frmEMSS312a.frx":0028
      Column(2)       =   "frmEMSS312a.frx":0160
      Column(3)       =   "frmEMSS312a.frx":025C
      Column(4)       =   "frmEMSS312a.frx":0360
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS312a.frx":0458
      FormatStyle(2)  =   "frmEMSS312a.frx":05B4
      FormatStyle(3)  =   "frmEMSS312a.frx":0664
      FormatStyle(4)  =   "frmEMSS312a.frx":0718
      FormatStyle(5)  =   "frmEMSS312a.frx":07F0
      FormatStyle(6)  =   "frmEMSS312a.frx":08A8
      ImageCount      =   0
      PrinterProperties=   "frmEMSS312a.frx":0988
   End
   Begin VB.Label lblInfo 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "เพิ่มยี่ห้อ-รุ่น สำหรับรูปแบบบริการ"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   375
      Left            =   60
      TabIndex        =   7
      Top             =   60
      Width           =   6135
   End
End
Attribute VB_Name = "frmEMSS312a"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const TITLE_NAME As String = "เพิ่มยี่ห้อ-รุ่น สำหรับรูปแแบบริการ"
Private Const MODULE_NAME As String = "frmEMSS312a"
Private mLock As New clsLockUI

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle

   'Me.Hide
   Unload Me ': frmMain.lblScreenName.Caption = "*" 'แก้ปัญหาเฉพาะหน้า Tab หาย
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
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

Private Sub Form_Load()
On Error GoTo ErrHandle

   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   
   Me.Caption = TITLE_NAME & " [" & ScreenNo(MODULE_NAME) & "]"

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub GridEX1_ColResize(ByVal ColIndex As Integer, ByVal NewColWidth As Long, ByVal Cancel As GridEX20.JSRetBoolean)
'   lblInfo.Caption = "[" & ColIndex & "]<" & NewColWidth & ">"
   Select Case ColIndex
      Case 1
         txtBrandID.Left = grd.Left + NewColWidth
      Case 2
         txtBrandID.Width = NewColWidth
      Case 3
         txtBrandName.Width = NewColWidth
      Case 4
         txtRelease.Width = NewColWidth
   End Select
   txtBrandName.Left = txtBrandID.Left + txtBrandID.Width
    txtRelease.Left = txtBrandName.Left + txtBrandName.Width
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set frmEMSS312a = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
