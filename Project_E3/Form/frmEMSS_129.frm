VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS_129 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   5370
   ClientLeft      =   2100
   ClientTop       =   3645
   ClientWidth     =   6120
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5370
   ScaleWidth      =   6120
   Begin VB.ComboBox cboEng_id 
      Height          =   315
      ItemData        =   "frmEMSS_129.frx":0000
      Left            =   795
      List            =   "frmEMSS_129.frx":000A
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   60
      Width           =   1920
   End
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   120
      TabIndex        =   1
      Top             =   4905
      Width           =   1230
   End
   Begin VB.CommandButton cmClose 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   4800
      TabIndex        =   0
      Top             =   4905
      Width           =   1230
   End
   Begin GridEX20.GridEX grdEng 
      Height          =   3735
      Left            =   120
      TabIndex        =   3
      Top             =   510
      Width           =   5895
      _ExtentX        =   10398
      _ExtentY        =   6588
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      HideSelection   =   2
      HeaderStyle     =   3
      MethodHoldFields=   -1  'True
      AllowEdit       =   0   'False
      BorderStyle     =   2
      GroupByBoxVisible=   0   'False
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   4
      Column(1)       =   "frmEMSS_129.frx":0036
      Column(2)       =   "frmEMSS_129.frx":0196
      Column(3)       =   "frmEMSS_129.frx":02E6
      Column(4)       =   "frmEMSS_129.frx":040E
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS_129.frx":051A
      FormatStyle(2)  =   "frmEMSS_129.frx":0676
      FormatStyle(3)  =   "frmEMSS_129.frx":0726
      FormatStyle(4)  =   "frmEMSS_129.frx":07DA
      FormatStyle(5)  =   "frmEMSS_129.frx":08B2
      FormatStyle(6)  =   "frmEMSS_129.frx":096A
      ImageCount      =   0
      PrinterProperties=   "frmEMSS_129.frx":0A4A
   End
   Begin EMS.SmartTextBox txtEng 
      Height          =   315
      Left            =   2820
      TabIndex        =   5
      Top             =   60
      Width           =   3165
      _ExtentX        =   5583
      _ExtentY        =   556
      BorderStyle     =   0
      BorderColor     =   0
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
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "เรียง"
      Height          =   195
      Left            =   360
      TabIndex        =   4
      Top             =   120
      Width           =   345
   End
End
Attribute VB_Name = "frmEMSS_129"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS_129"
Private Const TITLE_NAME = "ข้อมูลรหัสเครื่องจักรกล"

Private msData() As String
Private mlRowCount As Long

Private Sub cmClose_Click()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmClose_Click")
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
   Call mLock.Init(Me)
   
   If cboEng_id.ListCount > 0 Then
      cboEng_id.listindex = 1
   End If
   Me.Caption = TITLE_NAME & " [" & ScreenNo(MODULE_NAME) & "]"
   
   Call Showdata
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Showdata()
Dim lX As Long
   
   With grdEng
      
      mlRowCount = 10
      ReDim msData(1 To 3, 1 To mlRowCount)
      
      For lX = 1 To mlRowCount
         msData(1, lX) = lX
         
         'รหัสเครื่องจักรกล
         msData(2, lX) = "0" & lX
         If lX = 1 Then msData(2, lX) = "0" & lX
         If lX = 10 Then msData(2, lX) = lX
         
      Next
      
      'ชื่อเครื่องจักรกล
      msData(3, 1) = "เครื่องเชื่อมไฟฟ้า"
      msData(3, 2) = "รถจักรยานยนต์/รถจักรยาน"
      msData(3, 3) = "เครื่องพ่นเมล็ดหญ้าหรือพ่นยา"
      msData(3, 4) = "เครื่องตัดหญ้า"
      msData(3, 5) = "เครื่องสูบน้ำ"
      msData(3, 6) = "เครื่องดูดโคลน"
      msData(3, 7) = "เครื่องดับเพลิง"
      msData(3, 8) = "เครื่องรับ-ส่งวิทยุ"
      msData(3, 9) = "เตาต้มยางพร้อมเครื่องพ่นด้วยมือ"
      msData(3, 10) = "เครื่องอัดลมขนาดใหญ่"
      
      
      .ItemCount = mlRowCount
      .Rebind
      
   End With
   
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set frmEMSS_129 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub GridEng_UnboundReadData(ByVal RowIndex As Long, ByVal Bookmark As Variant, ByVal Values As GridEX20.JSRowData)
Dim lX As Long
   
   For lX = 1 To 3
      Values(lX) = msData(lX, RowIndex)
   Next
   
End Sub
