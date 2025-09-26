VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmEMSS294_3 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "ข้อมูลเครื่องจักรกลที่มีมิเตอร์ไม่ถูกต้อง [frmEMSS294_3]"
   ClientHeight    =   4875
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   9030
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4875
   ScaleWidth      =   9030
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   7980
      TabIndex        =   3
      Top             =   4365
      Width           =   1000
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "นำลงไฟล์"
      Height          =   375
      Left            =   60
      TabIndex        =   2
      Top             =   4365
      Width           =   1000
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00FF0000&
      Height          =   585
      Left            =   1080
      TabIndex        =   0
      Top             =   4260
      Visible         =   0   'False
      Width           =   6345
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   60
         TabIndex        =   1
         TabStop         =   0   'False
         Top             =   180
         Width           =   6225
         _ExtentX        =   10980
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   14737632
         DisableForeColor=   16777215
         Locked          =   -1  'True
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
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4080
      Left            =   30
      TabIndex        =   4
      Top             =   120
      Width           =   8955
      _ExtentX        =   15796
      _ExtentY        =   7197
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      TabKeyBehavior  =   1
      HideSelection   =   2
      HeaderStyle     =   3
      MethodHoldFields=   -1  'True
      AllowEdit       =   0   'False
      BorderStyle     =   2
      GroupByBoxVisible=   0   'False
      RowHeaders      =   -1  'True
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmEMSS294_3.frx":0000
      FormatStyle(2)  =   "frmEMSS294_3.frx":00E0
      FormatStyle(3)  =   "frmEMSS294_3.frx":023C
      FormatStyle(4)  =   "frmEMSS294_3.frx":02EC
      FormatStyle(5)  =   "frmEMSS294_3.frx":03A0
      FormatStyle(6)  =   "frmEMSS294_3.frx":0478
      FormatStyle(7)  =   "frmEMSS294_3.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmEMSS294_3.frx":0550
   End
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   6585
      Top             =   4305
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      Filter          =   "*.txt"
   End
End
Attribute VB_Name = "frmEMSS294_3"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS294_3"
Private Const SCREEN_ID = "EMSS294_3"
Private Const TITLE_NAME = "ข้อมูลเครื่องจักรกลที่ มีมิเตอร์ไม่ถูกต้อง"

Private Const CONS_COL_COUNT = 3

Private msData() As String
Private mlRowCount As Long
Private mCArray As CgrdArray
Private mCGridEX As CGridEX

Public Property Set dataArray(pArray As CgrdArray)
   Set mCArray = pArray
End Property

Private Sub InitGrid()
On Error GoTo ErrHandle
Dim i As Long
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX

   Call Grid_Init_Default(grdData, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 6, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายละเอียดข้อผิดพลาด", 30, jgexAlignLeft)

   m_TotalWidth = 38

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   
   Call mCArray.init(CONS_COL_COUNT)
   Call mCGridEX.InitObject(grdData, mCArray, , False)
   
'   grdData.Columns(1).Width = 750
'   grdData.Columns(2).Width = 1800
'   grdData.Columns(3).Width = 4500
   grdData.Columns(1).Width = 450
   grdData.Columns(2).Width = 1300
   grdData.Columns(3).Width = 4500

   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True
   mCGridEX.Rebind
   grdData.ColumnAutoResize = True
    
BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
    Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub cmdClose_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set mCArray = Nothing
   
   Me.Hide
      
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

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle

  Dim sCondition As String
  Dim sFileName As String
  Dim ColumnName(0 To 5) As String
    
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   txtToFile.Text = gAppPathReport & "ข้อมูลเครื่องจักรกลทั่ มีมิเตอร์ไม่ถูกต้อง" & ".csv"
   
   If Not SelectFileDialog(cmdDialog, txtToFile) Then
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtToFile.Text) <> "" Then
         If Not ValidateFileName(txtToFile.Text) Then
            mLock.UnlockUI
            GoTo BEFORE_EXIT
         End If
   Else
         Call GetResMsg(0, GetMsg(Missing_Data, " ที่อยู่ไฟล์ "), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         GoTo BEFORE_EXIT
   End If
    
   sFileName = Trim$(txtToFile.Text)

   ColumnName(0) = "ลำดับที่"
   ColumnName(1) = "หมายเลขเครื่องจักรกล"
   ColumnName(2) = "รายละเอียดข้อผิดพลาด"
   
   If Not ExportFile.ExportFile(sFileName, ColumnName, mCArray) Then GoTo BEFORE_EXIT
   MsgBox "นำลงไฟล์ข้อมูลเรียบร้อยแล้ว", vbOKOnly, MSG_TITLE_INFORMATION
   

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrint_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
 Set mLock = New clsLockUI
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
   Call InitForm_Style(Me, True, True, True)
   Call InitGrid
   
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

