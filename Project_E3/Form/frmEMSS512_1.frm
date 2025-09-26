VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmEMSS512_1 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Form1"
   ClientHeight    =   5895
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   8415
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5895
   ScaleWidth      =   8415
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame3 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00FF0000&
      Height          =   585
      Left            =   1095
      TabIndex        =   12
      Top             =   5290
      Visible         =   0   'False
      Width           =   4785
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   60
         TabIndex        =   6
         TabStop         =   0   'False
         Top             =   180
         Width           =   4635
         _ExtentX        =   8176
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
   Begin VB.CommandButton cmdPrint 
      Caption         =   "นำลงไฟล์"
      Height          =   375
      Left            =   15
      TabIndex        =   5
      Top             =   5405
      Width           =   1000
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   7315
      TabIndex        =   7
      Top             =   5405
      Width           =   1000
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   1095
      Left            =   15
      TabIndex        =   8
      Top             =   0
      Width           =   8300
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Left            =   3045
         TabIndex        =   1
         TabStop         =   0   'False
         Top             =   225
         Width           =   2685
         _ExtentX        =   4736
         _ExtentY        =   556
         BackColor       =   14737632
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
      Begin EMS.SmartTextBox txtOrgCode 
         Height          =   315
         Left            =   2325
         TabIndex        =   0
         TabStop         =   0   'False
         Top             =   225
         Width           =   675
         _ExtentX        =   1191
         _ExtentY        =   556
         BackColor       =   14737632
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
      Begin EMS.SmartTextBox txtMonth 
         Height          =   315
         Left            =   2325
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   585
         Width           =   1125
         _ExtentX        =   1984
         _ExtentY        =   556
         BackColor       =   14737632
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
      Begin EMS.SmartTextBox txtYear 
         Height          =   315
         Left            =   4875
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   585
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   556
         Alignment       =   2
         BackColor       =   14737632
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
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "พ.ศ."
         Height          =   195
         Left            =   4470
         TabIndex        =   11
         Top             =   645
         Width           =   330
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เดือนที่คำนวณ"
         Height          =   195
         Left            =   1260
         TabIndex        =   10
         Top             =   645
         Width           =   1020
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ศูนย์เครื่องจักรกล"
         Height          =   195
         Left            =   1020
         TabIndex        =   9
         Top             =   285
         Width           =   1260
      End
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4080
      Left            =   15
      TabIndex        =   4
      Top             =   1155
      Width           =   8300
      _ExtentX        =   14631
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
      FormatStyle(1)  =   "frmEMSS512_1.frx":0000
      FormatStyle(2)  =   "frmEMSS512_1.frx":00E0
      FormatStyle(3)  =   "frmEMSS512_1.frx":023C
      FormatStyle(4)  =   "frmEMSS512_1.frx":02EC
      FormatStyle(5)  =   "frmEMSS512_1.frx":03A0
      FormatStyle(6)  =   "frmEMSS512_1.frx":0478
      FormatStyle(7)  =   "frmEMSS512_1.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmEMSS512_1.frx":0550
   End
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   5880
      Top             =   5340
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      Filter          =   "*.txt"
   End
End
Attribute VB_Name = "frmEMSS512_1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS512_1"
Private Const SCREEN_ID = "EMSS512_1"
Private Const TITLE_NAME = "รายการเอกสารที่ยังไม่ปิดงาน"

Private mOrgCode As String
Private mOrgName As String
Private mMonth As String
Private mYear As String
Private mOrgId As String

Private mCArray As CGrdArray
Private mCGridEX As CGridEX

Public Property Set DataArray(pArray As CGrdArray)
   Set mCArray = pArray
End Property
Public Property Let OrgCode(value As String)
   mOrgCode = value
End Property
Public Property Let OrgName(value As String)
   mOrgName = value
End Property
Public Property Let Year(value As String)
   mYear = value
End Property
Public Property Let Month(value As String)
   mMonth = value
End Property

Private Sub InitGrid()
On Error GoTo ErrHandle

   Dim i As Long
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   
   Set mCGridEX = New CGridEX
   Call Grid_Init_Default(grdData, True, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 8, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ระบบงาน", 12, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่เอกสาร", 15, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เอกสาร", 23, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 20, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทเอกสาร", 20, jgexAlignLeft)

   m_TotalWidth = 100

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   
   Call mCGridEX.InitObject(grdData, mCArray, , False)

   grdData.AllowEdit = False
   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True

BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
    err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub cmdClose_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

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
    
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   txtToFile.Text = gAppPathReport & TITLE_NAME & " เดือน " & txtMonth.Text & "_" & txtYear.Text & ".csv"
   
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
   ColumnName(1) = "ระบบงาน"
   ColumnName(2) = "วันที่เอกสาร"
   ColumnName(3) = "เลขที่เอกสาร"
   ColumnName(4) = "หมายเลขเครื่องจักรกล"
   ColumnName(5) = "ประเภทเอกสาร"
   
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
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Me.Caption = TITLE_NAME & space(1) & "[" & SCREEN_ID & "]"
'   Set mCArray = New CgrdArray
'   Set mCGridEX = New CGridEX
   Call InitForm_Style(Me, True, True, True)
   Call InitGrid
   
   txtOrgCode.Text = mOrgCode
   txtOrgName.Text = mOrgName
   txtMonth.Text = mMonth
   txtYear.Text = mYear
   mCGridEX.Rebind
   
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
