VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmEMSS285 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Form1"
   ClientHeight    =   5895
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   6735
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5895
   ScaleWidth      =   6735
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame3 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00FF0000&
      Height          =   585
      Left            =   1095
      TabIndex        =   11
      Top             =   5290
      Visible         =   0   'False
      Width           =   4065
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   60
         TabIndex        =   12
         TabStop         =   0   'False
         Top             =   180
         Width           =   3915
         _ExtentX        =   6906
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
      TabIndex        =   10
      Top             =   5405
      Width           =   1000
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   5715
      TabIndex        =   1
      Top             =   5405
      Width           =   1000
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   1095
      Left            =   15
      TabIndex        =   0
      Top             =   0
      Width           =   6700
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Left            =   2160
         TabIndex        =   3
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
         Left            =   1440
         TabIndex        =   4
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
      Begin EMS.SmartTextBox txtMOnth 
         Height          =   315
         Left            =   1440
         TabIndex        =   6
         TabStop         =   0   'False
         Top             =   585
         Width           =   915
         _ExtentX        =   1614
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
         Left            =   3990
         TabIndex        =   8
         TabStop         =   0   'False
         Top             =   585
         Width           =   855
         _ExtentX        =   1508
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
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "พ.ศ."
         Height          =   195
         Left            =   3585
         TabIndex        =   9
         Top             =   645
         Width           =   330
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เดือน"
         Height          =   195
         Left            =   1005
         TabIndex        =   7
         Top             =   645
         Width           =   390
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ศูนย์เครื่องจักรกล"
         Height          =   195
         Left            =   135
         TabIndex        =   5
         Top             =   285
         Width           =   1260
      End
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4080
      Left            =   15
      TabIndex        =   2
      Top             =   1155
      Width           =   6700
      _ExtentX        =   11827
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
      FormatStyle(1)  =   "frmEMSS285.frx":0000
      FormatStyle(2)  =   "frmEMSS285.frx":00E0
      FormatStyle(3)  =   "frmEMSS285.frx":023C
      FormatStyle(4)  =   "frmEMSS285.frx":02EC
      FormatStyle(5)  =   "frmEMSS285.frx":03A0
      FormatStyle(6)  =   "frmEMSS285.frx":0478
      FormatStyle(7)  =   "frmEMSS285.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmEMSS285.frx":0550
   End
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   5160
      Top             =   5340
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      Filter          =   "*.txt"
   End
End
Attribute VB_Name = "frmEMSS285"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS285"
Private Const SCREEN_ID = "EMSS285"
Private Const TITLE_NAME = "สรุปเครื่องจักรกลที่ไม่มีรายงานการใช้งาน"

Private Const CONS_SEQ = 0
Private Const CONS_DOH_DATE = 1
Private Const CONS_DOH_NO = 2
Private Const CONS_DOC_NO = 3
Private Const CONS_RENT_TYPE = 4
Private Const CONS_DOH_ID = 5
Private Const CONS_COL_COUNT = 6
Private mOrgCode As String
Private mOrgName As String
Private mMonth As String
Private mYear As String
Private mOrgId As String
Private msData() As String
Private mlRowCount As Long
Private m_lMousePointer As Long
Private mCArray As CgrdArray
Private mCGridEX As CGridEX
Private COL As Integer

Public Property Set dataArray(pArray As CgrdArray)
   Set mCArray = pArray
End Property

Public Property Let ORG_CODE(value As String)
   mOrgCode = value
End Property
Public Property Let ORG_ID(value As String)
   mOrgId = value
End Property
Public Property Let ORG_NAME(value As String)
   mOrgName = value
End Property
Public Property Let YEAR(value As String)
   mYear = value
End Property
Public Property Let month(value As String)
   mMonth = value
End Property

Private Sub LoadData()
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pData() As String
Dim cls As clsPipeData
Dim RowCount As Long
Dim i As Long
   
   pSASD = gSaSc.SASDAlloc
   'Input Data
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENT_ORG_ID", mOrgId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CENTER", gUser.Org_Center) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "YEAR_MONTH", GetYearMonth(mYear, mMonth)) Then GoTo BEFORE_EXIT


   If Not CallService(gSaSc, "E2_LstDohIdNoEC1", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT) Then
      Me.Hide
      GoTo BEFORE_EXIT
   End If
 
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   
   sData = SASDGetValue(gSaSc, rcode, "ROW_COUNT")
   RowCount = val(sData)
   If RowCount < 1 Then
        cmdPrint.Enabled = False
        GoTo BEFORE_EXIT
   End If
   
   Set cls = New clsPipeData
   If Not cls.init(gSaSc, ColumnPipe, RowCount, CONS_COL_COUNT, rcode) Then GoTo BEFORE_EXIT

   Call cls.SetValue(CONS_DOH_ID, "DOH_ID")
   Call cls.SetValue(CONS_DOH_NO, "DOH_NO")
   Call cls.SetValue(CONS_DOH_DATE, "DOH_DATE")
   Call cls.SetValue(CONS_DOC_NO, "DOC_NO")
   Call cls.SetValue(CONS_RENT_TYPE, "RENT_TYPE")
   mCArray.Clear
   For i = 1 To RowCount
      ReDim pData(CONS_COL_COUNT) As String
      pData(CONS_SEQ) = i
      pData(CONS_DOH_DATE) = ThaiDate(cls.GetValue(CONS_DOH_DATE))
      pData(CONS_DOH_NO) = Format_Machine(cls.GetValue(CONS_DOH_NO))
      pData(CONS_DOC_NO) = cls.GetValue(CONS_DOC_NO)
      pData(CONS_RENT_TYPE) = cls.GetValue(CONS_RENT_TYPE)
      pData(CONS_DOH_ID) = cls.GetValue(CONS_DOH_ID)
      mCArray.Add pData
   Next i
   
   mCGridEX.Rebind
   cmdPrint.Enabled = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Sub
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "loadData")
   Err.Raise gErrhandler.LastErrNo, "loadData", gErrhandler.LastErrMsg
End Sub

Private Function GetYearMonth(YEAR As String, longMonthonth As String) As String
On Error GoTo ErrHandle
Dim month
   GetYearMonth = ""
   month = CThaiLongToMonthNumber(Trim$(longMonthonth))
   
   If Len(month) <> 2 Then month = "0" & month
   
   GetYearMonth = Trim$(YEAR) & month
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetYearMonth")
   Err.Raise gErrhandler.LastErrNo, "GetYearMonth", gErrhandler.LastErrMsg
End Function

Private Sub InitGrid()
On Error GoTo ErrHandle
Dim i As Long
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
'Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)
   
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 6, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่สัญญาเช่า / ใช้", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภท", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ID", 6, jgexAlignCenter, , , False)

   m_TotalWidth = 43

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   

   Call mCArray.init(CONS_COL_COUNT)
   Call mCGridEX.InitObject(grdData, mCArray, , False)
   Call mCGridEX.Rebind
   
   grdData.Columns(CONS_SEQ + 1).Width = 750
   grdData.Columns(CONS_DOH_DATE + 1).Width = 1150
   grdData.Columns(CONS_DOH_NO + 1).Width = 1900
   grdData.Columns(CONS_DOC_NO + 1).Width = 1550
   grdData.Columns(CONS_RENT_TYPE + 1).Width = 750


   grdData.AllowEdit = False
   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True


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
   
   txtToFile.Text = gAppPathReport & "เครื่องจักรฯที่ไม่มีรายงานการใช้ เดือน " & txtMOnth.Text & "_" & txtYear.Text & ".csv"
   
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
   ColumnName(1) = "วันที่"
   ColumnName(2) = "หมายเลขเครื่องจักรกล"
   ColumnName(3) = "เลขที่สัญญาเช่า / ใช้"
   ColumnName(4) = "ประเภท"
   ColumnName(5) = "DOH_ID"
   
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
'   Set mCArray = New CgrdArray
'   Set mCGridEX = New CGridEX
   Call InitForm_Style(Me, True, True, True)
   Call InitGrid
   txtOrgName.Text = mOrgName
   txtOrgCode.Text = mOrgCode
   txtYear.Text = mYear
   txtMOnth.Text = mMonth
'   Call LoadData
   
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
