VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS532 
   BackColor       =   &H80000014&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7350
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11865
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7350
   ScaleWidth      =   11865
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   8760
      TabIndex        =   7
      Top             =   6680
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6555
      Left            =   0
      TabIndex        =   9
      Top             =   0
      Width           =   11715
      Begin GridEX20.GridEX grdData 
         Height          =   4275
         Left            =   240
         TabIndex        =   0
         Top             =   225
         Width           =   11205
         _ExtentX        =   19764
         _ExtentY        =   7541
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         PreviewRowLines =   3
         TabKeyBehavior  =   1
         ColumnAutoResize=   -1  'True
         HeaderStyle     =   2
         MethodHoldFields=   -1  'True
         SelectionStyle  =   1
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         ItemCount       =   1
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmACCS532.frx":0000
         FormatStyle(2)  =   "frmACCS532.frx":015C
         FormatStyle(3)  =   "frmACCS532.frx":020C
         FormatStyle(4)  =   "frmACCS532.frx":02C0
         FormatStyle(5)  =   "frmACCS532.frx":0398
         FormatStyle(6)  =   "frmACCS532.frx":0450
         FormatStyle(7)  =   "frmACCS532.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS532.frx":0550
      End
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   435
         Left            =   120
         TabIndex        =   13
         Top             =   6000
         Width           =   11535
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9450
            TabIndex        =   14
            TabStop         =   0   'False
            Top             =   120
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   556
            Alignment       =   2
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin EMS.SmartTextBox txtUpdateUser 
            Height          =   315
            Left            =   6360
            TabIndex        =   15
            TabStop         =   0   'False
            Top             =   120
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   556
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin EMS.SmartTextBox txtCreateDate 
            Height          =   315
            Left            =   3480
            TabIndex        =   16
            TabStop         =   0   'False
            Top             =   120
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   556
            Alignment       =   2
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   600
            TabIndex        =   17
            TabStop         =   0   'False
            Top             =   120
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   556
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin VB.Label lblUpdateUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   195
            Left            =   5640
            TabIndex        =   21
            Top             =   120
            Width           =   675
         End
         Begin VB.Label lblUpdateDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   195
            Left            =   8520
            TabIndex        =   20
            Top             =   120
            Width           =   885
         End
         Begin VB.Label lblCreateDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   195
            Left            =   2760
            TabIndex        =   19
            Top             =   120
            Width           =   645
         End
         Begin VB.Label lblCreateUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   195
            Left            =   60
            TabIndex        =   18
            Top             =   120
            Width           =   435
         End
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H00FFFFFF&
         Height          =   1530
         Left            =   240
         TabIndex        =   10
         Top             =   4450
         Width           =   11205
         Begin VB.OptionButton optPrintFormat 
            BackColor       =   &H00FFFFFF&
            Caption         =   "แบบเปรียบเทียบระหว่างปีงบประมาณแบบมีร้อยละ"
            Height          =   285
            Index           =   1
            Left            =   5490
            TabIndex        =   24
            Top             =   1050
            Width           =   3825
         End
         Begin VB.OptionButton optPrintFormat 
            BackColor       =   &H00FFFFFF&
            Caption         =   "แบบเปรียบเทียบระหว่างปีงบประมาณ"
            Height          =   285
            Index           =   0
            Left            =   1800
            TabIndex        =   23
            Top             =   1050
            Width           =   3345
         End
         Begin EMS.SmartTextBox txtName 
            Height          =   315
            Left            =   1800
            TabIndex        =   2
            Top             =   645
            Width           =   9000
            _ExtentX        =   15875
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
            MaxLength       =   250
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
         Begin EMS.SmartTextBox txtCode 
            Height          =   315
            Left            =   1800
            TabIndex        =   1
            Top             =   270
            Width           =   1005
            _ExtentX        =   1773
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
            MaxLength       =   10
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
         Begin VB.Label lblGroup 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "รูปแบบการพิมพ์"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   570
            TabIndex        =   22
            Top             =   1050
            Width           =   1140
         End
         Begin VB.Label lblName 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ชื่อรายงาน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   960
            TabIndex        =   12
            Top             =   645
            Width           =   735
         End
         Begin VB.Label lblCode 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "รหัสรายงาน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   870
            TabIndex        =   11
            Top             =   270
            Width           =   825
         End
      End
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2760
      TabIndex        =   5
      Top             =   6680
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1380
      TabIndex        =   4
      Top             =   6680
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   3
      Top             =   6680
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10200
      TabIndex        =   6
      Top             =   6680
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10200
      TabIndex        =   8
      Top             =   6680
      Width           =   1335
   End
End
Attribute VB_Name = "frmACCS532"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS532"
Private Const SCREEN_ID = "ACCS532"
Private Const TITLE_NAME = "ข้อมูลชื่อรายงานที่ใช้ในการแสดงงบ"
Private iMode As Enum_ScrMode

Private mCGridEX As CGridEX
Private mCArray As CgrdArray

Private Const PRINT_FORMAT_NAME_A = "แบบเปรียบเทียบระหว่างปีงบประมาณ"
Private Const PRINT_FORMAT_NAME_B = "แบบเปรียบเทียบระหว่างปีงบประมาณแบบมีร้อยละ"

Private Const PRINT_FORMAT_CODE_A = "A"
Private Const PRINT_FORMAT_CODE_B = "B"

Private Enum COL
   REPORT_CODE
   REPORT_NAME
   PRINT_FORMAT_NAME
   PRINT_FORMAT
   CREATE_USER
   CREATE_DATETIME
   UPDATE_USER
   UPDATE_DATETIME
   count
End Enum


'=================================== SUB PROGRAMS ===================================
Private Sub ClearField()
On Error GoTo ErrHandle

   txtCode.Text = ""
   txtName.Text = ""
   optPrintFormat(0).value = True
   
   txtCreateUser.Text = ""
   txtCreateDate.Text = ""
   txtUpdateUser.Text = ""
   txtUpdateDate.Text = ""
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
   ValidateData = False
   
   Dim i As Long
   
   If Not AccValidate_Lengh(txtName.Text, lblName.Caption, 1, 50, True) Then
      mLock.UnlockUI
      If txtName.Visible And txtName.Enabled Then
         txtName.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If iMode = edit Then
      i = grdData.row
   ElseIf iMode = Add Then
      i = 0
   End If
   
   If Not ChkDupGridData(mCArray, txtName.Text, i, COL.REPORT_NAME, lblName.Caption) Then
      mLock.UnlockUI
      If txtName.Visible And txtName.Enabled Then
         txtName.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   ValidateData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function


Private Sub SetFocusGrid()
On Error GoTo ErrHandle

   Dim i As Long
   
   i = grdData.row
   If Not mCArray.ItemCount > 0 Then
      GoTo BEFORE_EXIT
   End If
   
   If Not grdData.row > 0 Then
      GoTo BEFORE_EXIT
   End If

   txtCode.Text = mCArray(i, COL.REPORT_CODE)
   txtName.Text = mCArray(i, COL.REPORT_NAME)

   Select Case mCArray(i, COL.PRINT_FORMAT)
      Case PRINT_FORMAT_CODE_A
         optPrintFormat(0).value = True
      
      Case PRINT_FORMAT_CODE_B
         optPrintFormat(1).value = True
         
   End Select
   
   txtCreateUser.Text = mCArray(i, COL.CREATE_USER)
   txtCreateDate.Text = mCArray(i, COL.CREATE_DATETIME)
   txtUpdateUser.Text = mCArray(i, COL.UPDATE_USER)
   txtUpdateDate.Text = mCArray(i, COL.UPDATE_DATETIME)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetFocusGrid")
   Err.Raise gErrhandler.LastErrNo, "SetFocusGrid", gErrhandler.LastErrMsg
End Sub

Private Sub SetProperty()
On Error GoTo ErrHandle

   txtCode.Visible = True
   txtCode.Enabled = False
   txtCode.alignment = vbCenter
   
   txtName.Visible = True
   txtName.Enabled = True
   txtName.alignment = vbLeftJustify
   txtName.InputStyle = eNormal
   txtName.MaxLength = 50
   txtName.MaxValue = 0
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetProperty")
   Err.Raise gErrhandler.LastErrNo, "SetProperty", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabindex()
On Error GoTo ErrHandle

   Dim Index As Integer
   
   Index = 0
   cmdAdd.TabIndex = Index
   Index = Index + 1
   cmdEdit.TabIndex = Index
   Index = Index + 1
   cmdDelete.TabIndex = Index
   Index = Index + 1
   cmdSave.TabIndex = Index
   Index = Index + 1
   cmdCancel.TabIndex = Index
   Index = Index + 1
   cmdExit.TabIndex = Index
   Index = Index + 1
   grdData.TabIndex = Index
   Index = Index + 1
   txtCode.TabIndex = Index
   Index = Index + 1
   txtName.TabIndex = Index
   Index = Index + 1
   optPrintFormat(0).TabIndex = Index
   Index = Index + 1
   optPrintFormat(1).TabIndex = Index
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabindex")
   Err.Raise gErrhandler.LastErrNo, "SetTabindex", gErrhandler.LastErrMsg
End Sub

Private Sub InitData()
On Error GoTo ErrHandle

'   Me.tag = SCREEN_ID
'
'   cmdAdd.tag = "ADD"
'   cmdEdit.tag = "EDIT"
'   cmdDelete.tag = "DELETE"
   
   Call InitForm_Style(Me, True, True)
   
   If Not LoadData Then
      Call SetLocalMode(Initial)
   Else
      Call SetLocalMode(Ready)
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitData")
   Err.Raise gErrhandler.LastErrNo, "InitData", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสรายงาน", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อรายงาน", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รูปแบบการพิมพ์", 4, jgexAlignLeft)
   
   m_TotalWidth = 10
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   
   Call mCArray.init(COL.count)
   Call mCGridEX.InitObject(grdData, mCArray, , False)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub SetLocalMode(eMode As Enum_ScrMode)
On Error GoTo ErrHandle

   iMode = eMode
   Call SetMode(Me, iMode)
   
   Select Case eMode
      Case Initial, Ready
         txtName.Locked = True
         optPrintFormat(0).Enabled = False
         optPrintFormat(1).Enabled = False
         
      Case Add, edit
         txtName.Locked = False
         optPrintFormat(0).Enabled = True
         optPrintFormat(1).Enabled = True
         
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
   
   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim pData(COL.count) As String
   Dim i As Long
   Dim cls As clsPipeData
   
   LoadData = False

   mCArray.Clear
   mCGridEX.Rebind

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "A5_LstFinancialReport", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode, , , False) Then GoTo BEFORE_EXIT

   RowCount = val(SASDGetValue(gSaSc, rcode, ROW_COUNT))
   Set cls = New clsPipeData
   
   If Not cls.init(gSaSc, ColumnPipe, RowCount, COL.count, rcode) Then
      GoTo BEFORE_EXIT
   End If
   
   Call cls.SetValue(COL.REPORT_CODE, "REPORT_CODE")
   Call cls.SetValue(COL.REPORT_NAME, "REPORT_NAME")
   Call cls.SetValue(COL.PRINT_FORMAT, "PRINT_FORMAT")
   Call cls.SetValue(COL.CREATE_USER, "CREATE_USER")
   Call cls.SetValue(COL.CREATE_DATETIME, "CREATE_DATETIME")
   Call cls.SetValue(COL.UPDATE_USER, "UPDATE_USER")
   Call cls.SetValue(COL.UPDATE_DATETIME, "UPDATE_DATETIME")
   
   For i = 0 To RowCount - 1
      pData(COL.REPORT_CODE) = cls.GetValue(COL.REPORT_CODE)
      pData(COL.REPORT_NAME) = cls.GetValue(COL.REPORT_NAME)
      pData(COL.PRINT_FORMAT) = cls.GetValue(COL.PRINT_FORMAT)
      
      Select Case pData(COL.PRINT_FORMAT)
         Case PRINT_FORMAT_CODE_A
            pData(COL.PRINT_FORMAT_NAME) = PRINT_FORMAT_NAME_A
            
         Case PRINT_FORMAT_CODE_B
            pData(COL.PRINT_FORMAT_NAME) = PRINT_FORMAT_NAME_B
         
      End Select
      
      pData(COL.CREATE_USER) = cls.GetValue(COL.CREATE_USER)
      pData(COL.CREATE_DATETIME) = ThaiDate(cls.GetValue(COL.CREATE_DATETIME))
      pData(COL.UPDATE_USER) = cls.GetValue(COL.UPDATE_USER)
      pData(COL.UPDATE_DATETIME) = ThaiDate(cls.GetValue(COL.UPDATE_DATETIME))
      
      mCArray.Add pData
   Next i


   LoadData = True

BEFORE_EXIT:
   mCGridEX.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "loadData")
   Err.Raise gErrhandler.LastErrNo, "loadData", gErrhandler.LastErrMsg
End Function

Private Function SaveData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim i As Long
   Dim sReportCode As String
   Dim sReportName As String
   Dim sPrintFormat As String
   Dim sOrgId As String

   SaveData = False

   sReportCode = Trim$(txtCode.Text)
   sReportName = Trim$(txtName.Text)
   sOrgId = gUser.ORG_ID
   
   If optPrintFormat(0).value Then
      sPrintFormat = PRINT_FORMAT_CODE_A
   ElseIf optPrintFormat(1).value Then
      sPrintFormat = PRINT_FORMAT_CODE_B
   End If

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REPORT_CODE", sReportCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REPORT_NAME", sReportName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PRINT_FORMAT", sPrintFormat) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", sOrgId) Then GoTo BEFORE_EXIT

   If iMode = Add Then
      If Not modUtil.CallService(gSaSc, "A5_InsFinancialReport", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
      If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
   ElseIf iMode = edit Then
      If Not modUtil.CallService(gSaSc, "A5_UpdFinancialReport", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT
      If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT
   End If

   SaveData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "SaveData")
   Err.Raise gErrhandler.LastErrNo, "SaveData", gErrhandler.LastErrMsg
End Function

Private Function DeleteData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   
   Dim sReportCode As String
   Dim sReportName As String
   Dim sPrintFormat As String
   Dim sOrgId As String

   DeleteData = False
   
   sReportCode = Trim$(txtCode.Text)
   sOrgId = gUser.ORG_ID

   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REPORT_CODE", sReportCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", sOrgId) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "A5_DelFinancialReport", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Delete(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   DeleteData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   Err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function

Private Function DefaultReportCode() As String
On Error GoTo ErrHandle

   If Not mCArray.ItemCount > 0 Then
      DefaultReportCode = "ACCR520"
      GoTo BEFORE_EXIT
   End If
   
   DefaultReportCode = "ACCR" & val(Mid$(mCArray(mCArray.ItemCount, COL.REPORT_CODE), 5, 3)) + 1
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DefaultReportCode")
   Err.Raise gErrhandler.LastErrNo, "DefaultReportCode", gErrhandler.LastErrMsg
End Function

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle

   Call SetLocalMode(Add)
   Call ClearField
   txtCode.Text = DefaultReportCode
   
   If txtName.Visible And txtName.Enabled Then
      txtName.SetFocus
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not mCArray.ItemCount > 0 Then
      Call ClearField
      Call SetLocalMode(Initial)
   End If
   
   Call SetFocusGrid
   Call SetLocalMode(Ready)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim sName As String
   
   sName = Replace$(TITLE_NAME, "ข้อมูล", "")

   If MsgBox(GetMsg(Delete_Data_Confirm, sName), vbQuestion + vbYesNo + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   If Not DeleteData Then
      GoTo BEFORE_EXIT
   End If
   
   If Not LoadData Then
      Call SetLocalMode(Initial)
      mLock.UnlockUI
      If cmdAdd.Visible And cmdAdd.Enabled Then
         cmdAdd.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   Call SetLocalMode(Ready)
   mLock.UnlockUI
   If grdData.Visible And grdData.Enabled Then
      grdData.SetFocus
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDelete_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle

   Call SetLocalMode(edit)
   
   If txtName.Visible And txtName.Enabled Then
      txtName.SetFocus
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim sCode As String
   sCode = Trim$(txtCode.Text)
   
   If Not ValidateData Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SaveData Then
      GoTo BEFORE_EXIT
   End If
   
   If Not LoadData Then
      GoTo BEFORE_EXIT
   End If
   
   Call SetLocalMode(Ready)
   grdData.row = mCArray.FindPattern(COL.REPORT_CODE, sCode)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSave_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'=================================== EVENTS ===================================

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   
   Me.tag = SCREEN_ID
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   
   Call initGrid
   Call SetProperty
   Call SetTabindex
   Call InitData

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

Private Sub Form_Activate()
On Error GoTo ErrHandle


   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = SCREEN_ID
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set mLock = Nothing
   Set mCGridEX = Nothing
   Set mCArray = Nothing
   Set frmACCS532 = Nothing
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


'=================================== BUTTONS ===================================

Private Sub cmdExit_Click()
On Error GoTo ErrHandle


   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_SelectionChange()
On Error GoTo ErrHandle

   Call SetFocusGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_SelectionChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
