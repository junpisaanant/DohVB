VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form frmACCS516 
   BackColor       =   &H80000014&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7230
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11730
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7230
   ScaleWidth      =   11730
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10320
      TabIndex        =   5
      Top             =   6600
      Width           =   1335
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   0
      TabIndex        =   4
      Top             =   6600
      Width           =   1335
   End
   Begin VB.Frame fraToFile 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00FF0000&
      Height          =   585
      Left            =   1440
      TabIndex        =   1
      Top             =   6480
      Width           =   6045
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Height          =   375
         Left            =   5500
         TabIndex        =   3
         Top             =   150
         Width           =   375
      End
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลง File :"
         Height          =   285
         Left            =   120
         TabIndex        =   2
         Top             =   210
         Width           =   1095
      End
      Begin EMS.SmartTextBox txtTofile 
         Height          =   315
         Left            =   1230
         TabIndex        =   27
         Top             =   195
         Width           =   4185
         _ExtentX        =   7382
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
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
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6495
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11655
      Begin VB.ComboBox cboSort 
         Height          =   315
         Left            =   1530
         Style           =   2  'Dropdown List
         TabIndex        =   23
         Top             =   2655
         Width           =   3255
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการสืบค้น"
         Height          =   2370
         Left            =   240
         TabIndex        =   6
         Top             =   210
         Width           =   11175
         Begin VB.ComboBox cboStatus 
            Height          =   315
            Left            =   5490
            Style           =   2  'Dropdown List
            TabIndex        =   28
            Top             =   1920
            Width           =   1545
         End
         Begin VB.ComboBox cboLocation 
            Height          =   315
            Left            =   1275
            Style           =   2  'Dropdown List
            TabIndex        =   26
            Top             =   1920
            Width           =   3240
         End
         Begin EMS.SmartTextBox txtAccountCodeTo 
            Height          =   315
            Left            =   4860
            TabIndex        =   19
            Top             =   1095
            Width           =   2175
            _ExtentX        =   3836
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin VB.ComboBox cboGroup 
            Height          =   315
            Left            =   1275
            Style           =   2  'Dropdown List
            TabIndex        =   17
            Top             =   690
            Width           =   2175
         End
         Begin VB.ComboBox cboType 
            Height          =   315
            Left            =   4860
            Style           =   2  'Dropdown List
            TabIndex        =   16
            Top             =   690
            Width           =   4140
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   375
            Left            =   9600
            TabIndex        =   8
            Top             =   720
            Width           =   1335
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   375
            Left            =   9600
            TabIndex        =   7
            Top             =   240
            Width           =   1335
         End
         Begin EMS.SmartTextBox txtAccountCode 
            Height          =   315
            Left            =   1275
            TabIndex        =   14
            Top             =   1095
            Width           =   2175
            _ExtentX        =   3836
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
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
         Begin EMS.SmartTextBox txtAccountName 
            Height          =   315
            Left            =   1275
            TabIndex        =   15
            Top             =   1515
            Width           =   7695
            _ExtentX        =   13573
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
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
            Left            =   1275
            TabIndex        =   24
            Top             =   270
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
            InputStyle      =   1
            MaxLength       =   4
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
         Begin VB.Label lblYear 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ปีงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   300
            TabIndex        =   25
            Top             =   330
            Width           =   870
         End
         Begin VB.Label lblStatus 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "สถานะ"
            Height          =   195
            Left            =   4860
            TabIndex        =   21
            Top             =   1980
            Width           =   465
         End
         Begin VB.Label lblAccountName 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ชื่อรหัสบัญชี"
            Height          =   195
            Left            =   345
            TabIndex        =   20
            Top             =   1575
            Width           =   825
         End
         Begin VB.Label lblAccountTo 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ถึงรหัสบัญชี"
            Height          =   195
            Left            =   3930
            TabIndex        =   18
            Top             =   1155
            Width           =   810
         End
         Begin VB.Label lblLocation 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ใช้งานที่"
            Height          =   195
            Left            =   600
            TabIndex        =   12
            Top             =   1980
            Width           =   570
         End
         Begin VB.Label lblAccount 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "รหัสบัญชี"
            Height          =   195
            Left            =   540
            TabIndex        =   11
            Top             =   1155
            Width           =   630
         End
         Begin VB.Label lblAccountType 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ประเภทบัญชี"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3840
            TabIndex        =   9
            Top             =   750
            Width           =   900
         End
         Begin VB.Label lblAccountGroup 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "หมวดบัญชี"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   420
            TabIndex        =   10
            Top             =   750
            Width           =   750
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   3285
         Left            =   240
         TabIndex        =   13
         Top             =   3045
         Width           =   11175
         _ExtentX        =   19711
         _ExtentY        =   5794
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         PreviewRowLines =   3
         TabKeyBehavior  =   1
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
         FormatStyle(1)  =   "frmACCS516.frx":0000
         FormatStyle(2)  =   "frmACCS516.frx":015C
         FormatStyle(3)  =   "frmACCS516.frx":020C
         FormatStyle(4)  =   "frmACCS516.frx":02C0
         FormatStyle(5)  =   "frmACCS516.frx":0398
         FormatStyle(6)  =   "frmACCS516.frx":0450
         FormatStyle(7)  =   "frmACCS516.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS516.frx":0550
      End
      Begin VB.Label lblSort 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เรียงข้อมูลตาม"
         Height          =   195
         Left            =   390
         TabIndex        =   22
         Top             =   2715
         Width           =   1005
      End
   End
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   7485
      Top             =   6580
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      Filter          =   "*.txt"
   End
End
Attribute VB_Name = "frmACCS516"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS516"
Private Const SCREEN_ID = "ACCS516"
Private Const TITLE_NAME = "สืบค้นข้อมูลผังบัญชีเงินทุน"

Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Private mCArrayCbo As CgrdArray
Private mClsReport As clsReport
Private mErrCode As Long

Private BUDGET_EQUIP_TYPE As String
Private ORG_ID_FROM As String
Private ORG_ID_TO As String

Private iMode As Enum_ScrMode

Private Enum COL
   ACC_GENUS_CODE = 0
   ACC_GENUS_NAME
   ACC_CATEGORY_NAME
   ACC_GENUS_GROUP
   acc_code
   acc_name
   GFMIS_ACC_CODE
   GFMIS_ACC_NAME
   USE_LOCATION
   Status
   count
End Enum

'=========================== SUB & FUNCTION ============================

Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle

Dim Index As Integer
   Index = 0
   txtYear.TabIndex = Index
   Index = Index + 1
   cboGroup.TabIndex = Index
   Index = Index + 1
   cboType.TabIndex = Index
   Index = Index + 1
   txtAccountCode.TabIndex = Index
   Index = Index + 1
   txtAccountCodeTo.TabIndex = Index
   Index = Index + 1
   txtAccountName.TabIndex = Index
   Index = Index + 1
   cboLocation.TabIndex = Index
   Index = Index + 1
   cboStatus.TabIndex = Index
   Index = Index + 1
   cboSort.TabIndex = Index
   Index = Index + 1
   cmdSearch.TabIndex = Index
   Index = Index + 1
   cmdClear.TabIndex = Index
   Index = Index + 1
   grdData.TabIndex = Index
   Index = Index + 1
   cmdPrint.TabIndex = Index
   Index = Index + 1
   chkToFile.TabIndex = Index
   Index = Index + 1
   txtTofile.TabIndex = Index
   Index = Index + 1
   cmdToFile.TabIndex = Index
   Index = Index + 1
   cmdExit.TabIndex = Index
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   Err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub SetProperty()
On Error GoTo ErrHandle

   txtYear.alignment = vbCenter
   txtYear.InputStyle = eNumberOnly
   txtYear.MaxLength = 4
   
   txtAccountCode.alignment = vbLeftJustify
   txtAccountCode.InputStyle = eNormal
   txtAccountCode.MaxLength = 20
   
   txtAccountCodeTo.alignment = vbLeftJustify
   txtAccountCodeTo.InputStyle = eNormal
   txtAccountCodeTo.MaxLength = 20
   
   txtAccountName.alignment = vbLeftJustify
   txtAccountName.InputStyle = eNormal
   txtAccountName.MaxLength = 250
   
   grdData.TabStop = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetProperty")
   Err.Raise gErrhandler.LastErrNo, "SetProperty", gErrhandler.LastErrMsg
End Sub

Private Sub setModePrint(mode As Enum_ScrMode)
On Error GoTo ErrHandle

   Select Case mode
      Case Initial
         chkToFile.value = vbUnchecked
         chkToFile.Enabled = False
         txtTofile.Text = ""
         txtTofile.Locked = True
         cmdToFile.Enabled = False
         cmdPrint.Enabled = False
         
      Case Ready
         chkToFile.Enabled = True
         cmdPrint.Enabled = True
         
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "setModePrint")
   Err.Raise gErrhandler.LastErrNo, "setModePrint", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control

   For Each obj In Me
      If TypeOf obj Is SmartTextBox And obj.name <> "txtYear" Then
         obj.Text = ""
      End If
      If TypeOf obj Is ComboBox And obj.name <> "cboType" Then
         obj.listindex = 0
      End If
      If TypeOf obj Is CheckBox Then
         obj.value = 0
      End If
   Next obj
   
   txtYear.Text = gUser.Default_Budget_Year
   grdData.TabStop = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False
   
   If Not AccValidate_Lengh(txtYear.Text, lblYear.Caption, 4, 4, True) Then
      mLock.UnlockUI
      If txtYear.Visible And txtYear.Enabled Then
         txtYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not CheckFromTo(txtAccountCode.Text, txtAccountCodeTo.Text, "รหัสบัญชีจาก", "รหัสบัญชีถึง") Then
      mLock.UnlockUI
      If txtAccountCode.Enabled Then txtAccountCode.SetFocus
      GoTo BEFORE_EXIT
   End If

   
   ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub AddCboData()
On Error GoTo ErrHandle

   cboGroup.Clear
   cboGroup.AddItem ""
   cboGroup.AddItem ("สินทรัพย์")
   cboGroup.AddItem ("หนี้สิน")
   cboGroup.AddItem ("ทุน")
   cboGroup.AddItem ("รายได้")
   cboGroup.AddItem ("ค่าใช้จ่าย")
      
   cboSort.Clear
   cboSort.AddItem ("กลุ่มรหัสบัญชีย่อย")
   cboSort.AddItem ("หมวดบัญชี")
   cboSort.AddItem ("รหัสบัญชี")
   cboSort.AddItem ("ชื่อรหัสบัญชี")
   
   cboLocation.Clear
   cboLocation.AddItem ""
   cboLocation.AddItem ("ทุกหน่วยงาน")
   cboLocation.AddItem ("สำนักเครื่องกลและสื่อสาร")
   cboLocation.AddItem ("ศูนย์เครื่องจักรกล")
   
   cboStatus.Clear
   cboStatus.AddItem ("ทั้งหมด")
   cboStatus.AddItem ("ใช้งาน")
   cboStatus.AddItem ("ยกเลิก")

      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddCboData")
   Err.Raise gErrhandler.LastErrNo, "AddCboData", gErrhandler.LastErrMsg
End Sub

Private Function LoadData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim pData(COL.count) As String
   Dim i As Long
   Dim cls As clsPipeData
   
   Dim sBUDGET_YEAR As String
   Dim sACC_CATEGORY_ID As String
   Dim sACC_GENUS_ID As String
   Dim sACC_CODE_FROM As String
   Dim sACC_CODE_TO As String
   Dim sAcc_name As String
   Dim sUSE_LOCATION As String
   Dim sStatus As String
   Dim sORDER_BY As String
   Dim sACC_GENUS_CODE As String
   
   LoadData = False

   mCArray.Clear
   
   sBUDGET_YEAR = Trim$(txtYear.Text)
   sACC_CATEGORY_ID = cboGroup.listindex
   sACC_GENUS_ID = mCArrayCbo.DATA(cboType.listindex + 1, COL_ACC_GENUS.ACC_GENUS_ID)
   sACC_CODE_FROM = txtAccountCode.Text
   sACC_CODE_TO = txtAccountCodeTo.Text
   sAcc_name = txtAccountName.Text
   
   Select Case cboLocation.listindex
      Case 1
         sUSE_LOCATION = "A"
      Case 2
         sUSE_LOCATION = "C"
      Case 3
         sUSE_LOCATION = "L"
   End Select
   
   Select Case cboStatus.listindex
      Case 1
         sStatus = "Y"
      Case 2
         sStatus = "N"
   End Select
   
   Select Case cboSort.listindex
      Case 0
         sORDER_BY = "A"
      Case 1
         sORDER_BY = "B"
      Case 2
         sORDER_BY = "C"
      Case 3
         sORDER_BY = "D"
   End Select
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBUDGET_YEAR) Then GoTo BEFORE_EXIT
   
   If sACC_CATEGORY_ID > 0 Then
      If Not SASDAddVar(gSaSc, pSASD, "ACC_CATEGORY_ID", sACC_CATEGORY_ID) Then GoTo BEFORE_EXIT
   End If
   If sACC_GENUS_ID <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "ACC_GENUS_ID", sACC_GENUS_ID) Then GoTo BEFORE_EXIT
   End If
   If sACC_CODE_FROM <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "ACC_CODE_FROM", sACC_CODE_FROM) Then GoTo BEFORE_EXIT
   End If
   If sACC_CODE_TO <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "ACC_CODE_TO", sACC_CODE_TO) Then GoTo BEFORE_EXIT
   End If
   If sAcc_name <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "ACC_NAME", sAcc_name) Then GoTo BEFORE_EXIT
   End If
   
   If sUSE_LOCATION <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "USE_LOCATION", sUSE_LOCATION) Then GoTo BEFORE_EXIT
   End If
   If sStatus <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "STATUS", sStatus) Then GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, pSASD, "ORDER_BY", sORDER_BY) Then GoTo BEFORE_EXIT
      
   If Not modUtil.CallService(gSaSc, "A5_SrhAccountGenus", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   Rowcount = val(SASDGetValue(gSaSc, rcode, ROW_COUNT))
   Set cls = New clsPipeData
  
   Call cls.init(gSaSc, ColumnPipe, Rowcount, COL.count, rcode)
   Call cls.SetValue(COL.ACC_GENUS_CODE, "ACC_GENUS_CODE")
   Call cls.SetValue(COL.ACC_GENUS_NAME, "ACC_GENUS_NAME")
   Call cls.SetValue(COL.ACC_CATEGORY_NAME, "ACC_CATEGORY_NAME")
   Call cls.SetValue(COL.ACC_GENUS_GROUP, "ACC_GENUS_GROUP")
   Call cls.SetValue(COL.acc_code, "ACC_CODE")
   Call cls.SetValue(COL.acc_name, "ACC_NAME")
   Call cls.SetValue(COL.GFMIS_ACC_CODE, "GFMIS_ACC_CODE")
   Call cls.SetValue(COL.GFMIS_ACC_NAME, "GFMIS_ACC_NAME")
   Call cls.SetValue(COL.USE_LOCATION, "USE_LOCATION")
   Call cls.SetValue(COL.Status, "STATUS")

   For i = 0 To Rowcount - 1
      pData(COL.ACC_GENUS_CODE) = cls.GetValue(COL.ACC_GENUS_CODE)
      pData(COL.ACC_GENUS_NAME) = cls.GetValue(COL.ACC_GENUS_NAME)
      pData(COL.ACC_CATEGORY_NAME) = cls.GetValue(COL.ACC_CATEGORY_NAME)
      pData(COL.ACC_GENUS_GROUP) = cls.GetValue(COL.ACC_GENUS_GROUP)
      
      If cboSort.listindex = 0 Or cboSort.listindex = 1 Then
         If pData(COL.ACC_GENUS_CODE) = sACC_GENUS_CODE Then
            pData(COL.ACC_GENUS_CODE) = ""
            pData(COL.ACC_GENUS_NAME) = ""
            pData(COL.ACC_CATEGORY_NAME) = ""
            pData(COL.ACC_GENUS_GROUP) = ""
         Else
            sACC_GENUS_CODE = pData(COL.ACC_GENUS_CODE)
         End If
      End If
      
      pData(COL.acc_code) = cls.GetValue(COL.acc_code)
      pData(COL.acc_name) = cls.GetValue(COL.acc_name)
      pData(COL.GFMIS_ACC_CODE) = cls.GetValue(COL.GFMIS_ACC_CODE)
      pData(COL.GFMIS_ACC_NAME) = cls.GetValue(COL.GFMIS_ACC_NAME)
      pData(COL.USE_LOCATION) = cls.GetValue(COL.USE_LOCATION)
      pData(COL.Status) = cls.GetValue(COL.Status)
      
      mCArray.Add pData
   Next i

   LoadData = True

BEFORE_EXIT:
   mCGridEX.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Loaddata")
   Err.Raise gErrhandler.LastErrNo, "Loaddata", gErrhandler.LastErrMsg
End Function

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสประเภทบัญชี", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทบัญชี", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมวดบัญชี", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "กลุ่มรหัสบัญชีย่อย", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสบัญชี", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อรหัสบัญชี", 9, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสบัญชี GFMIS", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อบัญชี GFMIS", 9, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ใช้งานที่", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 3, jgexAlignCenter)
   
   m_TotalWidth = 34
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   
   Call mCArray.init(COL.count)
   Call mCGridEX.InitObject(grdData, mCArray, , False)

   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

'=============================== COMMAND ===============================

Private Sub cboGroup_Click()
On Error GoTo ErrHandle

   If grdData.Rowcount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
      iMode = Initial
   End If
      
   Call setModePrint(iMode)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboGroup_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboLocation_Click()
On Error GoTo ErrHandle

   If grdData.Rowcount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
      iMode = Initial
   End If
      
   Call setModePrint(iMode)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboLocation_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboSort_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If grdData.Rowcount > 0 Then
      If Not ValidateData Then GoTo BEFORE_EXIT
      If Not LoadData Then GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboSort_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboStatus_Click()
On Error GoTo ErrHandle

   If grdData.Rowcount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
      iMode = Initial
   End If
      
   Call setModePrint(iMode)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboStatus_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboType_Click()
On Error GoTo ErrHandle

   If grdData.Rowcount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
      iMode = Initial
   End If
      
   Call setModePrint(iMode)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkToFile_Click()
On Error GoTo ErrHandle

   If chkToFile.value = Checked Then
      cmdToFile.Enabled = True
      txtTofile.Locked = False
      txtTofile.Text = gAppPathReport & SCREEN_ID & ".csv"
   Else
      cmdToFile.Enabled = False
      txtTofile.Text = ""
      txtTofile.Locked = True
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkToFile_Click")
   Err.Raise gErrhandler.LastErrNo, "chkToFile_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cmdClear_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   
   iMode = Initial
   
   If grdData.Rowcount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   Call ClearField

   Call setModePrint(iMode)
   
   Call LoadCboAccGenus(cboType, txtYear.Text, mCArrayCbo)
   
   mLock.UnlockUI
   If txtYear.Visible And txtYear.Enabled Then
      txtYear.SetFocus
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   Dim cls As clsPrintGrid
   Dim sCondition As String
   
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set cls = New clsPrintGrid
   Load frmPreview

   Set cls.VSPrinter = frmPreview.mSVSP
   Set cls.initGrid = mCGridEX
   cls.set_SCREEN_ID = SCREEN_ID
   cls.set_TITLE_NAME = TITLE_NAME
   cls.SET_ORIENTATION = orLandscape
   
   cls.ColumnFormat = "4|5|3|3|2|9|4|9|6|3"
   cls.ColumnAdjust = "0|0|0|0|0|0.95|0|0.95|0|0"
   
   sCondition = "เงื่อนไข: ปีงบประมาณ " & txtYear.Text
   
   If cboGroup.listindex > 0 Then
      sCondition = sCondition & ", หมวดบัญชี " & cboGroup.Text
   End If
   
   If cboType.listindex > 0 Then
      sCondition = sCondition & ", ประเภทบัญชี " & cboType.Text
   End If
   
   If txtAccountCode.Text <> "" Then
      sCondition = sCondition & ", รหัสบัญชี " & txtAccountCode.Text
      If txtAccountCodeTo.Text <> "" And txtAccountCode.Text <> txtAccountCodeTo.Text Then
         sCondition = sCondition & " ถึง " & txtAccountCodeTo.Text
      End If
   End If
      
   If txtAccountName.Text <> "" Then
      sCondition = sCondition & ", ชื่อบัญชี " & txtAccountName.Text
   End If
   
   If cboLocation.listindex > 0 Then
      sCondition = sCondition & ", ใช้งานที่ " & cboLocation.Text
   End If
   
   If cboStatus.listindex > 0 Then
      sCondition = sCondition & ", สถานะ " & cboStatus.Text
   End If
   
   cls.set_CONDITION = sCondition
   
   
   If chkToFile.value Then
      If Not ValidateFileName(Trim$(txtTofile.Text)) Then Unload frmPreview: GoTo BEFORE_EXIT
      frmPreview.mSVSP.SaveFile = True
      frmPreview.mSVSP.FileName = Trim$(txtTofile.Text)
      Call frmPreview.mSVSP.OpenSaveFile
   Else
      frmPreview.mSVSP.SaveFile = False
   End If

   If Not cls.Previews(mErrCode) Then GoTo BEFORE_EXIT
    
   Call Openform_Child(frmPreview, frmMain.hwnd, True)
  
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

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not ValidateData Then GoTo BEFORE_EXIT
   If LoadData Then
      iMode = Ready
      grdData.TabStop = True
      mLock.UnlockUI
      If grdData.Visible And grdData.Enabled Then
         grdData.SetFocus
      End If
   Else
      iMode = Initial
      mLock.UnlockUI
      If txtYear.Visible And txtYear.Enabled Then
         txtYear.SetFocus
      End If
   End If
   
   Call setModePrint(iMode)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearch_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdToFile_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   
   If Not SelectFileDialog(cmdDialog, txtTofile) Then
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdToFile_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

   Call DoExit

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAccountCode_Change()
On Error GoTo ErrHandle

   iMode = Initial
   
   If grdData.Rowcount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
      
   Call setModePrint(iMode)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAccountCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAccountCode_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtAccountCode)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAccountCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAccountCodeTo_Change()
On Error GoTo ErrHandle
   
   iMode = Initial
   
   If grdData.Rowcount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
      
   Call setModePrint(iMode)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAccountCodeTo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAccountCodeTo_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtAccountCodeTo)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAccountCodeTo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAccountName_Change()
On Error GoTo ErrHandle

   If grdData.Rowcount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
      iMode = Initial
   End If
      
   Call setModePrint(iMode)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAccountName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAccountName_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtAccountName)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAccountName_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   
   iMode = Initial
   If grdData.Rowcount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   cboType.Clear

   Call setModePrint(iMode)
   
   If Len(txtYear.Text) <> 4 Then
      GoTo BEFORE_EXIT
   End If
   
   Call LoadCboAccGenus(cboType, txtYear.Text, mCArrayCbo)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtYear)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'=================================== FORM ==============================

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Me.tag = SCREEN_ID

   Call InitForm_Style(Me, True, True)
   
   iMode = Initial
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   Set mCArrayCbo = New CgrdArray
   
   Call SetProperty
   Call SetTabIndex
   Call mCArrayCbo.init(COL_ACC_GENUS.count)
   Call initGrid
   Call AddCboData
   Call ClearField
   Call LoadCboAccGenus(cboType, txtYear.Text, mCArrayCbo)
   
   Call setModePrint(iMode)
      
   SendKeys "{TAB}"
      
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

   Set mLock = Nothing
   Set mCGridEX = Nothing
   Set mCArray = Nothing
   Set mCArrayCbo = Nothing
   Set frmACCS516 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

