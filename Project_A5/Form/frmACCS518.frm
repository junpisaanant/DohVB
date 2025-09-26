VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form frmACCS518 
   BackColor       =   &H80000014&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7140
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11730
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7140
   ScaleWidth      =   11730
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   0
      TabIndex        =   9
      Top             =   6660
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10320
      TabIndex        =   8
      Top             =   6645
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6555
      Left            =   0
      TabIndex        =   0
      Top             =   -60
      Width           =   11655
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการสืบค้น"
         Height          =   1905
         Left            =   120
         TabIndex        =   1
         Top             =   180
         Width           =   11415
         Begin VB.CommandButton cmdAccount 
            Caption         =   "..."
            Height          =   300
            Left            =   2925
            TabIndex        =   15
            Top             =   1440
            Width           =   375
         End
         Begin VB.CommandButton cmdOrg 
            Caption         =   "..."
            Height          =   320
            Left            =   2520
            TabIndex        =   13
            Top             =   690
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   0
            Left            =   2925
            Style           =   1  'Graphical
            TabIndex        =   12
            Top             =   1080
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   1
            Left            =   5340
            Style           =   1  'Graphical
            TabIndex        =   11
            Top             =   1080
            Width           =   375
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   375
            Left            =   9750
            TabIndex        =   3
            Top             =   360
            Width           =   1335
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   375
            Left            =   9750
            TabIndex        =   2
            Top             =   840
            Width           =   1335
         End
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Left            =   2925
            TabIndex        =   14
            TabStop         =   0   'False
            Top             =   690
            Width           =   5535
            _ExtentX        =   9763
            _ExtentY        =   556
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
         Begin EMS.SmartTextBox txtAccount_Name 
            Height          =   315
            Left            =   3360
            TabIndex        =   16
            TabStop         =   0   'False
            Top             =   1440
            Width           =   5085
            _ExtentX        =   8969
            _ExtentY        =   556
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
         Begin EMS.SmartTextBox txtAccount_Code 
            Height          =   315
            Left            =   1800
            TabIndex        =   17
            Top             =   1440
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
            MaxLength       =   20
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   0
            Left            =   1800
            TabIndex        =   18
            Top             =   1080
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            AllowPrompt     =   -1  'True
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   1
            Left            =   4170
            TabIndex        =   19
            Top             =   1080
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            AllowPrompt     =   -1  'True
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox MskOrg 
            Height          =   315
            Left            =   1800
            TabIndex        =   20
            Top             =   690
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtYear 
            Height          =   315
            Left            =   1800
            TabIndex        =   21
            Top             =   300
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
            Left            =   855
            TabIndex        =   22
            Top             =   360
            Width           =   870
         End
         Begin VB.Label lblEndDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ถึงวันที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3645
            TabIndex        =   10
            Top             =   1125
            Width           =   495
         End
         Begin VB.Label lblStartDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่บันทึกบัญชี"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   630
            TabIndex        =   6
            Top             =   1125
            Width           =   1095
         End
         Begin VB.Label lblOrg 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "หน่วยงาน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1035
            TabIndex        =   5
            Top             =   735
            Width           =   690
         End
         Begin VB.Label lblAccount 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "รหัสบัญชี"
            Height          =   195
            Left            =   1095
            TabIndex        =   4
            Top             =   1485
            Width           =   630
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   4245
         Left            =   120
         TabIndex        =   7
         Top             =   2130
         Width           =   11415
         _ExtentX        =   20135
         _ExtentY        =   7488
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
         FormatStyle(1)  =   "frmACCS518.frx":0000
         FormatStyle(2)  =   "frmACCS518.frx":015C
         FormatStyle(3)  =   "frmACCS518.frx":020C
         FormatStyle(4)  =   "frmACCS518.frx":02C0
         FormatStyle(5)  =   "frmACCS518.frx":0398
         FormatStyle(6)  =   "frmACCS518.frx":0450
         FormatStyle(7)  =   "frmACCS518.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS518.frx":0550
      End
   End
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   7845
      Top             =   6585
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      Filter          =   "*.txt"
   End
   Begin VB.Frame fraToFile 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00FF0000&
      Height          =   585
      Left            =   1500
      TabIndex        =   25
      Top             =   6510
      Width           =   6135
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Height          =   375
         Left            =   5460
         TabIndex        =   23
         Top             =   150
         Width           =   375
      End
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลง File :"
         Height          =   285
         Left            =   120
         TabIndex        =   26
         Top             =   210
         Width           =   1095
      End
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1230
         TabIndex        =   24
         Top             =   180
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
End
Attribute VB_Name = "frmACCS518"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS518"
Private Const SCREEN_ID = "ACCS518"
Private Const TITLE_NAME = " สืบค้นข้อมูลรายการลงบัญชีสมุดรายวัน (EF18)"

Private Const CREDIT = "C"
Private Const DEBIT = "D"

Private Enum SaveDate
   STARTDATE = 0
   ENDDATE = 1
End Enum

Private mORG_ID As String
Private mORG_CODE As String
Private mORG_NAME As String
Private mAcc_id As String

Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Private mClsReport As clsReport
Private mErrCode As Long

Private iMode As Enum_ScrMode

Private Enum COL
   JOURNAL_DATE = 0
   JOURNAL_NO
   JOURNAL_DESCRIPTION
   acc_code
   DR_AMT
   CR_AMT
   acc_name
   Col_Type
   count
End Enum

Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle

Dim obj As control

   txtYear.Text = gUser.Default_Budget_Year
   txtToFile.Text = ""
   chkToFile.value = 0
   mskDate(0).Text = gConstMskDate
   mskDate(1).Text = gConstMskDate
   txtAccount_Code.Text = ""
   txtAccount_Name.Text = ""
      
   MskOrg.Text = Format_Org(gUser.ORG_FULLCODE)
   mORG_ID = gUser.ORG_ID
   txtOrgName.Text = gUser.ORG_NAME

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle

   iMode = initial
   If grdData.Rowcount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
   grdData.TabStop = False
   Call setModePrint(iMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle

Dim Index As Integer

   Index = 0
   txtYear.TabIndex = Index
   Index = Index + 1
   MskOrg.TabIndex = Index
   Index = Index + 1
   cmdOrg.TabIndex = Index
   Index = Index + 1
   mskDate(0).TabIndex = Index
   Index = Index + 1
   cmdDate(0).TabIndex = Index
   Index = Index + 1
   mskDate(1).TabIndex = Index
   Index = Index + 1
   cmdDate(1).TabIndex = Index
   Index = Index + 1
   txtAccount_Code.TabIndex = Index
   Index = Index + 1
   cmdAccount.TabIndex = Index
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
   txtToFile.TabIndex = Index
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

Private Sub setModePrint(mode As Enum_ScrMode)
On Error GoTo ErrHandle

   Select Case mode
      Case initial
         chkToFile.value = vbUnchecked
         chkToFile.Enabled = False
         txtToFile.Text = ""
         txtToFile.Locked = True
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

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False
   
   Dim sAcc_code As String
   Dim sAcc_name As String
   Dim cls As clsOrg
   Set cls = New clsOrg
   Dim eERR As Enum_ErrorType
   
   If Not AccValidate_Lengh(txtYear.Text, lblYear.Caption, 4, 4, True) Then
      mLock.UnlockUI
      If txtYear.Visible And txtYear.Enabled Then
         txtYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Org(MskOrg, True, lblOrg.Caption) Then
      mLock.UnlockUI
      If MskOrg.Visible And MskOrg.Enabled Then MskOrg.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If txtOrgName.Text = "" Then
      If Not GetOrg_Acc(cls, MskOrg) Then
         mLock.UnlockUI
         If MskOrg.Visible And MskOrg.Enabled Then MskOrg.SetFocus
         GoTo BEFORE_EXIT
      Else
         MskOrg.Text = cls.ORG_FULLCODE
         txtOrgName.Text = cls.ORG_NAME
         mORG_ID = cls.ORG_ID
      End If
   End If
   
   If Not AccValidate_Date_FromTo_Ex(mskDate(0), mskDate(1), lblStartDate.Caption, lblEndDate.Caption, False, False, , eERR) Then
      mLock.UnlockUI
      If eERR = ERR_TYPE_FROM Then
         If mskDate(0).Visible And mskDate(0).Enabled Then
            mskDate(0).SetFocus
         End If
      Else
         If mskDate(1).Visible And mskDate(1).Enabled Then
            mskDate(1).SetFocus
         End If
      End If
      GoTo BEFORE_EXIT
   End If
   
   If txtAccount_Code.Text <> "" And txtAccount_Name.Text = "" Then
      If Not GetAccountLookup(Trim$(txtYear.Text), Trim$(txtAccount_Code.Text), mAcc_id, sAcc_code, sAcc_name) Then
         mLock.UnlockUI
         If txtAccount_Code.Visible And txtAccount_Code.Enabled Then txtAccount_Code.SetFocus
         GoTo BEFORE_EXIT
      Else
         txtAccount_Code.Text = sAcc_code
         txtAccount_Name.Text = sAcc_name
      End If
   End If
   
   ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function LoadData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim pData(COL.count) As String
   Dim i As Long
   Dim cls As clsPipeData
   
   Dim sBUDGET_YEAR As String
   Dim sDATE_FROM As String
   Dim sDATE_TO As String
   
   Dim sJOURNAL_DATE As String
   Dim sJOURNAL_NO As String
   Dim bFirstDetail As Boolean
   Dim sOldType As String
   Dim strTmpJourDesc As String
   Dim strTmpJourNo As String
   
   LoadData = False

   mCArray.Clear
   
   sBUDGET_YEAR = txtYear.Text
   sDATE_FROM = mskDate(0).Text
   sDATE_TO = mskDate(1).Text
         
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBUDGET_YEAR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mORG_ID) Then GoTo BEFORE_EXIT
   If sDATE_FROM <> gConstMskDate Then
      If Not SASDAddVar(gSaSc, pSASD, "JOURNAL_DATE_FROM", DateDMY2YMD(sDATE_FROM)) Then GoTo BEFORE_EXIT
   End If
   If sDATE_TO <> gConstMskDate Then
      If Not SASDAddVar(gSaSc, pSASD, "JOURNAL_DATE_TO", DateDMY2YMD(sDATE_TO)) Then GoTo BEFORE_EXIT
   End If
   If mAcc_id <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "ACC_ID", mAcc_id) Then GoTo BEFORE_EXIT
   End If
      
   If Not modUtil.CallService(gSaSc, "A5_SrhJournal", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   Rowcount = val(SASDGetValue(gSaSc, rcode, ROW_COUNT))
   Set cls = New clsPipeData
  
   Call cls.init(gSaSc, ColumnPipe, Rowcount, COL.count, rcode)
   

   Call cls.SetValue(COL.JOURNAL_DATE, "JOURNAL_DATE")
   Call cls.SetValue(COL.JOURNAL_NO, "JOURNAL_NO")
   Call cls.SetValue(COL.JOURNAL_DESCRIPTION, "JOURNAL_DESCRIPTION")
   Call cls.SetValue(COL.acc_code, "ACC_CODE")
   Call cls.SetValue(COL.acc_name, "ACC_NAME ")
   Call cls.SetValue(COL.DR_AMT, "DR_AMT")
   Call cls.SetValue(COL.CR_AMT, "CR_AMT")
   Call cls.SetValue(COL.Col_Type, "TYPE")

   For i = 0 To Rowcount - 1
      
      pData(COL.JOURNAL_NO) = cls.GetValue(COL.JOURNAL_NO)
      
      If pData(COL.JOURNAL_NO) <> strTmpJourNo And strTmpJourNo <> "" Then
         strTmpJourNo = pData(COL.JOURNAL_NO)
         
         pData(COL.JOURNAL_DATE) = ""
         pData(COL.JOURNAL_NO) = ""
         pData(COL.JOURNAL_DESCRIPTION) = "(" & strTmpJourDesc & ")"
         pData(COL.acc_code) = ""
         pData(COL.acc_name) = ""
         pData(COL.DR_AMT) = ""
         pData(COL.CR_AMT) = ""
         pData(COL.Col_Type) = ""
         
         mCArray.Add pData
         
         pData(COL.JOURNAL_NO) = strTmpJourNo
      End If
      
      strTmpJourNo = pData(COL.JOURNAL_NO)
      
      pData(COL.JOURNAL_DATE) = modDate.ThaiDate(cls.GetValue(COL.JOURNAL_DATE))
      
      
      If pData(COL.JOURNAL_DATE) <> sJOURNAL_DATE Or sJOURNAL_DATE = "" Then
         sJOURNAL_DATE = pData(COL.JOURNAL_DATE)
         sJOURNAL_NO = pData(COL.JOURNAL_NO)
         sOldType = ""
      Else
         If pData(COL.JOURNAL_NO) <> sJOURNAL_NO Or sJOURNAL_NO = "" Then
            pData(COL.JOURNAL_DATE) = sJOURNAL_DATE
            sJOURNAL_NO = pData(COL.JOURNAL_NO)
            sOldType = ""
         Else
            pData(COL.JOURNAL_DATE) = ""
            pData(COL.JOURNAL_NO) = ""
         End If
      End If
      

      pData(COL.JOURNAL_DESCRIPTION) = cls.GetValue(COL.JOURNAL_DESCRIPTION)
      pData(COL.acc_code) = cls.GetValue(COL.acc_code)
      pData(COL.acc_name) = cls.GetValue(COL.acc_name)
      pData(COL.DR_AMT) = Format_Money(cls.GetValue(COL.DR_AMT))
      pData(COL.CR_AMT) = Format_Money(cls.GetValue(COL.CR_AMT))
      pData(COL.Col_Type) = cls.GetValue(COL.Col_Type)
      
      Select Case pData(COL.Col_Type)
         Case "A"
            pData(COL.Col_Type) = DEBIT
         Case "B"
            pData(COL.Col_Type) = CREDIT
      End Select

      If sOldType <> pData(COL.Col_Type) Or sOldType = "" Then
         bFirstDetail = True
         sOldType = pData(COL.Col_Type)
      Else
         bFirstDetail = False
      End If
      
      strTmpJourDesc = pData(COL.JOURNAL_DESCRIPTION)
      pData(COL.JOURNAL_DESCRIPTION) = Format_Cr_Dr(pData(COL.acc_name), pData(COL.Col_Type), bFirstDetail)
      
      mCArray.Add pData
      
      If i = Rowcount - 1 Then
         pData(COL.JOURNAL_DATE) = ""
         pData(COL.JOURNAL_NO) = ""
         pData(COL.JOURNAL_DESCRIPTION) = "(" & strTmpJourDesc & ")"
         pData(COL.acc_code) = ""
         pData(COL.acc_name) = ""
         pData(COL.DR_AMT) = ""
         pData(COL.CR_AMT) = ""
         pData(COL.Col_Type) = ""
         
         mCArray.Add pData
      End If
   Next i

   LoadData = True

BEFORE_EXIT:
   mCGridEX.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function


Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่อ้างอิงการลงบัญชี", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายการ", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสบัญชี", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เดบิต", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เครดิต", 2, jgexAlignRight)
   
   m_TotalWidth = 18
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 350)
   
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

Private Sub chkToFile_Click()
On Error GoTo ErrHandle

   If chkToFile.value = Checked Then
      cmdToFile.Enabled = True
      txtToFile.Locked = False
      txtToFile.Text = gAppPathReport & SCREEN_ID & ".csv"
   Else
      cmdToFile.Enabled = False
      txtToFile.Text = ""
      txtToFile.Locked = True
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkToFile_Click")
   Err.Raise gErrhandler.LastErrNo, "chkToFile_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cmdClear_Click()
On Error GoTo ErrHandle
   
   Call ClearField
   Call ClearGrid
   
   If txtYear.Visible And txtYear.Enabled Then
      txtYear.SetFocus
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrg_Click()
On Error GoTo ErrHandle


   Dim cls As clsOrg
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set cls = New clsOrg
   Call OnCmdOrgClick(MskOrg, txtOrgName, cls)
   mORG_ID = cls.ORG_ID
   

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrg_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   Dim cls As clsPrintGrid
   Set cls = New clsPrintGrid
   Dim sCondition As String
   Load frmPreview

   Set cls.VSPrinter = frmPreview.mSVSP
   Set cls.initGrid = mCGridEX
   cls.set_SCREEN_ID = SCREEN_ID
   cls.set_TITLE_NAME = TITLE_NAME
   cls.SET_ORIENTATION = orLandscape
   
   cls.ColumnFormat = "2|3|9|2|4|4"
   cls.ColumnAdjust = "0|0|0.95|0|0|0"
   
   sCondition = "เงื่อนไข: ปีงบประมาณ " & txtYear.Text & ", หน่วยงาน " & MskOrg.Text & " " & txtOrgName.Text
   
   If mskDate(0).Text <> gConstMskDate Then
      sCondition = sCondition & ", วันที่บันทึกบัญชี " & mskDate(0).Text
      If mskDate(0).Text <> mskDate(1).Text Then
         sCondition = sCondition & " ถึง " & mskDate(1).Text
      End If
   End If
   
   If txtAccount_Code.Text <> "" Then
      sCondition = sCondition & ", รหัสบัญชี " & txtAccount_Code.Text & " " & txtAccount_Name.Text
   End If
   
   cls.set_CONDITION = sCondition
   
   If chkToFile.value Then
      If Not ValidateFileName(Trim$(txtToFile.Text)) Then Unload frmPreview: GoTo BEFORE_EXIT
      frmPreview.mSVSP.SaveFile = True
      frmPreview.mSVSP.FileName = Trim$(txtToFile.Text)
      Call frmPreview.mSVSP.OpenSaveFile
   Else
      frmPreview.mSVSP.SaveFile = False
   End If

   If Not cls.Previews(mErrCode) Then GoTo BEFORE_EXIT
    
   Call Openform_Child(frmPreview, frmMain.hwnd, True)
  
BEFORE_EXIT:
   Exit Sub
ErrHandle:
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
   If Not LoadData Then
      grdData.TabStop = False
      iMode = initial
      mLock.UnlockUI
      If txtYear.Visible And txtYear.Enabled Then txtYear.SetFocus
   Else
      grdData.TabStop = True
      iMode = Ready
      mLock.UnlockUI
      If grdData.Visible And grdData.Enabled Then grdData.SetFocus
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
   
   If Not SelectFileDialog(cmdDialog, txtToFile) Then
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdToFile_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   
   Call InitForm_Style(Me, True, True)
   Call initGrid
   Call SetTabIndex
   
   iMode = initial
   
   cmdDate(SaveDate.STARTDATE).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(SaveDate.ENDDATE).Picture = LoadResPicture("CALENDAR", 0)
   
   MskOrg.Text = Format_Org(gUser.ORG_FULLCODE)
   mORG_ID = gUser.ORG_ID
   txtOrgName.Text = gUser.ORG_NAME
   txtYear.Text = gUser.Default_Budget_Year
   
   If gUser.ORG_CENTER = "Y" Then
      MskOrg.Enabled = True
      cmdOrg.Enabled = True
   Else
      MskOrg.Enabled = False
      cmdOrg.Enabled = False
   End If
   
   If txtYear.Visible And txtYear.Enabled Then txtYear.SetFocus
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

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDate(Index))

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub cmdAccount_Click()
On Error GoTo ErrHandle
Dim frm As frmACCS522
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClearGrid
   If Not AccValidate_Lengh(txtYear.Text, lblYear.Caption, 4, 4, True) Then
      mLock.UnlockUI
      If txtYear.Visible And txtYear.Enabled Then txtYear.SetFocus
      GoTo BEFORE_EXIT
   End If

   Set frm = New frmACCS522
   frm.gOPTION_STATUS = True
   frm.BUDGET_YEAR = Trim$(txtYear.Text)
   Load frm
   frm.Show vbModal
   
   If Not frm.SelectCancel Then
      txtAccount_Code.Text = frm.gAcc_code
      txtAccount_Name.Text = frm.gAcc_name
      mAcc_id = frm.gAcc_id
   End If

   Unload frm

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAccount_Click")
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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mCArray = Nothing
   Set mCGridEX = Nothing
   Set frmACCS518 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub mskDate_Change(Index As Integer)
On Error GoTo ErrHandle
   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_GotFocus(Index As Integer)
On Error GoTo ErrHandle
   Call SetHighLightMaskEdBox(mskDate(Index))
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_Change()
On Error GoTo ErrHandle
   mORG_ID = ""
   txtOrgName.Text = ""
   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightMaskEdBox(MskOrg)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim cls As clsOrg
   Set cls = New clsOrg

   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   If Not GetOrg_Acc(cls, MskOrg) Then
      mLock.UnlockUI
      If MskOrg.Visible And MskOrg.Enabled Then MskOrg.SetFocus
      GoTo BEFORE_EXIT
   Else
      MskOrg.Text = cls.ORG_FULLCODE
      txtOrgName.Text = cls.ORG_NAME
      mORG_ID = cls.ORG_ID
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskOrg_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAccount_Code_Change()
On Error GoTo ErrHandle
   txtAccount_Name.Text = ""
   mAcc_id = ""
   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAccount_Code_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAccount_Code_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtAccount_Code)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAccount_Code_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAccount_Code_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim sAcc_code As String
   Dim sAcc_name As String

   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
      
   If Not AccValidate_Lengh(txtYear.Text, lblYear.Caption, 4, 4, True) Then
      mLock.UnlockUI
      If txtYear.Visible And txtYear.Enabled Then
         txtYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
         
   If Not GetAccountLookup(Trim$(txtYear.Text), Trim$(txtAccount_Code.Text), mAcc_id, sAcc_code, sAcc_name) Then
      mLock.UnlockUI
      If txtAccount_Code.Visible And txtAccount_Code.Enabled Then txtAccount_Code.SetFocus
      GoTo BEFORE_EXIT
   Else
      txtAccount_Code.Text = sAcc_code
      txtAccount_Name.Text = sAcc_name
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtAccount_Code_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_Change()
On Error GoTo ErrHandle

   mskDate(0).Text = gConstMskDate
   mskDate(1).Text = gConstMskDate
   txtAccount_Code.Text = ""
   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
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
