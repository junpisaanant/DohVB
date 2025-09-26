VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSSD10 
   Appearance      =   0  'Flat
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7260
   ClientLeft      =   1440
   ClientTop       =   735
   ClientWidth     =   12195
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7260
   ScaleWidth      =   12195
   ShowInTaskbar   =   0   'False
   Begin VB.Frame fraButtom 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "Frame4"
      Height          =   570
      Left            =   90
      TabIndex        =   14
      Top             =   6555
      Width           =   11550
      Begin VB.CommandButton cmdExit 
         Caption         =   "ออก"
         Height          =   375
         Left            =   10050
         TabIndex        =   12
         Top             =   45
         Width           =   1335
      End
      Begin EMS.uEMSPrintSearch ctlPrintFile 
         Height          =   495
         Left            =   180
         TabIndex        =   11
         Top             =   30
         Width           =   9765
         _ExtentX        =   17224
         _ExtentY        =   873
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6570
      Left            =   90
      TabIndex        =   13
      Top             =   0
      Width           =   11550
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการสืบค้น"
         Height          =   1665
         Left            =   120
         TabIndex        =   15
         Top             =   180
         Width           =   11265
         Begin VB.CommandButton cmdOrg 
            Caption         =   "..."
            Height          =   315
            Index           =   1
            Left            =   7110
            TabIndex        =   7
            TabStop         =   0   'False
            Top             =   1020
            Width           =   375
         End
         Begin VB.ComboBox cboProductType 
            Height          =   315
            Left            =   4590
            Style           =   2  'Dropdown List
            TabIndex        =   1
            Top             =   225
            Width           =   2145
         End
         Begin VB.CommandButton cmdOrg 
            Caption         =   "..."
            Height          =   315
            Index           =   0
            Left            =   2690
            TabIndex        =   5
            TabStop         =   0   'False
            Top             =   1015
            Width           =   375
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงือนไข"
            Height          =   375
            Left            =   9690
            TabIndex        =   9
            Top             =   585
            Width           =   1200
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   375
            Left            =   9690
            TabIndex        =   8
            Top             =   150
            Width           =   1200
         End
         Begin EMS.SmartTextBox txtYear 
            Height          =   315
            Left            =   2000
            TabIndex        =   0
            Top             =   225
            Width           =   690
            _ExtentX        =   1217
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   0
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
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Index           =   0
            Left            =   3075
            TabIndex        =   18
            TabStop         =   0   'False
            Top             =   1020
            Width           =   2985
            _ExtentX        =   5265
            _ExtentY        =   556
            BackColor       =   14737632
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
         Begin EMS.SmartTextBox txtDocNo 
            Height          =   315
            Left            =   1980
            TabIndex        =   2
            Top             =   630
            Width           =   1635
            _ExtentX        =   2884
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   40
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
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   315
            Index           =   0
            Left            =   3630
            TabIndex        =   3
            TabStop         =   0   'False
            Top             =   630
            Width           =   375
         End
         Begin MSMask.MaskEdBox mskOrgCode 
            Height          =   315
            Index           =   0
            Left            =   2000
            TabIndex        =   4
            Top             =   1015
            Width           =   690
            _ExtentX        =   1217
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskOrgCode 
            Height          =   315
            Index           =   1
            Left            =   6420
            TabIndex        =   6
            Top             =   1020
            Width           =   690
            _ExtentX        =   1217
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Index           =   1
            Left            =   7500
            TabIndex        =   22
            TabStop         =   0   'False
            Top             =   1020
            Width           =   2985
            _ExtentX        =   5265
            _ExtentY        =   556
            BackColor       =   14737632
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
         Begin VB.Label lblOrg 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   1
            Left            =   6120
            TabIndex        =   21
            Top             =   1080
            Width           =   180
         End
         Begin VB.Label lblProductType 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "กลุ่มครุภัณท์"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   3630
            TabIndex        =   20
            Top             =   285
            Width           =   840
         End
         Begin VB.Label lblOrg 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ศูนย์เครื่องจักรกล"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   0
            Left            =   630
            TabIndex        =   19
            Top             =   1075
            Width           =   1260
         End
         Begin VB.Label lblDocNo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "อ้างถึงเลขที่บันทึก จน.5 "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   240
            TabIndex        =   17
            Top             =   690
            Width           =   1650
         End
         Begin VB.Label lblYear 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ประจำปีงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   600
            TabIndex        =   16
            Top             =   285
            Width           =   1305
         End
      End
      Begin GridEX20.GridEX grdEX 
         Height          =   4425
         Left            =   150
         TabIndex        =   10
         Top             =   2040
         Width           =   11220
         _ExtentX        =   19791
         _ExtentY        =   7805
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         HeaderStyle     =   3
         MethodHoldFields=   -1  'True
         AllowEdit       =   0   'False
         BorderStyle     =   3
         GroupByBoxVisible=   0   'False
         RowHeaders      =   -1  'True
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmEMSSD10.frx":0000
         FormatStyle(2)  =   "frmEMSSD10.frx":015C
         FormatStyle(3)  =   "frmEMSSD10.frx":020C
         FormatStyle(4)  =   "frmEMSSD10.frx":02C0
         FormatStyle(5)  =   "frmEMSSD10.frx":0398
         FormatStyle(6)  =   "frmEMSSD10.frx":0450
         FormatStyle(7)  =   "frmEMSSD10.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmEMSSD10.frx":0550
      End
   End
End
Attribute VB_Name = "frmEMSSD10"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSSD10"
Private Const SCREEN_ID = "EMSSD10"
Private Const TITLE_NAME = "สืบค้นความคืบหน้าในการแทงจำหน่ายครุภัณฑ์"

Private mCArray As CgrdArray
Private mCGridEx As CGridEX
Private Enum COL
   C_ORG_CODE = 1
   C_ORG_SUBCODE
   C_ORG_NAME
   C_JN5_DOC_NO
   C_JN5_DOC_DATE
   C_TYPE_CODE
   C_TYPE_NAME
   C_ASSET_CODE 'รหัสชื่อครุภัณฑ์สำนักงาน
   C_ASSET_NAME 'ชื่อครุภัณฑ์สำนักงาน
   C_MAKE_NAME ' รหัสยี่ห้อ
   C_ITEM_NO 'หมายเลขครุภัณฑ์สำนักงาน
   C_QUANTITY
   C_UNIT_PRICE
   C_TOTAL_PRICE
   C_JN5_REMARK
   C_JN6_DOC_DATE
   C_CURRENT_PRICE
   C_LAST_SALES_PRICE
   C_FLAG_DISPOSAL
   C_FLAG_APPROVE
   C_CNT_DISPOSAL
   C_COUNT
End Enum

Private Enum GRD
   C_NO
   C_ORG_FULL_CODE
   C_JN5_DOC_NO
   C_JN5_DOC_DATE
   C_TYPE_CODE
   C_TYPE_NAME
   C_ASSET_CODE 'รหัสชื่อครุภัณฑ์สำนักงาน
   C_ASSET_NAME 'ชื่อครุภัณฑ์สำนักงาน
   C_MAKE_NAME ' รหัสยี่ห้อ
   C_ITEM_NO 'หมายเลขครุภัณฑ์สำนักงาน
   C_QUANTITY
   C_UNIT_PRICE
   C_TOTAL_PRICE
   C_JN5_REMARK
   C_JN6_DOC_DATE
   C_CURRENT_PRICE
   C_LAST_SALES_PRICE
   C_FLAG_DISPOSAL
   C_FLAG_APPROVE
   C_CNT_DISPOSAL
   C_COUNT
End Enum

Private mJN5_ID As String
Private mJN5IntDocNo As String

Private Sub cboProductType_Click()
   On Error GoTo ErrHandle
   
   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo1_Change")
   Err.Raise gErrhandler.LastErrNo, "txtDocNo1_Change", gErrhandler.LastErrMsg
End Sub

Private Sub cmdClear_Click()
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   Call ClearGrid
   Call ClearTextBox
   ctlPrintFile.enabled = False
   mLock.UnlockUI
   If txtYear.enabled Then txtYear.SetFocus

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

Private Sub ClearTextBox()
   On Error GoTo ErrHandle
   Dim obj As control
            
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      End If
   Next
     
   mskOrgCode(0).Text = gConstOrgAddressFormat
   mskOrgCode(1).Text = gConstOrgAddressFormat

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearTextBox")
   Err.Raise gErrhandler.LastErrNo, "ClearTextBox", gErrhandler.LastErrMsg
End Sub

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

Private Sub cmdFind_Click(Index As Integer)
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If Index = 0 Then
      'frmEMSSD01s.Show 1 'ค้นหาเลขที่บันทึกข้อความ จน5.
      Call ShowPopUpDocNo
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

Private Sub cmdOrg_Click(Index As Integer)
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call ShowPopUpOrg_Addresss(Index)
   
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

Private Sub ShowPopUpOrg_Addresss(Index As Integer)
   On Error GoTo ErrHandle
   Dim frm As frmEMSS815
   Dim sOrgCode As String
   Set frm = New frmEMSS815
   frm.gAMPHUR_LEVEL = "Y"
   frm.gSCREEN_ID = "EMSS815"
   frm.gTITLE_NAME = "ค้นหา" & lblOrg(Index).Caption

   frm.show vbModal
   If Not frm.SelectCancel Then
      sOrgCode = frm.gORG_CODE
      sOrgCode = sOrgCode & "-" & frm.gORG_SUBCODE
      mskOrgCode(Index).Text = sOrgCode
      mskOrgCode(Index).tag = frm.gORG_ID
      txtOrgName(Index).Text = frm.gOrg_Name
      mLock.UnlockUI
      If mskOrgCode(Index).Visible And mskOrgCode(Index).enabled Then mskOrgCode(Index).SetFocus
   End If

   Unload frm

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpOrg_Addresss")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpOrg_Addresss", gErrhandler.LastErrMsg
End Sub

Private Sub ShowPopUpDocNo()
   On Error GoTo ErrHandle

   Dim frmSearch As frmEMSSD01s
   Set frmSearch = New frmEMSSD01s
   
   'frmSearch.PRODUCT_TYPE = GetProductType()
   frmSearch.ALL_ORG = True    ' ให้ค้นหาได้ทุกหน่วยงาน
   Call frmSearch.show(vbModal)

   If Not frmSearch.gDialogResult = vbOK Then GoTo BEFORE_EXIT
   
   With frmSearch
      mJN5_ID = .JN5_ID
      mJN5IntDocNo = .DOC_NO
      txtYear.Text = .BUDGET_YEAR
      SetProductType (.PRODUCT_TYPE)
      mskOrgCode(0).Text = Format_Org(.ORG_FULLCODE)
      txtOrgName(0).Text = .Org_Name
      mskOrgCode(1).Text = gConstOrgFormat
   End With
   
   txtDocNo.tag = mJN5_ID
   txtDocNo.Text = mJN5IntDocNo
   Call ClearGrid

   Unload frmSearch

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpDocNo")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpDocNo", gErrhandler.LastErrMsg
End Sub

Private Sub cmdSearch_Click()
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not LoadData Then GoTo BEFORE_EXIT
   Call bSetUI(Ready)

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

Private Sub ctlPrintFile_BeforePrint()
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   Dim pCondition As String
   Dim separateChar As String
   separateChar = ""
   If Len(Trim$(txtYear.Text)) > 0 Then
      pCondition = pCondition & separateChar & lblYear.Caption & " : " & txtYear.Text
      separateChar = ","
   End If
   If Len(Trim$(txtDocNo.Text)) > 0 Then
      pCondition = pCondition & separateChar & " " & lblDocNo.Caption & " : " & txtDocNo.Text
      separateChar = ","
   End If
   If Len(Trim$(txtOrgName(0).Text)) > 0 Then
      pCondition = pCondition & separateChar & " " & lblOrg(0).Caption & ":" & mskOrgCode(0).Text & " " & txtOrgName(0).Text
      separateChar = ","
   End If
   ctlPrintFile.ReportCondition = pCondition
   ctlPrintFile.UseDefault = False
   ctlPrintFile.FontSize = 10
   ctlPrintFile.HeaderFormat = "^3|^4|^4|^6|^4|^5|^4|^5|^7|^8|^4|^5|^5|^6|^6|^5|^5|^5|^4|^6;"
   ctlPrintFile.DataFormat = "^3|^4|^4|^5|<6|^4|<4|^5|<7|<8|>4|>5|>5|<6|^6|>5|>5|<5|^4|<6;"
   ctlPrintFile.AdjustFormat = "0.95|0.95|0.95|0.95|0.95|0.95|0.95|0.95|0.95|0.95|0.95|0.95|0.95|0.95|0.95|0.95|0.95|0.95|0.95|0.95|"
   ctlPrintFile.MarginLeft = 400
   ctlPrintFile.MarginRight = 400
   ctlPrintFile.GridData = grdEX
   ctlPrintFile.DGrd = mCGridEx
   ctlPrintFile.GridArr = mCArray
   ctlPrintFile.ReportName = TITLE_NAME
   ctlPrintFile.SCREEN_NO = SCREEN_ID
   ctlPrintFile.PrintColumn = GRD.C_COUNT
   Call ctlPrintFile.ReadyPrint

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "ctlPrintFile_BeforePrint")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Activate()
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = SCREEN_ID
    
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
   On Error GoTo ErrHandle

   If Not mCGridEx Is Nothing Then Set mCGridEx = Nothing
   If Not mCArray Is Nothing Then Set mCArray = Nothing
   If Not mLock Is Nothing Then Set mLock = Nothing
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
   On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call InitForm_Style(Me, True, True, False)
   Call InitialGrid
   Call LoadCboData
   Call bSetUI(Initial)
   
   ctlPrintFile.ReportName = TITLE_NAME
   ctlPrintFile.SCREEN_NO = SCREEN_ID
   
   mskOrgCode(0).Text = Format_OrgAddress(gUser.ORG_FULLCODE)
   txtOrgName(0).Text = gUser.Org_Name
   txtYear.Text = gUser.Default_Budget_Year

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

Private Function bSetUI(enScrMode As Enum_ScrMode) As Boolean
   On Error GoTo ErrHandle
   Select Case enScrMode
      Case Enum_ScrMode.Initial
         cmdExit.Visible = True: cmdExit.enabled = True
         ctlPrintFile.enabled = False
      Case Enum_ScrMode.Ready
         cmdExit.Visible = True: cmdExit.enabled = True
         ctlPrintFile.enabled = True
   End Select

   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "bSetUI")
   Err.Raise gErrhandler.LastErrNo, "bSetUI", gErrhandler.LastErrMsg
End Function

Private Sub LoadCboData()
On Error GoTo ErrHandle

   cboProductType.Clear
   cboProductType.AddItem ("ครุภัณฑ์สำนักงาน")
   cboProductType.AddItem ("ครุภัณฑ์สำรวจ")
   cboProductType.listindex = 0

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "loadCboData")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_Change(Index As Integer)
   On Error GoTo ErrHandle

   mskOrgCode(Index).tag = ""
   txtOrgName(Index).Text = ""
   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskAddress_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_GotFocus(Index As Integer)
   On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskOrgCode(Index))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskAddress_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If KeyCode = vbKeyReturn Then
      If mskOrgCode(Index).Text <> gConstOrgAddressFormat Then
         If Not GetOrg_ID(mskOrgCode(Index), "ศูนย์เครื่องจักรกล") Then GoTo BEFORE_EXIT
      End If
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskAddress_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function GetOrg_ID(mskAd As MaskEdBox, ByVal pCaption As String) As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim sData As String
   Dim pData(10) As String
   Dim mServiceName As String
   Dim sOrg_Code As String, sOrgSubCode As String
   GetOrg_ID = False

   Call SplitOrg_Code(mskAd.Text, sOrg_Code, sOrgSubCode)
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_INT_TYPE", "I") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_CODE", sOrg_Code) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_SUBCODE", sOrgSubCode) Then GoTo BEFORE_EXIT

   mServiceName = "E1_GetOrg"
   If Not CallService(gSaSc, mServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   sData = gSaSc.SASDGetValue(lngSout, "RET_CODE")
   If val(sData) = RET_DATA_NOT_FOUND Then
      Call GetResMsg(0, GetMsg(No_Data_Found, pCaption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
      sData = gSaSc.SASDGetValue(lngSout, "RET_MSG")
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If

   pData(0) = SASDGetValue(gSaSc, lngSout, "ORG_ID")
   pData(1) = SASDGetValue(gSaSc, lngSout, "ORG_NAME")
   pData(2) = SASDGetValue(gSaSc, lngSout, "ORG_CENTER")
   pData(3) = SASDGetValue(gSaSc, lngSout, "ORG_TASK")
   pData(4) = SASDGetValue(gSaSc, lngSout, "ORG_LEVEL")
   pData(5) = SASDGetValue(gSaSc, lngSout, "PRV_ID")
   'แก้ไขเกี่ยวกับ ADDRESS แต่ไม่ต้องการให้ index เลื่อน
   'pData(6) = SASDGetValue(gSaSc, lngSout, "ADDR1")
   'pData(7) = SASDGetValue(gSaSc, lngSout, "ADDR2")
   pData(6) = ""
   pData(7) = ""
   pData(8) = SASDGetValue(gSaSc, lngSout, "ORG_PORTION")
   pData(9) = SASDGetValue(gSaSc, lngSout, "STATUS")
   pData(10) = SASDGetValue(gSaSc, lngSout, "ORG_ID_PARENT")

   mskAd.Text = sOrg_Code & "-" & sOrgSubCode
   mskAd.tag = Trim$(pData(0))
   txtOrgName(mskAd.Index).Text = pData(1)

   GetOrg_ID = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetOrg_ID")
   Err.Raise gErrhandler.LastErrNo, "GetOrg_ID", gErrhandler.LastErrMsg
End Function

Private Sub SplitOrg_Code(ByVal pData As String, ByRef sOrgCode As String, ByRef sOrgSubCode As String)
   On Error GoTo ErrHandle

   sOrgCode = Mid$(pData, 1, 3)
   sOrgSubCode = Mid$(pData, 5, 2)

   sOrgCode = Replace(sOrgCode, "_", "0")
   sOrgSubCode = Replace(sOrgSubCode, "_", "0")

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SplitOrg_Code")
   Err.Raise gErrhandler.LastErrNo, "SplitOrg_Code", gErrhandler.LastErrMsg
End Sub

Private Sub txtDocNo_Change()
   On Error GoTo ErrHandle

   mJN5_ID = ""
   mJN5IntDocNo = ""
   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo1_Change")
   Err.Raise gErrhandler.LastErrNo, "txtDocNo1_Change", gErrhandler.LastErrMsg
End Sub

Private Sub txtDocNo_GotFocus()
   On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtDocNo)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo1_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtDocNo1_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid()
   On Error GoTo ErrHandle

   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEx.Rebind
   End If
   ctlPrintFile.ClearField
   ctlPrintFile.enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Sub txtDocNo_KeyDown(KeyCode As Integer, Shift As Integer)
'   On Error GoTo ErrHandle
'   If Not mLock.lockUI Then
'      Exit Sub
'   End If
'
'   If KeyCode = vbKeyReturn Then
'      If Not Validate_DocNo Then GoTo BEFORE_EXIT
'   End If
'
'BEFORE_EXIT:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Exit Sub
'ErrHandle:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo1_KeyDown")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
End Sub

Private Function Validate_DocNo() As Boolean
   On Error GoTo ErrHandle

   Validate_DocNo = False

   If Trim$(txtDocNo.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "เลขที่บันทึกข้อความ จน.5"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtDocNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   
'   mJN5IntDocNo = txtDocNo.Text
'   If Not GetData Then GoTo BEFORE_EXIT

   Validate_DocNo = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_DocNo")
   Err.Raise gErrhandler.LastErrNo, "Validate_DocNo", gErrhandler.LastErrMsg
End Function

Private Function GetData() As Boolean
   On Error GoTo ErrHandle
   Dim lngSin As Long
   Dim lngSout As Long
   Dim sServiceName As String

   Dim sData As String
   Dim sMsg As String
   sMsg = "อ้างถึงเลขที่บันทึก จน.5"

   GetData = False

   sServiceName = "E13_GetJN5"
   
   lngSin = gSaSc.SASDAlloc
   If Not modUtil.SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   'If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "PRODUCT_TYPE", GetProductType()) Then GoTo BEFORE_EXIT
   
   If mJN5_ID <> "" Then
      If Not SASDAddVar(gSaSc, lngSin, "JN5_ID", mJN5_ID) Then GoTo BEFORE_EXIT
   ElseIf mJN5IntDocNo <> "" Then
      If Not SASDAddVar(gSaSc, lngSin, "DOC_NO", mJN5IntDocNo) Then GoTo BEFORE_EXIT
   Else
      Call MsgBox("Coding bug mJN5_ID && mJN5IntDocNo are gone", vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If
   
   If Not modUtil.CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   sData = gSaSc.SASDGetValue(lngSout, "RET_CODE")
   
   If val(sData) = RET_DATA_NOT_FOUND Then
      Call GetResMsg(0, GetMsg(No_Data_Found, sMsg), , vbInformation, MSG_TITLE_INFORMATION)
      GoTo BEFORE_EXIT
   ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
      sData = gSaSc.SASDGetValue(lngSout, "RET_MSG")
      Call GetResMsg(ERR_CODE_LOAD_FAIL, sMsg, sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If
   ' If Not SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   
   mJN5_ID = SASDGetValue(gSaSc, lngSout, "JN5_ID")
   mJN5IntDocNo = SASDGetValue(gSaSc, lngSout, "DOC_NO")
   txtDocNo.Text = mJN5IntDocNo
   
   GetData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub txtYear_Change()
   On Error GoTo ErrHandle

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

Private Function ValidateData() As Boolean
   On Error GoTo ErrHandle
   Dim sOrgCode As String, sOrgSubCode As String
   Dim sCode As String
   Dim ErrCode As Long
   Dim bFocusFrom As Boolean
   
   ValidateData = False

   If Not Validate_Year(txtYear, True) Then
      mLock.UnlockUI
      If txtYear.enabled Then txtYear.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Trim$(txtDocNo.Text) <> "" And InStr(1, Trim$(txtDocNo.Text), "*") <= 0 Then
      If Not Validate_DocNo Then
         mLock.UnlockUI
         If txtDocNo.enabled Then txtDocNo.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not Global_Validate_OrgCode_FromTo(mskOrgCode(0), mskOrgCode(1), txtOrgName(0), txtOrgName(1), False, bFocusFrom) Then
      mLock.UnlockUI
      If bFocusFrom Then
         If mskOrgCode(0).Visible And mskOrgCode(0).enabled Then
            mskOrgCode(0).SetFocus
         End If
      Else
         If mskOrgCode(1).Visible And mskOrgCode(1).enabled Then
            mskOrgCode(1).SetFocus
         End If
      End If
      GoTo BEFORE_EXIT
   End If
   
'   If MskAddress.Text <> gConstOrgAddressFormat Then
'      Call SplitOrg_Code(MskAddress.Text, sOrgCode, sOrgSubCode)
'      MskAddress.Text = sOrgCode & "-" & sOrgSubCode
'      If Not Validate_MskOrgAddress(MskAddress, True, "ศูนย์เครื่องจักรกล") Then
'         mLock.UnlockUI
'         If MskAddress.enabled Then MskAddress.SetFocus
'         GoTo BEFORE_EXIT
'      Else
'         If Not GetOrg_ID(MskAddress, "ศูนย์เครื่องจักรกล") Then
'            mLock.UnlockUI
'            If MskAddress.enabled Then MskAddress.SetFocus
'            GoTo BEFORE_EXIT
'         End If
'      End If
'   End If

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
   Dim lngRowCount As Long, lngColCount As Long
   Dim sData As String
   Dim pData() As String, pDataReturn() As String
   Dim i As Long
   Dim mServiceName As String
   Dim cls As clsPipeData

   Dim inBUDGET_TYPE As String
   Dim inBUDGET_YEAR As String
   Dim inPRODUCT_TYPE As String
   Dim inJN5_DOC_NO As String
   Dim inORG_CODE_FR As String
   Dim inORG_CODE_TO As String

   LoadData = False
   mCArray.Clear

   inBUDGET_TYPE = gCurrBudgetEquipType
   inBUDGET_YEAR = Trim$(txtYear.Text)
   inPRODUCT_TYPE = IIf(cboProductType.listindex = 0, PRODUCT_TYPE_OFFICE, PRODUCT_TYPE_SURVEY)
   inJN5_DOC_NO = Trim$(txtDocNo.Text)
   
   If mskOrgCode(0).Text <> gConstOrgAddressFormat Then
      inORG_CODE_FR = Replace$(Trim$(mskOrgCode(0).Text), "-", "")
   End If
   If mskOrgCode(1).Text <> gConstOrgAddressFormat Then
      inORG_CODE_TO = Replace$(Trim$(mskOrgCode(1).Text), "-", "")
   End If

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_TYPE", inBUDGET_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", inBUDGET_YEAR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PRODUCT_TYPE", inPRODUCT_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "JN5_DOC_NO", inJN5_DOC_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_FR", inORG_CODE_FR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_TO", inORG_CODE_TO) Then GoTo BEFORE_EXIT
   

   mServiceName = "E13_SrhOffEqDisposal"
   If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
 
   lngRowCount = gSaSc.SASDGetValue(rcode, "ROW_COUNT")
   Set cls = New clsPipeData
   If Not cls.init(gSaSc, ColumnPipe, lngRowCount, COL.C_COUNT, rcode) Then
      GoTo BEFORE_EXIT
   End If

   ReDim pData(COL.C_COUNT) As String
   Dim temp As String

   Call cls.SetValue(COL.C_ORG_CODE, "ORG_CODE")
   Call cls.SetValue(COL.C_ORG_SUBCODE, "ORG_SUBCODE")
   Call cls.SetValue(COL.C_ORG_NAME, "ORG_NAME")
   Call cls.SetValue(COL.C_JN5_DOC_NO, "JN5_DOC_NO")
   Call cls.SetValue(COL.C_JN5_DOC_DATE, "JN5_DOC_DATE")
   Call cls.SetValue(COL.C_TYPE_CODE, "TYPE_CODE")
   Call cls.SetValue(COL.C_TYPE_NAME, "TYPE_NAME")
   Call cls.SetValue(COL.C_ASSET_CODE, "ASSET_CODE")
   Call cls.SetValue(COL.C_ASSET_NAME, "ASSET_NAME")
   Call cls.SetValue(COL.C_MAKE_NAME, "MAKE_NAME")
   Call cls.SetValue(COL.C_ITEM_NO, "ITEM_NO")
   Call cls.SetValue(COL.C_QUANTITY, "QUANTITY")
   Call cls.SetValue(COL.C_UNIT_PRICE, "UNIT_PRICE")
   Call cls.SetValue(COL.C_TOTAL_PRICE, "TOTAL_PRICE")
   Call cls.SetValue(COL.C_JN5_REMARK, "JN5_REMARK")
   Call cls.SetValue(COL.C_JN6_DOC_DATE, "JN6_DOC_DATE")
   Call cls.SetValue(COL.C_CURRENT_PRICE, "CURRENT_PRICE")
   Call cls.SetValue(COL.C_LAST_SALES_PRICE, "LAST_SALES_PRICE")
   Call cls.SetValue(COL.C_FLAG_DISPOSAL, "FLAG_DISPOSAL")
   Call cls.SetValue(COL.C_FLAG_APPROVE, "FLAG_APPROVE")
   Call cls.SetValue(COL.C_CNT_DISPOSAL, "CNT_DISPOSAL")

   For i = 0 To lngRowCount - 1

      pData(GRD.C_NO) = i + 1
      temp = ""
      temp = cls.GetValue(COL.C_ORG_CODE) & cls.GetValue(COL.C_ORG_SUBCODE)
      pData(GRD.C_ORG_FULL_CODE) = Format_OrgAddress(temp, True) & ":" & Trim$(cls.GetValue(COL.C_ORG_NAME))
      pData(GRD.C_JN5_DOC_NO) = cls.GetValue(COL.C_JN5_DOC_NO)
      pData(GRD.C_JN5_DOC_DATE) = ThaiDate(cls.GetValue(COL.C_JN5_DOC_DATE), True)
      pData(GRD.C_TYPE_CODE) = cls.GetValue(COL.C_TYPE_CODE)
      pData(GRD.C_TYPE_NAME) = Format_Number(cls.GetValue(COL.C_TYPE_NAME), 2, True)
      pData(GRD.C_ASSET_CODE) = cls.GetValue(COL.C_ASSET_CODE)
      pData(GRD.C_ASSET_NAME) = cls.GetValue(COL.C_ASSET_NAME)
      pData(GRD.C_MAKE_NAME) = cls.GetValue(COL.C_MAKE_NAME)
      pData(GRD.C_ITEM_NO) = cls.GetValue(COL.C_ITEM_NO)
      pData(GRD.C_QUANTITY) = cls.GetValue(COL.C_QUANTITY)
      pData(GRD.C_UNIT_PRICE) = Format_Number(cls.GetValue(COL.C_UNIT_PRICE), 2, True)
      pData(GRD.C_TOTAL_PRICE) = Format_Number(cls.GetValue(COL.C_TOTAL_PRICE), 2, True)
      pData(GRD.C_JN5_REMARK) = cls.GetValue(COL.C_JN5_REMARK)
      pData(GRD.C_JN6_DOC_DATE) = ThaiDate(cls.GetValue(COL.C_JN6_DOC_DATE))
      pData(GRD.C_CURRENT_PRICE) = Format_Number(cls.GetValue(COL.C_CURRENT_PRICE), 2, True)
      pData(GRD.C_LAST_SALES_PRICE) = Format_Number(cls.GetValue(COL.C_LAST_SALES_PRICE), 2, True)
      pData(GRD.C_FLAG_DISPOSAL) = cls.GetValue(COL.C_FLAG_DISPOSAL)
      pData(GRD.C_FLAG_APPROVE) = cls.GetValue(COL.C_FLAG_APPROVE)
      pData(GRD.C_CNT_DISPOSAL) = cls.GetValue(COL.C_CNT_DISPOSAL)
   
      If Trim$(pData(GRD.C_JN6_DOC_DATE)) = "" Then
         pData(GRD.C_FLAG_DISPOSAL) = ""
         pData(GRD.C_FLAG_APPROVE) = ""
         pData(GRD.C_CNT_DISPOSAL) = ""
         pData(GRD.C_CURRENT_PRICE) = ""
         pData(GRD.C_LAST_SALES_PRICE) = ""
      Else
         If Trim$(pData(GRD.C_FLAG_DISPOSAL)) = FLAG_Y Then
            pData(GRD.C_FLAG_DISPOSAL) = "จำหน่าย"
         ElseIf Trim$(pData(GRD.C_FLAG_DISPOSAL)) = FLAG_N Then
            pData(GRD.C_FLAG_DISPOSAL) = "ระงับ"
         Else
            pData(GRD.C_FLAG_DISPOSAL) = ""
         End If
      
         If Trim$(pData(GRD.C_FLAG_APPROVE)) = FLAG_Y Then
            pData(GRD.C_FLAG_APPROVE) = gConstFLAG_APPROVE_Y
         ElseIf Trim$(pData(GRD.C_FLAG_APPROVE)) = FLAG_N Then
            pData(GRD.C_FLAG_APPROVE) = gConstFLAG_APPROVE_N
         Else
            pData(GRD.C_FLAG_APPROVE) = ""
         End If
          
         If pData(GRD.C_CNT_DISPOSAL) <> "0" Then
            pData(GRD.C_CNT_DISPOSAL) = "จำหน่ายแล้ว"
         Else
            pData(GRD.C_CNT_DISPOSAL) = ""
         End If
      End If
      mCArray.Add pData
   Next

   LoadData = True

BEFORE_EXIT:
   mCGridEx.Rebind
   Set cls = Nothing
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub InitialGrid()
   On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Call Grid_Init_Default(grdEX, False, True, False)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำ" & vbCrLf & "ดับ" & vbCrLf & "ที่", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เครื่องจักรกล", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่" & vbCrLf & "บันทึก" & vbCrLf & "จน.5", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จัดทำ" & vbCrLf & "จน.5", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสประเภท" & vbCrLf & "ครุภัณฑ์", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อประเภท" & vbCrLf & "ครุภัณฑ์", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสครุภัณฑ์", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อครุภัณฑ์", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยี่ห้อ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขครุภัณฑ์", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวน", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคา" & vbCrLf & "ต่อหน่วย", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคารวม", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเหตุ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จัดทำ" & vbCrLf & "จน.6", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคา" & vbCrLf & "ที่เหลือ" & vbCrLf & "ในปัจจุบัน", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาขาย" & vbCrLf & "ทอดตลาด" & vbCrLf & "ครั้งสุดท้าย", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ควร" & vbCrLf & "จำหน่าย/" & vbCrLf & "ระงับ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "อนุมัติ/" & vbCrLf & "ไม่อนุมัติ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 2, jgexAlignLeft)

   m_TotalWidth = 27
   Call CrateGrid(grdEX, m_GXColumns, m_TotalWidth)

   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   Call mCArray.init(GRD.C_COUNT)
   Call mCGridEx.InitObject(grdEX, mCArray, , False)
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True

   With grdEX.Columns
      .Item(1).Width = 615
      .Item(2).Width = 1395
      .Item(3).Width = 1275
      .Item(4).Width = 1170
      .Item(5).Width = 1530
      .Item(6).Width = 1710
      .Item(7).Width = 975
      .Item(8).Width = 1935
      .Item(9).Width = 1650
      .Item(10).Width = 1995
      .Item(11).Width = 1080
      .Item(12).Width = 1095
      .Item(13).Width = 990
      .Item(14).Width = 1650
      .Item(15).Width = 1170
      .Item(16).Width = 1665
      .Item(17).Width = 2175
      .Item(18).Width = 1410
      .Item(19).Width = 1245
      .Item(20).Width = 950
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitialGrid")
   Err.Raise gErrhandler.LastErrNo, "InitialGrid", gErrhandler.LastErrMsg
End Sub

Private Function GetProductType() As String
On Error GoTo ErrHandle
   
   Dim sProductType As String
   
   If cboProductType.listindex = 0 Then
      sProductType = PRODUCT_TYPE_OFFICE
   Else
      sProductType = PRODUCT_TYPE_SURVEY
   End If

   GetProductType = sProductType

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetProductType")
   Err.Raise gErrhandler.LastErrNo, "GetProductType", gErrhandler.LastErrMsg
End Function

Private Sub SetProductType(value As String)
On Error GoTo ErrHandle
  
   If value = PRODUCT_TYPE_OFFICE Then
      cboProductType.listindex = 0
   Else
      cboProductType.listindex = 1
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetProductType")
   Err.Raise gErrhandler.LastErrNo, "SetProductType", gErrhandler.LastErrMsg
End Sub
