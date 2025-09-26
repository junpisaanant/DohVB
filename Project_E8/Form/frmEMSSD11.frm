VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSSD11 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   9405
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   14565
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   9405
   ScaleWidth      =   14565
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6570
      Left            =   60
      TabIndex        =   15
      Top             =   -90
      Width           =   11550
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการสืบค้น"
         Height          =   1160
         Left            =   90
         TabIndex        =   16
         Top             =   140
         Width           =   11320
         Begin VB.CommandButton cmdJN5 
            Caption         =   "..."
            Height          =   315
            Left            =   9030
            TabIndex        =   3
            TabStop         =   0   'False
            Top             =   330
            Width           =   375
         End
         Begin VB.ComboBox cboProductType 
            Height          =   315
            Left            =   3570
            Style           =   2  'Dropdown List
            TabIndex        =   1
            Top             =   330
            Width           =   1965
         End
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   315
            Index           =   2
            Left            =   2400
            TabIndex        =   5
            TabStop         =   0   'False
            Top             =   710
            Width           =   375
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   375
            Left            =   9980
            TabIndex        =   9
            Top             =   660
            Width           =   1185
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   375
            Left            =   9980
            TabIndex        =   8
            Top             =   225
            Width           =   1185
         End
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   315
            Index           =   0
            Left            =   6640
            TabIndex        =   7
            TabStop         =   0   'False
            Top             =   710
            Width           =   375
         End
         Begin EMS.SmartTextBox txtDescAdderss 
            Height          =   315
            Left            =   2805
            TabIndex        =   13
            TabStop         =   0   'False
            Top             =   705
            Width           =   2740
            _ExtentX        =   4842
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
         Begin EMS.SmartTextBox txtYear 
            Height          =   315
            Left            =   1695
            TabIndex        =   0
            Top             =   330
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
         Begin MSMask.MaskEdBox MskAddress 
            Height          =   315
            Left            =   1695
            TabIndex        =   4
            Top             =   705
            Width           =   690
            _ExtentX        =   1217
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtDescAddress2 
            Height          =   315
            Left            =   7035
            TabIndex        =   14
            TabStop         =   0   'False
            Top             =   705
            Width           =   2740
            _ExtentX        =   4842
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
         Begin MSMask.MaskEdBox MskAddress2 
            Height          =   315
            Left            =   5925
            TabIndex        =   6
            Top             =   710
            Width           =   690
            _ExtentX        =   1217
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtJN5 
            Height          =   315
            Left            =   7020
            TabIndex        =   2
            Top             =   330
            Width           =   2000
            _ExtentX        =   3519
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
         Begin VB.Label lblJN5 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่บันทึก จน.5"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5760
            TabIndex        =   21
            Top             =   390
            Width           =   1185
         End
         Begin VB.Label lblProductType 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "กลุ่มครุภัณท์"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   2610
            TabIndex        =   20
            Top             =   390
            Width           =   840
         End
         Begin VB.Label lblOrg 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ศูนย์เครื่องจักรกล"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   360
            TabIndex        =   19
            Top             =   765
            Width           =   1260
         End
         Begin VB.Label lblYear 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ประจำปีงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   315
            TabIndex        =   18
            Top             =   390
            Width           =   1305
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5670
            TabIndex        =   17
            Top             =   770
            Width           =   225
         End
      End
      Begin GridEX20.GridEX GridEX1 
         Height          =   5145
         Left            =   100
         TabIndex        =   10
         Top             =   1320
         Width           =   11320
         _ExtentX        =   19976
         _ExtentY        =   9075
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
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
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmEMSSD11.frx":0000
         FormatStyle(2)  =   "frmEMSSD11.frx":015C
         FormatStyle(3)  =   "frmEMSSD11.frx":020C
         FormatStyle(4)  =   "frmEMSSD11.frx":02C0
         FormatStyle(5)  =   "frmEMSSD11.frx":0398
         FormatStyle(6)  =   "frmEMSSD11.frx":0450
         ImageCount      =   0
         PrinterProperties=   "frmEMSSD11.frx":0530
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10245
      TabIndex        =   12
      Top             =   6525
      Width           =   1335
   End
   Begin EMS.uEMSPrintSearch ctlPrintFile 
      Height          =   495
      Left            =   60
      TabIndex        =   11
      Top             =   6495
      Width           =   9765
      _ExtentX        =   17224
      _ExtentY        =   873
   End
End
Attribute VB_Name = "frmEMSSD11"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSSD11"
Private Const SCREEN_ID = "EMSSD11"
Private Const TITLE_NAME = "สืบค้นสถานะการจำหน่ายครุภัณฑ์"
Private Const mDebugMode = True
Private mCArray As CgrdArray
Private mCGridEx As CGridEX


Private Enum COL
    C_ORG_CODE
    C_ORG_SUBCODE
    C_ORG_NAME
    C_TYPE_NAME 'ชื่อประเภทครุภัณท์สำนักงาน
    C_MAKE_NAME 'ยี่ห้อ
    C_ASSET_NAME 'ชื่อครุภัณท์
    C_ITEM_NO 'หมายเลขครุภัณท์
    C_QUANTITY ' จำนวน
    C_JN5_DOC_NO
    C_JN5_DOC_DATE
    C_JN6_DOC_DATE
    C_APPROVE_DATE
    C_ANN_DATE
    C_DISPOSAL_DATE
    C_P126_DOC_DATE
    C_COUNT
End Enum

Private Enum GRD
    C_NO
    C_ORG_NAME
    C_TYPE_NAME 'ชื่อประเภทครุภัณท์
    C_MAKE_NAME 'ยี่ห้อ
    C_ASSET_NAME 'ชื่อครุภัณท์
    C_ITEM_NO 'หมายเลขครุภัณท์
    C_QUANTITY ' จำนวน
    C_JN5_DOC_NO
    C_JN5_DOC_DATE
    C_JN6_DOC_DATE
    C_APPROVE_DATE
    C_ANN_DATE
    C_DISPOSAL_DATE
    C_P126_DOC_DATE
    C_COUNT
End Enum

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
Call bSetUI(Initial)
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

   If Index = 1 Then
   ElseIf Index = 0 Then
      Call ShowPopUpOrg_Addresss(MskAddress2, txtDescAddress2)
      mLock.UnlockUI
      If MskAddress.enabled Then MskAddress.SetFocus
   ElseIf Index = 2 Then
      Call ShowPopUpOrg_Addresss(MskAddress, txtDescAdderss)
      mLock.UnlockUI
      If MskAddress.enabled Then MskAddress.SetFocus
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

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   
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

Private Sub cmdJN5_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call ShowPopUpDocNo
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdJN5_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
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
      txtJN5.tag = .JN5_ID
      txtJN5.Text = .DOC_NO
      txtYear.Text = .BUDGET_YEAR
      SetProductType (.PRODUCT_TYPE)
      MskAddress.Text = Format_Org(.ORG_FULLCODE)
      txtDescAdderss.Text = .Org_Name
      MskAddress2.Text = gConstOrgFormat
   End With

   Call ClearGrid

   Unload frmSearch

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpDocNo")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpDocNo", gErrhandler.LastErrMsg
End Sub

Private Sub txtJN5_KeyDown(KeyCode As Integer, Shift As Integer)
'   On Error GoTo ErrHandle
'   If Not mLock.lockUI Then
'      Exit Sub
'   End If
'
'   If KeyCode <> vbKeyReturn Then GoTo BEFORE_EXIT
'
'   If Not Validate_DocNo Then GoTo BEFORE_EXIT
'
'   If Not GetData Then GoTo BEFORE_EXIT
'
'BEFORE_EXIT:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Exit Sub
'ErrHandle:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Call gErrhandler.LogError(MODULE_NAME, "txtJN5_KeyDown")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
End Sub

Private Function Validate_DocNo() As Boolean
   On Error GoTo ErrHandle

   Validate_DocNo = False

   If Trim$(txtJN5.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "เลขที่บันทึกข้อความ จน.5"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtJN5.SetFocus
      GoTo BEFORE_EXIT
   End If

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
   
   Dim sDocID As String
   Dim sDocNo As String
   Dim sData As String
   Dim sMsg As String
   sMsg = "อ้างถึงเลขที่บันทึก จน.5"

   GetData = False

   sServiceName = "E13_GetJN5"
   
   sDocID = txtJN5.tag
   sDocNo = txtJN5.Text
   
   lngSin = gSaSc.SASDAlloc
   If Not modUtil.SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "PRODUCT_TYPE", GetProductType()) Then GoTo BEFORE_EXIT
   
   If sDocID <> "" Then
      If Not SASDAddVar(gSaSc, lngSin, "JN5_ID", sDocID) Then GoTo BEFORE_EXIT
   ElseIf sDocNo <> "" Then
      If Not SASDAddVar(gSaSc, lngSin, "DOC_NO", sDocNo) Then GoTo BEFORE_EXIT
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
   
   sDocID = SASDGetValue(gSaSc, lngSout, "JN5_ID")
   sDocNo = SASDGetValue(gSaSc, lngSout, "DOC_NO")
   txtJN5.tag = sDocID
   txtJN5.Text = sDocNo
   
   GetData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If Not ValidateData Then GoTo BEFORE_EXIT
      If Not LoadData Then
      ctlPrintFile.enabled = False
      GoTo BEFORE_EXIT
   End If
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
      pCondition = pCondition & separateChar & lblYear.Caption & " " & txtYear.Text
      separateChar = ","
   End If
   If Len(Trim$(txtDescAdderss.Text)) > 0 Then
      pCondition = pCondition & separateChar & lblOrg.Caption & ":" & MskAddress.Text & " " & txtDescAdderss.Text
      If Len(Trim$(txtDescAddress2.Text)) > 0 And (Trim$(MskAddress.Text) <> Trim$(MskAddress2.Text)) Then
         pCondition = pCondition & " " & Label1.Caption & ":" & MskAddress2.Text & " " & txtDescAddress2.Text
      End If
   End If
   
   ctlPrintFile.ReportCondition = pCondition
   ctlPrintFile.UseDefault = False
   ctlPrintFile.FontSize = 10
   ctlPrintFile.HeaderFormat = "^2|^5|^5|^4|^5|^5|^3|^5|^3|^3|^3|^4|^4|^4;"
   ctlPrintFile.DataFormat = "^2|<5|<5|<4|<5|<5|>3|^5|^3|^3|^3|^4|^4|^4;"
   ctlPrintFile.AdjustFormat = "0.95|0.95|0.95|0.95|0.95|0.95|0.95|0.95|0.95|0.95|0.95|0.95|0.95|0.95|"
   ctlPrintFile.MarginLeft = 700
   ctlPrintFile.MarginRight = 700
   ctlPrintFile.GridData = GridEX1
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
   
   MskAddress.Text = Format_OrgAddress(gUser.ORG_FULLCODE)
   txtDescAdderss.Text = gUser.Org_Name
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

Private Sub InitialGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Call Grid_Init_Default(GridEX1, False, True, True)
m_TotalWidth = 24
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 1, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เครื่องจักรกล", 5, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อประเภทครุภัณฑ์", 4, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยี่ห้อ", 3, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อครุภัณฑ์", 4, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขครุภัณฑ์", 5, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวน", 2, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ จน.5", 3, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ จน.5", 3, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ จน.6", 3, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่อนุมัติ", 3, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ทำประกาศ" & vbCrLf & "ขายทอดตลาด", 5, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่บันทึกผลการ" & vbCrLf & "ขายทอดตลาด", 5, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ พ.1-26", 3, jgexAlignCenter)

Call CrateGrid(GridEX1, m_GXColumns, m_TotalWidth)
Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray
Call mCArray.init(GRD.C_COUNT)
Call mCGridEx.InitObject(GridEX1, mCArray, , False)
mCGridEx.AutoSortColumn = False
mCGridEx.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitialGrid")
   Err.Raise gErrhandler.LastErrNo, "InitialGrid", gErrhandler.LastErrMsg
End Sub

Private Function bSetUI(enScrMode As Enum_ScrMode) As Boolean
On Error GoTo ErrHandle
   Select Case enScrMode
      Case Enum_ScrMode.Initial
         ctlPrintFile.enabled = False
         cmdExit.Visible = True: cmdExit.enabled = True
      Case Enum_ScrMode.Ready
         ctlPrintFile.enabled = True
         cmdExit.Visible = True: cmdExit.enabled = True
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

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
Dim sOrgCode As String, sOrgSubCode As String
Dim sCode As String
Dim Index As Long
Dim sMsg As String
Dim ErrCode As Long
ValidateData = False


   If Not Validate_Year(txtYear, True) Then
      mLock.UnlockUI
      If txtYear.enabled Then txtYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If MskAddress.Text <> gConstOrgAddressFormat Then
      Call SplitOrg_Code(MskAddress.Text, sOrgCode, sOrgSubCode)
      MskAddress.Text = sOrgCode & "-" & sOrgSubCode
      If Not Validate_MskOrgAddress(MskAddress, True, "ศูนย์เครื่องจักรกล (จาก)") Then
         mLock.UnlockUI
         If MskAddress.enabled Then MskAddress.SetFocus
         GoTo BEFORE_EXIT
      Else
         If Not GetOrg_ID(MskAddress, "ศูนย์เครื่องจักรกล (จาก)", txtDescAdderss) Then
            mLock.UnlockUI
            If MskAddress.enabled Then MskAddress.SetFocus
            GoTo BEFORE_EXIT
         End If
      End If
   End If
   
   If MskAddress2.Text = gConstOrgAddressFormat Then MskAddress2.Text = MskAddress.Text

   If MskAddress2.Text <> gConstOrgAddressFormat Then
      Call SplitOrg_Code(MskAddress2.Text, sOrgCode, sOrgSubCode)
      MskAddress2.Text = sOrgCode & "-" & sOrgSubCode
      If Not Validate_MskOrgAddress(MskAddress2, True, "ศูนย์เครื่องจักรกล (ถึง)") Then
         mLock.UnlockUI
         If MskAddress2.enabled Then MskAddress2.SetFocus
         GoTo BEFORE_EXIT
      Else
         If Not GetOrg_ID(MskAddress2, "ศูนย์เครื่องจักรกล (ถึง)", txtDescAddress2) Then
            mLock.UnlockUI
            If MskAddress2.enabled Then MskAddress2.SetFocus
            GoTo BEFORE_EXIT
         End If
      End If
   End If
   
      If Not CheckOrgFromTo(MskAddress.Text, MskAddress2.Text, "ศูนย์เครื่องจักรกล (จาก)", "ศูนย์เครื่องจักรกล (ถึง)") Then
      Me.enabled = True
      If MskAddress.enabled Then MskAddress.SetFocus
      GoTo BEFORE_EXIT
   End If
   
ValidateData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub MskAddress2_Change()
On Error GoTo ErrHandle


txtDescAddress2.Text = ""
Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskAddress2_Change")
   Err.Raise gErrhandler.LastErrNo, "MskAddress2_Change", gErrhandler.LastErrMsg
End Sub

Private Sub MskAddress_Change()
On Error GoTo ErrHandle

txtDescAdderss.Text = ""
Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskAddress_Change")
   Err.Raise gErrhandler.LastErrNo, "MskAddress_Change", gErrhandler.LastErrMsg
End Sub

Private Sub MskAddress2_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightMaskEdBox(MskAddress2)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskAddress_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskAddress_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightMaskEdBox(MskAddress)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskAddress_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskAddress_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

If KeyCode = vbKeyReturn Then
   If MskAddress.Text <> gConstOrgAddressFormat Then
      If Not GetOrg_ID(MskAddress, "ศูนย์เครื่องจักรกล (จาก)", txtDescAdderss) Then GoTo BEFORE_EXIT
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

Private Sub MskAddress2_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

If KeyCode = vbKeyReturn Then
   If MskAddress2.Text <> gConstOrgAddressFormat Then
      If Not GetOrg_ID(MskAddress2, "ศูนย์เครื่องจักรกล (ถึง)", txtDescAddress2) Then GoTo BEFORE_EXIT
   End If
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskAddress2_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtTypeCodeFrom_Change()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
Call ClearGrid


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtTypeCodeFrom_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function GetOrg_ID(mskAd As MaskEdBox, ByVal pCaption As String, DescAdderss As SmartTextBox) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pData(10) As String
Dim mServiceName As String
Dim sOrg_Code As String, sOrgSubCode As String
GetOrg_ID = False

Call SplitOrg_Code(mskAd.Text, sOrg_Code, sOrgSubCode)
pSASD = gSaSc.SASDAlloc
If Not modUtil.SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_INT_TYPE", "I") Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_CODE", sOrg_Code) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_SUBCODE", sOrgSubCode) Then GoTo BEFORE_EXIT

mServiceName = "E1_GetOrg"
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DATA_NOT_FOUND Then
   Call GetResMsg(0, GetMsg(No_Data_Found, pCaption), , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

pData(0) = SASDGetValue(gSaSc, rcode, "ORG_ID")
pData(1) = SASDGetValue(gSaSc, rcode, "ORG_NAME")
pData(2) = SASDGetValue(gSaSc, rcode, "ORG_CENTER")
pData(3) = SASDGetValue(gSaSc, rcode, "ORG_TASK")
pData(4) = SASDGetValue(gSaSc, rcode, "ORG_LEVEL")
pData(5) = SASDGetValue(gSaSc, rcode, "PRV_ID")
'แก้ไขเกี่ยวกับ ADDRESS แต่ไม่ต้องการให้ index เลื่อน
'pData(6) = SASDGetValue(gSaSc, rcode, "ADDR1")
'pData(7) = SASDGetValue(gSaSc, rcode, "ADDR2")
pData(6) = ""
pData(7) = ""
pData(8) = SASDGetValue(gSaSc, rcode, "ORG_PORTION")
pData(9) = SASDGetValue(gSaSc, rcode, "STATUS")
pData(10) = SASDGetValue(gSaSc, rcode, "ORG_ID_PARENT")

mskAd.Text = sOrg_Code & "-" & sOrgSubCode
mskAd.tag = Trim$(pData(0))
DescAdderss.Text = pData(1)

GetOrg_ID = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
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


Private Sub ClearGrid()
On Error GoTo ErrHandle

   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEx.Rebind
   End If
   
   ctlPrintFile.enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Sub ShowPopUpOrg_Addresss(mskAd As MaskEdBox, DescAdderss As SmartTextBox)
On Error GoTo ErrHandle
Dim frm As frmEMSS815
Dim sOrgCode As String
Set frm = New frmEMSS815

frm.gAMPHUR_LEVEL = "Y"
'frm.gService_Type = gUser.Org_Level
frm.gService_Option = gOrgIntType.Internal
frm.gWITH_IN_ORG_LOGIN = FLAG_N
frm.gINCLUDE_SUB_ORG = FLAG_Y
frm.gCase = gConstCaseE8_EMSS805
frm.gSCREEN_ID = "EMSS815"
frm.gTITLE_NAME = "ค้นหา" & lblOrg.Caption
frm.show vbModal
If Not frm.SelectCancel Then
   sOrgCode = frm.gORG_CODE
   sOrgCode = sOrgCode & "-" & frm.gORG_SUBCODE
   mskAd.Text = sOrgCode
   mskAd.tag = frm.gORG_ID
   DescAdderss.Text = frm.gOrg_Name
   mLock.UnlockUI
   If mskAd.enabled Then mskAd.SetFocus
End If

Unload frm

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpOrg_Addresss")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpOrg_Addresss", gErrhandler.LastErrMsg
End Sub

Private Sub ClearTextBox()
On Error GoTo ErrHandle
Dim obj As control
            
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      End If
   Next
     
   MskAddress.Text = gConstOrgAddressFormat
   MskAddress2.Text = gConstOrgAddressFormat
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearTextBox")
   Err.Raise gErrhandler.LastErrNo, "ClearTextBox", gErrhandler.LastErrMsg
End Sub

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
Dim temp As String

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
inJN5_DOC_NO = Trim$(txtJN5.Text)
If MskAddress.Text <> gConstOrgAddressFormat Then
    inORG_CODE_FR = Replace$(Trim$(MskAddress.Text), "-", "")
End If
If MskAddress2.Text <> gConstOrgAddressFormat Then
    inORG_CODE_TO = Replace$(Trim$(MskAddress2.Text), "-", "")
End If

pSASD = gSaSc.SASDAlloc
If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

If Not SASDAddVar(gSaSc, pSASD, "BUDGET_TYPE", inBUDGET_TYPE) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", inBUDGET_YEAR) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "PRODUCT_TYPE", inPRODUCT_TYPE) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "JN5_DOC_NO", inJN5_DOC_NO) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_FR", inORG_CODE_FR) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_TO", inORG_CODE_TO) Then GoTo BEFORE_EXIT

mServiceName = "E13_SrhOffEqStatusDisposal"
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
 
 lngRowCount = gSaSc.SASDGetValue(rcode, "ROW_COUNT")
 Set cls = New clsPipeData
   If Not cls.init(gSaSc, ColumnPipe, lngRowCount, COL.C_COUNT, rcode) Then
      GoTo BEFORE_EXIT
   End If

ReDim pData(COL.C_COUNT) As String

    Call cls.SetValue(COL.C_ORG_CODE, "ORG_CODE")
    Call cls.SetValue(COL.C_ORG_SUBCODE, "ORG_SUBCODE")
    Call cls.SetValue(COL.C_ORG_NAME, "ORG_NAME")
    Call cls.SetValue(COL.C_TYPE_NAME, "TYPE_NAME")
    Call cls.SetValue(COL.C_MAKE_NAME, "MAKE_NAME")
    Call cls.SetValue(COL.C_ASSET_NAME, "ASSET_NAME")
    Call cls.SetValue(COL.C_ITEM_NO, "ITEM_NO")
    Call cls.SetValue(COL.C_QUANTITY, "QUANTITY")
    Call cls.SetValue(COL.C_JN5_DOC_NO, "JN5_DOC_NO")
    Call cls.SetValue(COL.C_JN5_DOC_DATE, "JN5_DOC_DATE")
    Call cls.SetValue(COL.C_JN6_DOC_DATE, "JN6_DOC_DATE")
    Call cls.SetValue(COL.C_APPROVE_DATE, "APPROVE_DATE")
    Call cls.SetValue(COL.C_ANN_DATE, "ANN_DATE")
    Call cls.SetValue(COL.C_DISPOSAL_DATE, "DISPOSAL_DATE")
    Call cls.SetValue(COL.C_P126_DOC_DATE, "P126_DOC_DATE")
    
For i = 0 To lngRowCount - 1
   temp = ""
   temp = cls.GetValue(COL.C_ORG_CODE) & cls.GetValue(COL.C_ORG_SUBCODE)
   pData(GRD.C_NO) = i + 1
   pData(GRD.C_ORG_NAME) = Format_OrgAddress(temp, True) & ":" & Trim$(cls.GetValue(COL.C_ORG_NAME))
   pData(GRD.C_TYPE_NAME) = cls.GetValue(COL.C_TYPE_NAME)
   pData(GRD.C_MAKE_NAME) = cls.GetValue(COL.C_MAKE_NAME)
   pData(GRD.C_ASSET_NAME) = cls.GetValue(COL.C_ASSET_NAME)
   pData(GRD.C_ITEM_NO) = cls.GetValue(COL.C_ITEM_NO)
   pData(GRD.C_QUANTITY) = cls.GetValue(COL.C_QUANTITY)
   pData(GRD.C_JN5_DOC_NO) = cls.GetValue(COL.C_JN5_DOC_NO)
   pData(GRD.C_JN5_DOC_DATE) = ThaiDate(cls.GetValue(COL.C_JN5_DOC_DATE), True)
   pData(GRD.C_JN6_DOC_DATE) = ThaiDate(cls.GetValue(COL.C_JN6_DOC_DATE), True)
   pData(GRD.C_APPROVE_DATE) = ThaiDate(cls.GetValue(COL.C_APPROVE_DATE), True)
   pData(GRD.C_ANN_DATE) = ThaiDate(cls.GetValue(COL.C_ANN_DATE), True)
   pData(GRD.C_DISPOSAL_DATE) = ThaiDate(cls.GetValue(COL.C_DISPOSAL_DATE), True)
   pData(GRD.C_P126_DOC_DATE) = ThaiDate(cls.GetValue(COL.C_P126_DOC_DATE), True)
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

Private Sub txtJN5_Change()
On Error GoTo ErrHandle

   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtJN5_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtJN5_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtJN5)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtJN5_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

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

