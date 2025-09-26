VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS825 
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
      TabIndex        =   7
      Top             =   6555
      Width           =   11550
      Begin VB.CommandButton cmdExit 
         Caption         =   "ออก"
         Height          =   375
         Left            =   10100
         TabIndex        =   5
         Top             =   45
         Width           =   1335
      End
      Begin EMS.uEMSPrintSearch ctlPrintFile 
         Height          =   495
         Left            =   60
         TabIndex        =   15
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
      TabIndex        =   6
      Top             =   0
      Width           =   11550
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการสืบค้น"
         Height          =   1080
         Left            =   135
         TabIndex        =   8
         Top             =   180
         Width           =   11265
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   315
            Index           =   1
            Left            =   3765
            TabIndex        =   11
            TabStop         =   0   'False
            Top             =   600
            Width           =   375
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงือนไข"
            Height          =   375
            Left            =   9690
            TabIndex        =   4
            Top             =   570
            Width           =   1200
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   375
            Left            =   9690
            TabIndex        =   3
            Top             =   150
            Width           =   1200
         End
         Begin EMS.SmartTextBox txtYear 
            Height          =   315
            Left            =   3075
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
         Begin EMS.SmartTextBox txtDescAdderss 
            Height          =   315
            Left            =   4155
            TabIndex        =   12
            TabStop         =   0   'False
            Top             =   600
            Width           =   3915
            _ExtentX        =   6906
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
            Left            =   6030
            TabIndex        =   1
            Top             =   225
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
            Left            =   7680
            TabIndex        =   14
            TabStop         =   0   'False
            Top             =   225
            Width           =   375
         End
         Begin MSMask.MaskEdBox MskAddress 
            Height          =   315
            Left            =   3075
            TabIndex        =   2
            Top             =   600
            Width           =   690
            _ExtentX        =   1217
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin VB.Label lblOrg 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ศูนย์เครื่องจักรกล"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1755
            TabIndex        =   13
            Top             =   660
            Width           =   1260
         End
         Begin VB.Label lblDocNo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "อ้างถึงเลขที่บันทึก จน.5 "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4350
            TabIndex        =   10
            Top             =   285
            Width           =   1650
         End
         Begin VB.Label lblYear 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ประจำปีงบประมาณ "
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1665
            TabIndex        =   9
            Top             =   285
            Width           =   1350
         End
      End
      Begin GridEX20.GridEX grdEX 
         Height          =   5170
         Left            =   135
         TabIndex        =   16
         Top             =   1300
         Width           =   11265
         _ExtentX        =   19870
         _ExtentY        =   9128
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
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmEMSS825.frx":0000
         FormatStyle(2)  =   "frmEMSS825.frx":015C
         FormatStyle(3)  =   "frmEMSS825.frx":020C
         FormatStyle(4)  =   "frmEMSS825.frx":02C0
         FormatStyle(5)  =   "frmEMSS825.frx":0398
         FormatStyle(6)  =   "frmEMSS825.frx":0450
         ImageCount      =   0
         PrinterProperties=   "frmEMSS825.frx":0530
      End
   End
End
Attribute VB_Name = "frmEMSS825"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS825"
Private Const SCREEN_ID = "EMSS825"
Private Const TITLE_NAME = "สืบค้นความคืบหน้าในการแทงจำหน่ายวัสดุเครื่องจักรกล"

Private mCArray As CgrdArray
Private mCGridEx As CGridEX

Private Const CONST_COL_COUNT = 21
Private Const CONST_NO = 0 '
Private Const CONST_ORG_CODE = 1
Private Const CONST_DOC_NO = 2
Private Const CONST_JN5_DOC_DATE = 3
Private Const CONST_make_code = 4
Private Const CONST_MAKE_NAME = 5
Private Const CONST_PART_CODE = 6
Private Const CONST_PART_NAME = 7
Private Const CONST_QUANTITY_1 = 8
Private Const CONST_UNIT_PRICE = 9
Private Const CONST_SUM_PRICE = 10
Private Const CONST_JN5_REMARK = 11
Private Const CONST_JN6_DOC_DATE = 12
Private Const CONST_CURRENT_PRICE = 13
Private Const CONST_LAST_SALES_PRICE = 14
Private Const CONST_FLAG_DISPOSAL_NAME = 15
Private Const CONST_FLAG_APPROVE_NAME = 16
Private Const CONST_PART_DISPOSAL_ID = 17
Private Const CONST_FLAG_DISPOSAL = 18
Private Const CONST_FLAG_APPROVE = 19
Private Const CONST_QUANTITY_2 = 20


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
     
   MskAddress.Text = gConstOrgAddressFormat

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
      'frmEMSS813.FrmCaption = "ค้นหาเลขที่บันทึกข้อความ จน5."
      'frmEMSS813.Show 1
      Call ShowPopUpDocNo
   ElseIf Index = 1 Then
      'frmEMSS815.Show 1 'หาหน่วยงาน
      Call ShowPopUpOrg_Addresss(MskAddress)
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

Private Sub ShowPopUpOrg_Addresss(mskAd As MaskEdBox)
On Error GoTo ErrHandle
Dim frm As frmEMSS815
Dim sOrgCode As String
Set frm = New frmEMSS815
frm.gAMPHUR_LEVEL = "Y"
frm.gSCREEN_ID = "EMSS815"
frm.gTITLE_NAME = "ค้นหา" & lblOrg.Caption
frm.gService_Type = gUser.Org_Level
frm.show vbModal
If Not frm.SelectCancel Then
   sOrgCode = frm.gORG_CODE
   sOrgCode = sOrgCode & "-" & frm.gORG_SUBCODE
   mskAd.Text = sOrgCode
   mskAd.tag = frm.gORG_ID
   txtDescAdderss.Text = frm.gOrg_Name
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

Private Sub ShowPopUpDocNo()
On Error GoTo ErrHandle

Dim sJN_ID As String, sDoc_Date As String
Dim sDOC_NO As String
Dim sUsrCreate As String, sUsrCreateDate As String
Dim sUsrUpdate As String, sUsrUpdateDate As String
Dim ErrCode As Long
Dim FrmPopUp As frmEMSS830

Set FrmPopUp = New frmEMSS830
    FrmPopUp.gORG_ID = ""    ' ให้ค้นหาได้ทุกหน่วยงาน
    FrmPopUp.gCase = gConstCaseJN5
    FrmPopUp.gService_Option = "JN5"
Load FrmPopUp

FrmPopUp.show vbModal
If FrmPopUp.gConfirm Then
   sJN_ID = FrmPopUp.gJN5_ID
   sDOC_NO = FrmPopUp.gDOC_NO
   sDoc_Date = FrmPopUp.gDOC_DATE
   sUsrCreate = FrmPopUp.gCREATE_USER
   sUsrCreateDate = FrmPopUp.gCREATE_DATETIME
   sUsrUpdate = FrmPopUp.gUPDATE_USER
   sUsrUpdateDate = FrmPopUp.gUPDATE_DATETIME
   
   txtYear.Text = FrmPopUp.gBUDGET_YEAR
   MskAddress.Text = Format_Org(FrmPopUp.gORG_FULLCODE)
   txtDescAdderss.Text = FrmPopUp.gOrg_Name
   Unload FrmPopUp
   txtDocNo.Text = sDOC_NO
   txtDocNo.tag = sJN_ID
End If
Unload FrmPopUp

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpDocNo")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpDocNo", gErrhandler.LastErrMsg
End Sub

Private Sub cmdPrint_Click()

End Sub

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

If Not ValidateData Then GoTo BEFORE_EXIT
'If Not GetDefineAge Then GoTo BEFORE_EXIT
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

Private Sub cmdSerach_Click()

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
   If Len(Trim$(txtDocNo.Text)) > 0 Then
      pCondition = pCondition & separateChar & " " & lblDocNo.Caption & " " & txtDocNo.Text
      separateChar = ","
   End If
   If Len(Trim$(txtDescAdderss.Text)) > 0 Then
      pCondition = pCondition & separateChar & " " & lblOrg.Caption & ":" & MskAddress.Text & " " & txtDescAdderss.Text
      separateChar = ","
   End If
   ctlPrintFile.ReportCondition = pCondition
   ctlPrintFile.UseDefault = False
   ctlPrintFile.FontSize = 10
   ctlPrintFile.HeaderFormat = "^3|^4|^4|^6|^3|^7|^7|^7|^4|^5|^5|^6|^6|^5|^5|^5|^4|^6;"
   ctlPrintFile.DataFormat = "^3|^4|^4|^6|<3|<7|<7|<7|>4|>5|>5|<6|^6|>5|>5|<5|^4|<6;"
   ctlPrintFile.MarginLeft = 700
   ctlPrintFile.MarginRight = 700
   ctlPrintFile.GridData = grdEX
   ctlPrintFile.DGrd = mCGridEx
   ctlPrintFile.GridArr = mCArray
   ctlPrintFile.ReportName = TITLE_NAME
   ctlPrintFile.SCREEN_NO = SCREEN_ID
   ctlPrintFile.PrintColumn = CONST_COL_COUNT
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

Private Sub MskAddress_Change()
On Error GoTo ErrHandle


txtDescAdderss.Text = ""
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
      If Not GetOrg_ID(MskAddress, "หน่วยงาน") Then GoTo BEFORE_EXIT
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
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pData(10) As String
Dim mServiceName As String
Dim sOrg_Code As String, sOrgSubCode As String
GetOrg_ID = False

Call SplitOrg_Code(mskAd.Text, sOrg_Code, sOrgSubCode)
pSASD = gSaSc.SASDAlloc
If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "ORG_INT_TYPE", "I") Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE", sOrg_Code) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "ORG_SUBCODE", sOrgSubCode) Then GoTo BEFORE_EXIT


mServiceName = "E1_GetOrg"
If Not CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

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
txtDescAdderss.Text = pData(1)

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

Private Sub OptType_Click(Index As Integer)
On Error GoTo ErrHandle

Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OptType_Click")
   Err.Raise gErrhandler.LastErrNo, "OptType_Click", gErrhandler.LastErrMsg
End Sub

Private Sub txtDocNo_Change()
On Error GoTo ErrHandle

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
'On Error GoTo ErrHandle
'   If Not mLock.LockUI Then
'      Exit Sub
'   End If
'Dim sCode As String
'Dim ErrCode As Long
'
'If KeyCode = vbKeyReturn Then
'      If Trim$(txtDocNo.Text) <> "" Then
'         sCode = Trim$(txtDocNo.Text)
'         If Not Check_JN5(ErrCode, "E", sCode) Then GoTo BEFORE_EXIT
'      End If
'End If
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

'Private Function Check_JN5(ByRef ErrCode As Long, ByVal sServiceOption As String, sCode As String) As Boolean
'On Error GoTo ErrHandle
'Dim pSASD As Long
'Dim rcode As Long
'Dim Rowcount As Long
'Dim sData As String
'Dim mServiceName As String
'Dim sMsg As String
'sMsg = "อ้างถึงเลขที่บันทึก จน.5"
'
'Check_JN5 = False
'
'pSASD = gSaSc.SASDAlloc
'If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
'If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", sServiceOption) Then GoTo BEFORE_EXIT
'
'If sServiceOption = "S" Then
'   If Not SASDAddVar(gSaSc, pSASD, "JN5_ID", sCode) Then GoTo BEFORE_EXIT
'Else
'   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_TYPE", gCurrBudgetType) Then GoTo BEFORE_EXIT
'   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", sCode) Then GoTo BEFORE_EXIT
'   'If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
'End If
''If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'
'mServiceName = "E8_GetJN5"
''rcode = gSASc.CallService(mServiceName, pSASD, CALL_SERVICE_TIMEOUT)
'If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
'If rcode <= 0 Then
'   Call GetResMsg(ERR_CODE_LOAD_FAIL, sMsg, mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'   Call EndProgram
'   GoTo BEFORE_EXIT
'End If
'
'sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
'If val(sData) = RET_DATA_NOT_FOUND Then
'   Call GetResMsg(0, GetMsg(No_Data_Found, sMsg), , vbInformation, MSG_TITLE_INFORMATION)
'   GoTo BEFORE_EXIT
'ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
'   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
'   Call GetResMsg(ERR_CODE_LOAD_FAIL, sMsg, sData, vbCritical, MSG_TITLE_CRITICAL)
'   GoTo BEFORE_EXIT
'End If
'
'Check_JN5 = True
'
'BEFORE_EXIT:
'   Call CallSASDFree(gSaSc, pSASD, rcode)
'   Exit Function
'ErrHandle:
'   Call CallSASDFree(gSaSc, pSASD, rcode)
'   Call gErrhandler.LogError(MODULE_NAME, "Check_JN5")
'   Err.Raise gErrhandler.LastErrNo, "Check_JN5", gErrhandler.LastErrMsg
'End Function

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
ValidateData = False

If Not Validate_Year(txtYear, True) Then
   mLock.UnlockUI
   If txtYear.enabled Then txtYear.SetFocus
   GoTo BEFORE_EXIT
End If

'If Trim$(txtDocNo.Text) <> "" Then
'   sCode = Trim$(txtDocNo.Text)
'   If Not Check_JN5(ErrCode, "E", sCode) Then
'      mLock.UnlockUI
'      If txtDocNo.enabled Then txtDocNo.SetFocus
'      GoTo BEFORE_EXIT
'   End If
'End If
 
If MskAddress.Text <> gConstOrgAddressFormat Then
   Call SplitOrg_Code(MskAddress.Text, sOrgCode, sOrgSubCode)
   MskAddress.Text = sOrgCode & "-" & sOrgSubCode
   If Not Validate_MskOrgAddress(MskAddress, True, lblOrg.Caption) Then
      mLock.UnlockUI
      If MskAddress.enabled Then MskAddress.SetFocus
      GoTo BEFORE_EXIT
   Else
      If Not GetOrg_ID(MskAddress, lblOrg.Caption) Then
         mLock.UnlockUI
         If MskAddress.enabled Then MskAddress.SetFocus
         GoTo BEFORE_EXIT
      End If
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
Dim lngRowCount As Long, lngColCount As Long
Dim sData As String
Dim pData() As String, pDataReturn() As String
Dim i As Long
Dim out_RECORD As String
Dim mServiceName As String
Dim blnEOF As Boolean
Dim in_BUDGET_TYPE As String, in_BUDGET_YEAR As String
Dim in_JN5_ID As String, in_Org_ID As String, in_DOC_NO As String
Dim lng_MAKE_ID As Long, lng_make_code As Long, lng_MAKE_NAME As Long
Dim blnFlagOverLimitRows As Boolean

LoadData = False
mCArray.Clear


in_BUDGET_YEAR = Trim$(txtYear.Text)
If MskAddress.Text <> gConstOrgAddressFormat Then
   in_Org_ID = Trim$(MskAddress.tag)
End If
in_DOC_NO = Trim$(txtDocNo.Text)
pSASD = gSaSc.SASDAlloc
If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "BUDGET_TYPE", gCurrBudgetType) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", in_BUDGET_YEAR) Then GoTo BEFORE_EXIT
If in_DOC_NO <> "" Then
   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", in_DOC_NO) Then GoTo BEFORE_EXIT
End If
If in_Org_ID <> "" Then
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", in_Org_ID) Then GoTo BEFORE_EXIT
End If

mServiceName = "E8_SrhPartDisposal"
If Not CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
sData = gSaSc.SASDGetValue(rcode, RET_CODE)
If val(sData) = RET_DATA_NOT_FOUND Then
   mCGridEx.Rebind
   Call GetResMsg(0, GetMsg(No_Data_Found, ""), , vbInformation, MSG_TITLE_INFORMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_OVER_MAX_LIMIT_ROW Then
   blnFlagOverLimitRows = True
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, RET_MSG)
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

lngRowCount = SASDGetValue(gSaSc, rcode, ROW_COUNT)
lngColCount = SASDGetValue(gSaSc, rcode, COL_COUNT)
ReDim pDataReturn(lngColCount - 1) As String
ReDim pData(CONST_COL_COUNT - 1) As String

For i = 0 To lngRowCount - 1

   Call GetData_Record_Array(gSaSc, rcode, pDataReturn, i)
   pData(CONST_NO) = i + 1
   pData(CONST_ORG_CODE) = pDataReturn(0)
   pData(CONST_DOC_NO) = pDataReturn(1)
   pData(CONST_JN5_DOC_DATE) = ThaiDate(pDataReturn(2), True)
   pData(CONST_QUANTITY_1) = pDataReturn(4)
   pData(CONST_UNIT_PRICE) = Format_Number(pDataReturn(5), 2, True)
   pData(CONST_SUM_PRICE) = Format_Number(pDataReturn(6), 2, True)
   pData(CONST_JN5_REMARK) = pDataReturn(7)
   pData(CONST_JN6_DOC_DATE) = ThaiDate(pDataReturn(8), True)
   pData(CONST_PART_CODE) = pDataReturn(13)
   pData(CONST_PART_NAME) = pDataReturn(14)
   pData(CONST_make_code) = pDataReturn(16)
   pData(CONST_MAKE_NAME) = pDataReturn(17)
   pData(CONST_QUANTITY_2) = pData(CONST_QUANTITY_1)
   pData(CONST_CURRENT_PRICE) = Format_Number(pDataReturn(9), 2, True)
   pData(CONST_LAST_SALES_PRICE) = Format_Number(pDataReturn(10), 2, True)
   pData(CONST_FLAG_DISPOSAL) = pDataReturn(11)
   
   If Trim$(pData(CONST_JN6_DOC_DATE)) = "" Then
      pData(CONST_FLAG_DISPOSAL_NAME) = ""
      pData(CONST_FLAG_APPROVE_NAME) = ""
      pData(CONST_PART_DISPOSAL_ID) = ""
      pData(CONST_CURRENT_PRICE) = ""
      pData(CONST_LAST_SALES_PRICE) = ""
   Else
      If Trim$(pData(CONST_FLAG_DISPOSAL)) = FLAG_Y Then
         pData(CONST_FLAG_DISPOSAL_NAME) = gConstFLAG_OFFICER_DISPOSAL_Y
      ElseIf Trim$(pData(CONST_FLAG_DISPOSAL)) = FLAG_N Then
         pData(CONST_FLAG_DISPOSAL_NAME) = gConstFLAG_OFFICER_DISPOSAL_N
      Else
         pData(CONST_FLAG_DISPOSAL_NAME) = ""
      End If
   
      pData(CONST_FLAG_APPROVE) = pDataReturn(12)
      If Trim$(pData(CONST_FLAG_APPROVE)) = FLAG_Y Then
         pData(CONST_FLAG_APPROVE_NAME) = gConstFLAG_APPROVE_Y
      ElseIf Trim$(pData(CONST_FLAG_APPROVE)) = FLAG_N Then
         pData(CONST_FLAG_APPROVE_NAME) = gConstFLAG_APPROVE_N
      Else
         pData(CONST_FLAG_APPROVE_NAME) = ""
      End If
          
      If val(pDataReturn(18)) = 0 Then
         pData(CONST_PART_DISPOSAL_ID) = "ยังไม่จำหน่าย"
      Else
         pData(CONST_PART_DISPOSAL_ID) = "จำหน่ายแล้ว"
      End If

   End If
   
   mCArray.Add pData

Next

mCGridEx.Rebind

If blnFlagOverLimitRows Then
   'Call GetResMsg(0, GetMsg(Over_Limit_Data_Return, "[" & lngRowCount & " Record]" & vbNewLine), , vbInformation, MSG_TITLE_INFORMATION)
   Call ShowMsgOverLimitRows(gSaSc, lngRowCount)
End If
LoadData = True

BEFORE_EXIT:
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


Call Grid_Init_Default(grdEX, False, True, True)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำ" & vbCrLf & "ดับ" & vbCrLf & "ที่", 1, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เครื่องจักรกล", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่" & vbCrLf & "บันทึก" & vbCrLf & "จน.5", 3, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จัดทำ" & vbCrLf & "จน.5", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยี่ห้อ", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อยี่ห้อ", 4, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสพัสดุ", 3, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อพัสดุ", 4, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวน", 2, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคา" & vbCrLf & "ต่อหน่วย", 2, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคารวม", 2, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเหตุ", 3, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จัดทำ" & vbCrLf & "จน.6", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคา" & vbCrLf & "ที่เหลือ" & vbCrLf & "ในปัจจุบัน", 4, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาขาย" & vbCrLf & "ทอดตลาด" & vbCrLf & "ครั้งสุดท้าย", 4, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ควร" & vbCrLf & "จำหน่าย/" & vbCrLf & "ระงับ", 3, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "อนุมัติ/" & vbCrLf & "ไม่อนุมัติ", 3, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 2, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "FLAG_DISPOSAL", 0, jgexAlignCenter, jgexNoButton, , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "FLAG_APPROVE", 0, jgexAlignCenter, jgexNoButton, , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวน", 0, jgexAlignRight, , , False)


m_TotalWidth = 17
Call CrateGrid(grdEX, m_GXColumns, m_TotalWidth)

Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray
Call mCArray.init(CONST_COL_COUNT)
Call mCGridEx.InitObject(grdEX, mCArray, , False)
mCGridEx.AutoSortColumn = False
mCGridEx.NotColumnResize = True


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitialGrid")
   Err.Raise gErrhandler.LastErrNo, "InitialGrid", gErrhandler.LastErrMsg
End Sub
