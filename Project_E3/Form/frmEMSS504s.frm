VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS504s 
   BackColor       =   &H00FFFFFF&
   Caption         =   "ประมวลผลซ่อมใหญ่"
   ClientHeight    =   1680
   ClientLeft      =   3225
   ClientTop       =   2670
   ClientWidth     =   6945
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   1680
   ScaleWidth      =   6945
   Begin VB.Frame fra1 
      BackColor       =   &H00FFFFFF&
      Height          =   1545
      Left            =   60
      TabIndex        =   0
      Top             =   60
      Width           =   6825
      Begin VB.CommandButton cmdExit 
         Caption         =   "ยกเลิก"
         Height          =   390
         Left            =   5610
         TabIndex        =   8
         Top             =   720
         Width           =   1100
      End
      Begin VB.CommandButton cmdOk 
         Caption         =   "ตกลง"
         Height          =   390
         Left            =   5610
         TabIndex        =   7
         Top             =   270
         Width           =   1100
      End
      Begin VB.CommandButton cmdOrg_Code 
         Caption         =   "..."
         Height          =   330
         Left            =   2190
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   690
         Width           =   360
      End
      Begin EMS.SmartTextBox txtYear 
         Height          =   315
         Left            =   1470
         TabIndex        =   1
         Top             =   300
         Width           =   645
         _ExtentX        =   1138
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         InputStyle      =   1
         MaxValue        =   0
         MaxLength       =   4
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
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
         Height          =   285
         Left            =   1470
         TabIndex        =   4
         Top             =   720
         Width           =   660
         _ExtentX        =   1164
         _ExtentY        =   503
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtDescOrgCode 
         Height          =   315
         Left            =   2610
         TabIndex        =   6
         TabStop         =   0   'False
         Top             =   720
         Width           =   2865
         _ExtentX        =   5054
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         Enabled         =   0   'False
         InputStyle      =   1
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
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
      Begin VB.Label lblPlace 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ศูนย์เครื่องจักรกล"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   60
         TabIndex        =   3
         Top             =   720
         Width           =   1365
      End
      Begin VB.Label lblYear 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ประจำปีงบประมาณ"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   90
         TabIndex        =   2
         Top             =   330
         Width           =   1335
      End
   End
End
Attribute VB_Name = "frmEMSS504s"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private mLock As clsLockUI
Private Const MODULE_NAME As String = "frmEMSS504s"
Private Const TITLE_NAME = "  ประมวลผลซ่อมปรับปรุงสภาพ"
Private Const SCREEN_ID = "EMSS504s"
Private mblnCmdOK As Boolean
Private mblnAllOrg As Boolean
Private mOrg_ID As String
Private mOrg_Code As String
Private mOrg_Name As String
Private mYear As String
Private mOrg_Center As String

Private mCase As String

Public Property Let gCase(pData As String)
   mCase = pData
End Property

Public Property Let gAllOrg(pData As Boolean)
   mblnAllOrg = pData
End Property

Public Property Let gOrg_ID(pData As String)
   mOrg_ID = pData
End Property

Public Property Let gOrg_Code(pData As String)
    mOrg_Code = pData
End Property

Public Property Let gOrg_Name(pData As String)
    mOrg_Name = pData
End Property

Public Property Get gOrg_Center() As String
   gOrg_Center = mOrg_Center
End Property

Public Property Get gOrg_ID() As String
   gOrg_ID = mOrg_ID
End Property

Public Property Get gOrg_Code() As String
   gOrg_Code = mOrg_Code
End Property

Public Property Get gOrg_Name() As String
   gOrg_Name = mOrg_Name
End Property

Public Property Get gYear() As String
   gYear = mYear
End Property

Public Property Get gConfirm() As Boolean
   gConfirm = mblnCmdOK
End Property

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   
   mblnCmdOK = False
   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SplitOrg_Code(ByVal pData As String, ByRef sOrgCode As String, ByRef sOrgSubCode As String)
On Error GoTo ErrHandle
Dim i As Integer

sOrgCode = mID$(pData, 1, 3)
sOrgSubCode = mID$(pData, 5, 2)

sOrgCode = Replace(sOrgCode, "_", "0")
sOrgSubCode = Replace(sOrgSubCode, "_", "0")

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SplitOrg_Code")
   err.Raise gErrhandler.LastErrNo, "SplitOrg_Code", gErrhandler.LastErrMsg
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
pSASD = gSASc.SASDAlloc
If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_INT_TYPE", "I") Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_CODE", sOrg_Code) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_SUBCODE", sOrgSubCode) Then GoTo BEFORE_EXIT


mServiceName = "E1_GetOrg"
If Not CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

sData = gSASc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DATA_NOT_FOUND Then
   txtDescOrgCode.Text = ""
   Call GetResMsg(0, GetMsg(No_Data_Found, pCaption), , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

pData(0) = SASDGetValue(gSASc, rcode, "ORG_ID")
pData(1) = SASDGetValue(gSASc, rcode, "ORG_NAME")
pData(2) = SASDGetValue(gSASc, rcode, "ORG_CENTER")
pData(3) = SASDGetValue(gSASc, rcode, "ORG_TASK")
pData(4) = SASDGetValue(gSASc, rcode, "ORG_LEVEL")
pData(5) = SASDGetValue(gSASc, rcode, "PRV_ID")
'แก้ไขเกี่ยวกับ ADDRESS แต่ไม่ต้องการให้ index เลื่อน
'pData(6) = SASDGetValue(gSASc, rcode, "ADDR1")
'pData(7) = SASDGetValue(gSASc, rcode, "ADDR2")
pData(6) = ""
pData(7) = ""
pData(8) = SASDGetValue(gSASc, rcode, "ORG_PORTION")
pData(9) = SASDGetValue(gSASc, rcode, "STATUS")
pData(10) = SASDGetValue(gSASc, rcode, "ORG_ID_PARENT")

mskAd.Text = sOrg_Code & "-" & sOrgSubCode
mskAd.tag = Trim$(pData(0))
txtDescOrgCode.Text = pData(1)
txtDescOrgCode.tag = pData(2)

GetOrg_ID = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetOrg_ID")
   err.Raise gErrhandler.LastErrNo, "GetOrg_ID", gErrhandler.LastErrMsg
End Function


Private Sub cmdExit_Click()
On Error GoTo ErrHandle

mblnCmdOK = False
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

Private Sub cmdOk_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not Validate_Data Then GoTo BEFORE_EXIT
   mOrg_ID = Trim$(MskAddress.tag)
   mOrg_Code = Trim$(MskAddress.Text)
   mOrg_Name = Trim$(txtDescOrgCode.Text)
   mOrg_Center = Trim$(txtDescOrgCode.tag)
   mYear = Trim$(txtYear.Text)
   mblnCmdOK = True
   Unload Me

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOk_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function Validate_Data() As Boolean
On Error GoTo ErrHandle
Dim sOrgCode As String, sOrgSubCode As String
Validate_Data = False

If Not Validate_Year(txtYear, True) Then
   mLock.UnlockUI
   txtYear.SetFocus
   GoTo BEFORE_EXIT
End If
   
If MskAddress.Text <> gConstOrgAddressFormat Then
   Call SplitOrg_Code(MskAddress.Text, sOrgCode, sOrgSubCode)
   MskAddress.Text = sOrgCode & "-" & sOrgSubCode
End If

If Not Validate_MskOrgAddress(MskAddress, True, "หน่วยงาน") Then
   mLock.UnlockUI
   If MskAddress.Enabled Then MskAddress.SetFocus
   GoTo BEFORE_EXIT
Else
   If Not GetOrg_ID(MskAddress, "หน่วยงาน") Then
      mLock.UnlockUI
      If MskAddress.Enabled Then MskAddress.SetFocus
      GoTo BEFORE_EXIT
   End If
End If

Validate_Data = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Data")
   err.Raise gErrhandler.LastErrNo, "Validate_Data", gErrhandler.LastErrMsg
End Function


Private Sub cmdOrg_Code_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call ShowPopUpOrg_Addresss(MskAddress)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrg_Code_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ShowPopUpOrg_Addresss(mskAd As MaskEdBox)
On Error GoTo ErrHandle
Dim Frm As frmEMSS815
Dim sOrgCode As String
Set Frm = New frmEMSS815

If mCase = gConstCaseE5_EMSS504 Then
   Frm.gService_Type = gUser.Org_Level
   Frm.gService_Option = gOrgIntType.Internal
   Frm.gWITH_IN_ORG_LOGIN = FLAG_N
   Frm.gINCLUDE_SUB_ORG = FLAG_Y
   Frm.gAMPHUR_LEVEL = FLAG_N
   Frm.gCase = mCase
   Frm.gStatus = FLAG_Y
End If

Frm.gSCREEN_ID = "EMSS815"
Frm.gTITLE_NAME = "ค้นหาหน่วยงาน"
Frm.show vbModal
If Not Frm.SelectCancel Then
   sOrgCode = Frm.gOrg_Code
   sOrgCode = sOrgCode & "-" & Frm.gORG_SUBCODE
   mskAd.Text = sOrgCode
   mskAd.tag = Frm.gOrg_ID
   txtDescOrgCode.Text = Frm.gOrg_Name
   mLock.UnlockUI
   If mskAd.Enabled Then mskAd.SetFocus
End If

Unload Frm

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpOrg_Addresss")
   err.Raise gErrhandler.LastErrNo, "ShowPopUpOrg_Addresss", gErrhandler.LastErrMsg
End Sub

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not Validate_Data Then GoTo BEFORE_EXIT
   mOrg_ID = Trim$(MskAddress.tag)
   mOrg_Code = Trim$(MskAddress.Text)
   mOrg_Name = Trim$(txtDescOrgCode.Text)
   mOrg_Center = Trim$(txtDescOrgCode.tag)
   mYear = Trim$(txtYear.Text)
   mblnCmdOK = True
   Unload Me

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

Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Me.Caption = TITLE_NAME & space(1) & "[" & SCREEN_ID & "]"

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

Private Sub Form_Load()
On Error GoTo ErrHandle
  Set mLock = New clsLockUI
  Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call InitForm_Style(Me, True, True, True)
Call CenterForm(Me)
Call SET_UI
mblnCmdOK = False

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

Private Sub SET_UI()
On Error GoTo ErrHandle

If mblnAllOrg Then
   MskAddress.Enabled = True
   cmdOrg_Code.Enabled = True
   MskAddress.Text = mOrg_Code
   txtDescOrgCode.Text = mOrg_Name
Else
   MskAddress.Text = mOrg_Code
   txtDescOrgCode.Text = mOrg_Name
   MskAddress.Enabled = False
   cmdOrg_Code.Enabled = False
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SET_UI")
   err.Raise gErrhandler.LastErrNo, "SET_UI", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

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
   If Not mLock.LockUI Then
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

