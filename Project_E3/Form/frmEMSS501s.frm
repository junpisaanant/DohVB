VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS501s 
   BackColor       =   &H00FFFFFF&
   Caption         =   "ค้นหาแผนซ่อมใหญ่"
   ClientHeight    =   5280
   ClientLeft      =   4005
   ClientTop       =   510
   ClientWidth     =   7860
   LinkTopic       =   "Form1"
   ScaleHeight     =   5280
   ScaleWidth      =   7860
   Begin VB.CommandButton cmdOk 
      Caption         =   "ตกลง"
      Height          =   390
      Left            =   120
      TabIndex        =   8
      Top             =   4830
      Width           =   1100
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ปิด"
      Height          =   390
      Left            =   6630
      TabIndex        =   9
      Top             =   4830
      Width           =   1100
   End
   Begin VB.Frame fra1 
      BackColor       =   &H00FFFFFF&
      Height          =   1545
      Left            =   90
      TabIndex        =   10
      Top             =   60
      Width           =   7635
      Begin VB.CommandButton cmdORG_To 
         Caption         =   "..."
         Height          =   330
         Left            =   2490
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   990
         Width           =   360
      End
      Begin VB.CommandButton CmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   360
         Left            =   6360
         TabIndex        =   6
         Top             =   600
         Width           =   1100
      End
      Begin VB.CommandButton CmdSerach 
         Caption         =   "ค้นหา"
         Height          =   360
         Left            =   6390
         TabIndex        =   5
         Top             =   180
         Width           =   1100
      End
      Begin VB.CommandButton cmdOrg_Code 
         Caption         =   "..."
         Height          =   330
         Left            =   2490
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   615
         Width           =   360
      End
      Begin EMS.SmartTextBox txtYear 
         Height          =   315
         Left            =   1770
         TabIndex        =   0
         Top             =   240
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
      Begin EMS.SmartTextBox txtDescOrgCode 
         Height          =   315
         Left            =   2910
         TabIndex        =   13
         TabStop         =   0   'False
         Top             =   645
         Width           =   3075
         _ExtentX        =   5424
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         Enabled         =   0   'False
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
      Begin MSMask.MaskEdBox MskAddress 
         Height          =   285
         Left            =   1770
         TabIndex        =   1
         Top             =   645
         Width           =   660
         _ExtentX        =   1164
         _ExtentY        =   503
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtORG_To 
         Height          =   315
         Left            =   2910
         TabIndex        =   14
         TabStop         =   0   'False
         Top             =   1020
         Width           =   3075
         _ExtentX        =   5424
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         Enabled         =   0   'False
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
      Begin MSMask.MaskEdBox mskORG_To 
         Height          =   285
         Left            =   1770
         TabIndex        =   3
         Top             =   1020
         Width           =   660
         _ExtentX        =   1164
         _ExtentY        =   503
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtPeriod 
         Height          =   315
         Left            =   3345
         TabIndex        =   16
         Top             =   240
         Width           =   690
         _ExtentX        =   1217
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
         MaxValue        =   0
         MaxLength       =   2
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
      Begin VB.Label lblPeriod 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ครั้งที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   2925
         TabIndex        =   17
         Top             =   270
         Width           =   375
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1530
         TabIndex        =   15
         Top             =   1050
         Width           =   180
      End
      Begin VB.Label lblYear 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ประจำปีงบประมาณ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   435
         TabIndex        =   11
         Top             =   270
         Width           =   1305
      End
      Begin VB.Label lblPlace 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ศูนย์เครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   465
         TabIndex        =   12
         Top             =   675
         Width           =   1260
      End
   End
   Begin GridEX20.GridEX grdEX 
      Height          =   3105
      Left            =   90
      TabIndex        =   7
      Top             =   1650
      Width           =   7635
      _ExtentX        =   13467
      _ExtentY        =   5477
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      HideSelection   =   2
      HeaderStyle     =   3
      MethodHoldFields=   -1  'True
      AllowColumnDrag =   0   'False
      AllowEdit       =   0   'False
      BorderStyle     =   2
      GroupByBoxVisible=   0   'False
      RowHeaders      =   -1  'True
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   1
      Column(1)       =   "frmEMSS501s.frx":0000
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS501s.frx":00C8
      FormatStyle(2)  =   "frmEMSS501s.frx":0224
      FormatStyle(3)  =   "frmEMSS501s.frx":02D4
      FormatStyle(4)  =   "frmEMSS501s.frx":0388
      FormatStyle(5)  =   "frmEMSS501s.frx":0460
      FormatStyle(6)  =   "frmEMSS501s.frx":0518
      ImageCount      =   0
      PrinterProperties=   "frmEMSS501s.frx":05F8
   End
End
Attribute VB_Name = "frmEMSS501s"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private mLock As clsLockUI
Private Const MODULE_NAME As String = "frmEMSS501s"
Private Const TITLE_NAME = "ค้นหาแผนซ่อมปรับปรุงสภาพ"
Private Const SCREEN_ID = "EMSS501s"
Private mblnCmdOK As Boolean
Private mblnAllOrg As Boolean
Private mOrg_ID As String
Private mOrg_Code As String
Private mOrg_Name As String
Private mYear As String
Private mOrg_Center As String
Private mCase As String
Private mPeriod As String
Private mFrom502 As Boolean
Private mFrom501 As Boolean
Private mCArray As CGrdArray
Private mCGridEx As CGridEX

Private Const CONST_COL_COUNT = 10
Private Const CONST_BUDGET_YEAR = 0
Private Const CONST_PERIOD = 1
Private Const CONST_ORG_CODE_SUB_CODE = 2
Private Const CONST_ORG_NAME = 3
Private Const CONST_CREATE_USER = 4
Private Const CONST_CREATE_DATETIME = 5
Private Const CONST_UPDATE_USER = 6
Private Const CONST_UPDATE_DATETIME = 7
Private Const CONST_ORG_ID = 8
Private Const CONST_ORG_CENTER = 9

Public Property Let gCase(pData As String)
   mCase = pData
End Property

Public Property Let gAllOrg(pData As Boolean)
   mblnAllOrg = pData
End Property

Public Property Let gFrom501(pData As Boolean)
   mFrom501 = pData
End Property

Public Property Let gFrom502(pData As Boolean)
   mFrom502 = pData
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

Public Property Get gPeriod() As String
   gPeriod = mPeriod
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

Private Function GetOrg_ID(mskAd As MaskEdBox, ByVal pCaption As String, pFlag As String) As Boolean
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


'txtDescOrgCode.Text = pData(1)
'txtDescOrgCode.tag = pData(2)


If pFlag = "FROM" Then
   txtDescOrgCode.Text = pData(1)
   txtDescOrgCode.tag = pData(2)
Else
   txtORG_To.Text = pData(1)
   txtORG_To.tag = pData(2)
End If

GetOrg_ID = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetOrg_ID")
   err.Raise gErrhandler.LastErrNo, "GetOrg_ID", gErrhandler.LastErrMsg
End Function


Private Sub cmdClear_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call ClearField
Call Clear_Grid
mLock.UnlockUI
If txtYear.Enabled Then txtYear.SetFocus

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

   
   mOrg_ID = Trim$(mCArray.data(grdEX.RowIndex(grdEX.row), CONST_ORG_ID))
   mOrg_Code = Trim$(mCArray.data(grdEX.RowIndex(grdEX.row), CONST_ORG_CODE_SUB_CODE))
   mOrg_Name = Trim$(mCArray.data(grdEX.RowIndex(grdEX.row), CONST_ORG_NAME))
   mOrg_Center = Trim$(mCArray.data(grdEX.RowIndex(grdEX.row), CONST_ORG_CENTER))
   mPeriod = Trim$(mCArray.data(grdEX.RowIndex(grdEX.row), CONST_PERIOD))
   mYear = Trim$(mCArray.data(grdEX.RowIndex(grdEX.row), CONST_BUDGET_YEAR))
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

Private Sub cmdOrg_Code_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call ShowPopUpOrg_Addresss(MskAddress, "FROM")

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

Private Sub cmdORG_To_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call ShowPopUpOrg_Addresss(mskORG_To, "TO")

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdORG_To_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ShowPopUpOrg_Addresss(mskAd As MaskEdBox, pFlag As String)
On Error GoTo ErrHandle
Dim Frm As frmEMSS815
Dim sOrgCode As String
Set Frm = New frmEMSS815

If mCase = gConstCaseE5_EMSS501 Then
   Frm.gService_Type = gUser.Org_Level
   Frm.gService_Option = gOrgIntType.Internal
   Frm.gWITH_IN_ORG_LOGIN = FLAG_N
   Frm.gINCLUDE_SUB_ORG = FLAG_Y
   Frm.gAMPHUR_LEVEL = FLAG_N
   Frm.gCase = mCase
   Frm.gStatus = FLAG_Y
ElseIf mCase = gConstCaseE5_EMSS503 Then
   Frm.gService_Type = gUser.Org_Level
   Frm.gCase = mCase
   Frm.gAMPHUR_LEVEL = FLAG_Y
ElseIf mCase = gConstCaseE5_EMSS504 Then
'   Frm.gService_Type = gUser.Org_Level
'   Frm.gCase = mCase
'   Frm.gAMPHUR_LEVEL = FLAG_Y
End If


Frm.gSCREEN_ID = "EMSS815"
Frm.gTITLE_NAME = "ค้นหาหน่วยงาน"
Frm.show vbModal
If Not Frm.SelectCancel Then
   sOrgCode = Frm.gOrg_Code
   sOrgCode = sOrgCode & "-" & Frm.gORG_SUBCODE
   mskAd.Text = sOrgCode
   mskAd.tag = Frm.gOrg_ID
   

   If pFlag = "FROM" Then
      txtDescOrgCode.Text = Frm.gOrg_Name
   Else
      txtORG_To.Text = Frm.gOrg_Name
   End If
   
   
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

Private Function Validate_Data() As Boolean
On Error GoTo ErrHandle
Dim sOrgCode As String, sOrgSubCode As String
Validate_Data = False

If Not Validate_Year(txtYear, True) Then
   mLock.UnlockUI
   txtYear.SetFocus
   GoTo BEFORE_EXIT
End If
If txtPeriod.Text <> "" Then
   If val(txtPeriod.Text) <= 0 Then
      Call GetResMsg(0, "ครั้งที่ต้องมีค่ามากกว่า 0", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtPeriod.SetFocus
      GoTo BEFORE_EXIT
   End If
End If
Dim ORG_ID_FROM As String
Dim ORG_ID_TO As String
ORG_ID_FROM = Trim$(MskAddress.Text)
ORG_ID_TO = Trim$(mskORG_To.Text)
   
If MskAddress.Text <> gConstOrgAddressFormat Then
   Call SplitOrg_Code(MskAddress.Text, sOrgCode, sOrgSubCode)
   MskAddress.Text = sOrgCode & "-" & sOrgSubCode
   If Not Validate_MskOrgAddress(MskAddress, True, "ศูนย์เครื่องจักรกล") Then
      mLock.UnlockUI
      If MskAddress.Enabled Then MskAddress.SetFocus
      GoTo BEFORE_EXIT
   Else
      If Not GetOrg_ID(MskAddress, "ศูนย์เครื่องจักรกล", "FROM") Then
         mLock.UnlockUI
         If MskAddress.Enabled Then MskAddress.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
End If

If mskORG_To.Text <> gConstOrgAddressFormat Then
   Call SplitOrg_Code(mskORG_To.Text, sOrgCode, sOrgSubCode)
   mskORG_To.Text = sOrgCode & "-" & sOrgSubCode
   If Not Validate_MskOrgAddress(mskORG_To, True, "ศูนย์เครื่องจักรกล") Then
      mLock.UnlockUI
      If mskORG_To.Enabled Then mskORG_To.SetFocus
      GoTo BEFORE_EXIT
   Else
      If Not GetOrg_ID(mskORG_To, "ศูนย์เครื่องจักรกล", "TO") Then
         mLock.UnlockUI
         If mskORG_To.Enabled Then mskORG_To.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
End If

If ORG_ID_TO <> gConstOrgFormat And ORG_ID_FROM = gConstOrgFormat Then
   Call GetResMsg(0, GetMsg(Invalid_Data, lblPlace.Caption, vbNewLine & "กรุณาใส่รหัสเริ่มต้นก่อนรหัสสิ้นสุด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   MskAddress.SetFocus
   GoTo BEFORE_EXIT
ElseIf ORG_ID_TO <> gConstOrgFormat And ORG_ID_FROM <> gConstOrgFormat Then
   If val(Replace$(ORG_ID_FROM, "-", "")) > val(Replace$(ORG_ID_TO, "-", "")) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblPlace.Caption, vbNewLine & "กรุณาใส่รหัสเริ่มต้นน้อยกว่าหรือเท่ากับรหัสสิ้นสุด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      mskORG_To.SetFocus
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

Private Sub CmdSerach_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim ErrCode As Long
If Not Validate_Data Then GoTo BEFORE_EXIT
If Not LoadData(ErrCode) Then GoTo BEFORE_EXIT
If grdEX.ItemCount > 0 Then
   mLock.UnlockUI
   If grdEX.Enabled Then grdEX.SetFocus
   grdEX.row = 1
   cmdOk.Enabled = True
Else
   cmdOk.Enabled = False
   mLock.UnlockUI
   If txtYear.Enabled Then txtYear.SetFocus
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "CmdSerach_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function LoadData(ByRef ErrCode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim pData() As String
Dim i As Long
Dim mServiceName As String, sMaxRow As String
Dim out_BUDGET_YEAR As String, out_ORG_ID As String
Dim out_ORG_CODE_SCODE As String, out_ORG_CENTER As String
Dim out_ORG_NAME As String, out_CREATE_USER As String
Dim out_CREATE_DATETIME As String, out_UPDATE_USER As String
Dim out_UPDATE_DATETIME As String
Dim out_PERIOD As String

Dim lng_BUDGET_YEAR As Long, lng_ORG_ID As Long
Dim lng_ORG_CODE_SCODE As Long, lng_ORG_CENTER As Long
Dim lng_ORG_NAME As Long, lng_CREATE_USER As Long
Dim lng_CREATE_DATETIME As Long, lng_UPDATE_USER As Long
Dim lng_UPDATE_DATETIME As Long
Dim lng_PERIOD As Long
Dim blnFlagOverLimitRows As Boolean
Dim blnEOF As Boolean
LoadData = False
mCArray.Clear
mCGridEx.DataClear

'sORG_ID = MskAddress.tag
sYear = Trim$(txtYear.Text)

Dim ORG_From As String
Dim ORG_To As String

If Trim$(MskAddress.Text) <> gConstOrgFormat Then
   ORG_From = Format_Org(Trim$(MskAddress.Text), False)
End If
If Trim$(mskORG_To.Text) <> gConstOrgFormat Then
   ORG_To = Format_Org(Trim$(mskORG_To.Text), False)
End If

pSASD = gSASc.SASDAlloc
If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "FROM_ORG_CODE", ORG_From) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "TO_ORG_CODE", ORG_To) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", sYear) Then GoTo BEFORE_EXIT

If mFrom502 Then
   If Not SASDAddVar(gSASc, pSASD, "PERIOD", txtPeriod.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", "2") Then GoTo BEFORE_EXIT
ElseIf mFrom501 Then
   If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", "1") Then GoTo BEFORE_EXIT
End If

mServiceName = "E5_SrhPlan"
If Not CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

If Not SASDShow_Return_Get(gSASc, rcode) Then
   GoTo BEFORE_EXIT
End If

out_BUDGET_YEAR = SASDGetValue(gSASc, rcode, "BUDGET_YEAR")
out_ORG_ID = SASDGetValue(gSASc, rcode, "ORG_ID")
out_ORG_CODE_SCODE = SASDGetValue(gSASc, rcode, "ORG_CODE_SCODE")
out_ORG_CENTER = SASDGetValue(gSASc, rcode, "ORG_CENTER")
out_ORG_NAME = SASDGetValue(gSASc, rcode, "ORG_NAME")
out_CREATE_USER = SASDGetValue(gSASc, rcode, "CREATE_USER")
out_CREATE_DATETIME = SASDGetValue(gSASc, rcode, "CREATE_DATETIME")
out_UPDATE_USER = SASDGetValue(gSASc, rcode, "UPDATE_USER")
out_UPDATE_DATETIME = SASDGetValue(gSASc, rcode, "UPDATE_DATETIME")
out_PERIOD = SASDGetValue(gSASc, rcode, "PERIOD")

sData = gSASc.SASDGetValue(rcode, ROW_COUNT)
Rowcount = val(sData)
ReDim pData(CONST_COL_COUNT - 1) As String

lng_BUDGET_YEAR = 1: lng_ORG_ID = 1
lng_ORG_CODE_SCODE = 1: lng_ORG_CENTER = 1
lng_ORG_NAME = 1: lng_CREATE_USER = 1
lng_CREATE_DATETIME = 1: lng_UPDATE_USER = 1
lng_UPDATE_DATETIME = 1
lng_PERIOD = 1
For i = 0 To Rowcount - 1

   pData(CONST_BUDGET_YEAR) = GetParam(out_BUDGET_YEAR, lng_BUDGET_YEAR, blnEOF)
   pData(CONST_ORG_CODE_SUB_CODE) = GetParam(out_ORG_CODE_SCODE, lng_ORG_CODE_SCODE, blnEOF)
   pData(CONST_ORG_CODE_SUB_CODE) = Format_OrgAddress(pData(CONST_ORG_CODE_SUB_CODE), True)
   pData(CONST_CREATE_USER) = GetParam(out_CREATE_USER, lng_CREATE_USER, blnEOF)
   pData(CONST_CREATE_DATETIME) = GetParam(out_CREATE_DATETIME, lng_CREATE_DATETIME, blnEOF)
   pData(CONST_UPDATE_USER) = GetParam(out_UPDATE_USER, lng_UPDATE_USER, blnEOF)
   pData(CONST_UPDATE_DATETIME) = GetParam(out_UPDATE_DATETIME, lng_UPDATE_DATETIME, blnEOF)
   pData(CONST_ORG_NAME) = GetParam(out_ORG_NAME, lng_ORG_NAME, blnEOF)
   pData(CONST_ORG_ID) = GetParam(out_ORG_ID, lng_ORG_ID, blnEOF)
   pData(CONST_ORG_CENTER) = GetParam(out_ORG_CENTER, lng_ORG_CENTER, blnEOF)
   pData(CONST_PERIOD) = GetParam(out_PERIOD, lng_PERIOD, blnEOF)
   pData(CONST_CREATE_DATETIME) = ThaiDate(pData(CONST_CREATE_DATETIME))
   pData(CONST_UPDATE_DATETIME) = ThaiDate(pData(CONST_UPDATE_DATETIME))
   mCArray.Add pData
  
Next

mCGridEx.Rebind

LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Me.Caption = TITLE_NAME & space(1) & "[" & SCREEN_ID & "]"
   If mFrom502 Then
      txtPeriod.Visible = True
      lblPeriod.Visible = True
   Else
      txtPeriod.Visible = False
      lblPeriod.Visible = False
   End If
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
Call InitGrid
Call SET_UI
cmdOk.Enabled = False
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

Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control
            
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         If Not mblnAllOrg Then
            If obj.name <> txtDescOrgCode.name Then
               obj.Text = ""
            End If
            
            If obj.name <> txtORG_To.name Then
               obj.Text = ""
            End If
         Else
            obj.Text = ""
         End If
      End If
   Next
   
   If mblnAllOrg Then
      MskAddress.Text = gConstOrgAddressFormat
      MskAddress.tag = ""
      txtDescOrgCode.Text = ""
      
      mskORG_To.Text = gConstOrgAddressFormat
      mskORG_To.tag = ""
      txtORG_To.Text = ""
   End If

Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub Clear_Grid()
On Error GoTo ErrHandle

mCArray.Clear
mCGridEx.Rebind
cmdOk.Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Clear_Grid")
   err.Raise gErrhandler.LastErrNo, "Clear_Grid", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrid()
On Error GoTo ErrHandle

Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Call Grid_Init_Default(grdEX, False, True, True)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบประมาณ", 2, jgexAlignCenter)
If mFrom502 Then
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ครั้งที่", 1, jgexAlignCenter)
Else
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ครั้งที่", 0, jgexAlignCenter, , , False)
End If
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสศูนย์เครื่องจักรกล", 3, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อศูนย์เครื่องจักรกล", 4, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้สร้าง", 3, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่สร้าง", 3, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้แก้ไข", 3, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่แก้ไข", 3, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ORG_ID", 0, jgexAlignLeft, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ORG_CENTER", 0, jgexAlignLeft, , , False)

m_TotalWidth = 12
   
Call CrateGrid(grdEX, m_GXColumns, m_TotalWidth)

Set mCGridEx = New CGridEX
Set mCArray = New CGrdArray
Call mCArray.init(CONST_COL_COUNT)
Call mCGridEx.InitObject(grdEX, mCArray, , False)

mCGridEx.AutoSortColumn = False
mCGridEx.NotColumnResize = True
  
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub SET_UI()
On Error GoTo ErrHandle

If mblnAllOrg Then
   MskAddress.Enabled = True
   cmdOrg_Code.Enabled = True
   mskORG_To.Enabled = True
   cmdORG_To.Enabled = True
   MskAddress.Text = mOrg_Code
   txtDescOrgCode.Text = mOrg_Name
   MskAddress.tag = mOrg_ID
Else
   MskAddress.tag = mOrg_ID
   MskAddress.Text = mOrg_Code
   txtDescOrgCode.Text = mOrg_Name
   mskORG_To.tag = mOrg_ID
   mskORG_To.Text = mOrg_Code
   txtORG_To.Text = mOrg_Name
   MskAddress.Enabled = False
   cmdOrg_Code.Enabled = False
   mskORG_To.Enabled = False
   cmdORG_To.Enabled = False
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SET_UI")
   err.Raise gErrhandler.LastErrNo, "SET_UI", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

If Not mCArray Is Nothing Then Set mCArray = Nothing
If Not mCGridEx Is Nothing Then Set mCGridEx = Nothing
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

Private Sub grdEX_DblClick()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If grdEX.row <= 0 Then
      GoTo BEFORE_EXIT
   End If
   
mLock.UnlockUI
cmdOk_Click

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdEX_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdEX_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

If KeyCode = vbKeyReturn Then
   KeyCode = 0
   mLock.UnlockUI
   Call cmdOk_Click
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdEX_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskAddress_Change()
On Error GoTo ErrHandle

If mCArray.ItemCount > 0 Then
   Call Clear_Grid
End If
If mblnAllOrg Then
   txtDescOrgCode.Text = ""
   MskAddress.tag = ""
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskAddress_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskORG_To_Change()
On Error GoTo ErrHandle

If mCArray.ItemCount > 0 Then
   Call Clear_Grid
End If
If mblnAllOrg Then
   txtORG_To.Text = ""
   mskORG_To.tag = ""
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskORG_To_Change")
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

Private Sub mskORG_To_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightMaskEdBox(mskORG_To)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskORG_To_GotFocus")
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
      If Not GetOrg_ID(MskAddress, "ศูนย์เครื่องจักรกล", "FROM") Then GoTo BEFORE_EXIT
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

Private Sub mskORG_To_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

If KeyCode = vbKeyReturn Then
   If mskORG_To.Text <> gConstOrgAddressFormat Then
      If Not GetOrg_ID(mskORG_To, "ศูนย์เครื่องจักรกล", "TO") Then GoTo BEFORE_EXIT
   End If
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskORG_To_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_Change()
On Error GoTo ErrHandle

If mCArray.ItemCount > 0 Then
   Call Clear_Grid
End If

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
