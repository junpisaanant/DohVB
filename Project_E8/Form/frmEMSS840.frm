VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS840 
   Appearance      =   0  'Flat
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7020
   ClientLeft      =   -720
   ClientTop       =   1770
   ClientWidth     =   15240
   LinkTopic       =   "Form1"
   ScaleHeight     =   7020
   ScaleWidth      =   15240
   ShowInTaskbar   =   0   'False
   Begin VB.Frame fraButtom 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "Frame4"
      Height          =   510
      Left            =   90
      TabIndex        =   13
      Top             =   6615
      Width           =   11445
      Begin VB.CommandButton cmdExit 
         Caption         =   "ออก"
         Height          =   375
         Left            =   10080
         TabIndex        =   10
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ยกเลิก"
         Height          =   375
         Left            =   10080
         TabIndex        =   14
         Top             =   45
         Width           =   1335
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6630
      Left            =   90
      TabIndex        =   9
      Top             =   0
      Width           =   11550
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   645
         Left            =   135
         TabIndex        =   18
         Top             =   150
         Width           =   11310
         Begin VB.CommandButton cmdSelect 
            Caption         =   "แสดงข้อมูล"
            Height          =   375
            Left            =   7515
            TabIndex        =   2
            Top             =   195
            Width           =   1335
         End
         Begin EMS.SmartTextBox txtYear 
            Height          =   315
            Left            =   4425
            TabIndex        =   0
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
         Begin EMS.SmartTextBox txtSeqeunce 
            Height          =   315
            Left            =   6045
            TabIndex        =   1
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
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ครั้งที่ "
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   5340
            TabIndex        =   21
            Top             =   285
            Width           =   660
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ประจำปีงบประมาณที่ได้รับอนุมัติ "
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   1935
            TabIndex        =   19
            Top             =   285
            Width           =   2445
         End
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "รายการ"
         Height          =   5730
         Left            =   135
         TabIndex        =   12
         Top             =   855
         Width           =   11310
         Begin VB.CheckBox ChkSelect 
            Height          =   225
            Left            =   120
            TabIndex        =   29
            TabStop         =   0   'False
            Top             =   60
            Width           =   225
         End
         Begin GridEX20.GridEX grdEX 
            Height          =   4215
            Left            =   120
            TabIndex        =   3
            Top             =   330
            Width           =   11040
            _ExtentX        =   19473
            _ExtentY        =   7435
            Version         =   "2.0"
            BoundColumnIndex=   ""
            ReplaceColumnIndex=   ""
            EmptyRows       =   -1  'True
            HeaderStyle     =   3
            MethodHoldFields=   -1  'True
            AllowColumnDrag =   0   'False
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
            FormatStyle(1)  =   "frmEMSS840.frx":0000
            FormatStyle(2)  =   "frmEMSS840.frx":015C
            FormatStyle(3)  =   "frmEMSS840.frx":020C
            FormatStyle(4)  =   "frmEMSS840.frx":02C0
            FormatStyle(5)  =   "frmEMSS840.frx":0398
            FormatStyle(6)  =   "frmEMSS840.frx":0450
            ImageCount      =   0
            PrinterProperties=   "frmEMSS840.frx":0530
         End
         Begin VB.Frame fraData 
            Appearance      =   0  'Flat
            BackColor       =   &H00F6CB8E&
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   222
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   1065
            Left            =   120
            TabIndex        =   22
            Top             =   4500
            Width           =   11040
            Begin VB.CommandButton cmdFindOrg 
               Caption         =   "..."
               Height          =   315
               Left            =   8190
               TabIndex        =   25
               TabStop         =   0   'False
               Top             =   220
               Width           =   375
            End
            Begin VB.CommandButton cmdSave 
               Caption         =   "บันทึก"
               Height          =   360
               Left            =   9840
               TabIndex        =   8
               Top             =   625
               Width           =   1140
            End
            Begin EMS.SmartTextBox txtReMark 
               Height          =   315
               Left            =   2730
               TabIndex        =   7
               Top             =   630
               Width           =   6585
               _ExtentX        =   11615
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               MaxValue        =   0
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
            Begin VB.ComboBox cboDis 
               Height          =   315
               Left            =   2730
               TabIndex        =   6
               Top             =   210
               Width           =   2505
            End
            Begin VB.OptionButton optDisposal 
               BackColor       =   &H00F6CB8E&
               Caption         =   "ยังไม่จำหน่าย"
               Height          =   285
               Index           =   1
               Left            =   330
               TabIndex        =   5
               Top             =   645
               Width           =   1590
            End
            Begin VB.OptionButton optDisposal 
               BackColor       =   &H00F6CB8E&
               Caption         =   "จำหน่าย"
               Height          =   285
               Index           =   0
               Left            =   330
               TabIndex        =   4
               Top             =   240
               Value           =   -1  'True
               Width           =   1140
            End
            Begin EMS.SmartTextBox txtDescOrg 
               Height          =   315
               Left            =   8595
               TabIndex        =   26
               Top             =   225
               Width           =   2385
               _ExtentX        =   4207
               _ExtentY        =   556
               BackColor       =   14737632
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
            Begin MSMask.MaskEdBox mskOrg 
               Height          =   315
               Left            =   7515
               TabIndex        =   27
               Top             =   225
               Width           =   660
               _ExtentX        =   1164
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   6
               Mask            =   "###-##"
               PromptChar      =   "_"
            End
            Begin VB.Label lblOrg 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ศูนย์เครื่องจักรกลที่จำหน่าย"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   5265
               TabIndex        =   28
               Top             =   240
               Width           =   2160
            End
            Begin VB.Label Label4 
               BackStyle       =   0  'Transparent
               Caption         =   "หมายเหตุ"
               Height          =   240
               Left            =   1950
               TabIndex        =   24
               Top             =   645
               Width           =   750
            End
            Begin VB.Label lblDis 
               BackStyle       =   0  'Transparent
               Caption         =   "โดยวิธี "
               ForeColor       =   &H00FF0000&
               Height          =   240
               Left            =   2190
               TabIndex        =   23
               Top             =   255
               Width           =   555
            End
         End
         Begin VB.Label lblSelect 
            AutoSize        =   -1  'True
            BackColor       =   &H00F6CB8E&
            Caption         =   "เลือกทั้งหมด "
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   400
               Underline       =   -1  'True
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Index           =   1
            Left            =   420
            MouseIcon       =   "frmEMSS840.frx":0708
            MousePointer    =   99  'Custom
            TabIndex        =   30
            Top             =   60
            Width           =   900
         End
         Begin VB.Shape Shape1 
            BackColor       =   &H00000000&
            BackStyle       =   1  'Opaque
            BorderColor     =   &H00000000&
            FillColor       =   &H00F6CB8E&
            FillStyle       =   0  'Solid
            Height          =   5685
            Left            =   0
            Top             =   0
            Width           =   11265
         End
         Begin VB.Label Label15 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "บาท "
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   8775
            TabIndex        =   20
            Top             =   3375
            Width           =   1140
         End
         Begin VB.Label Label14 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเหตุ : "
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   -90
            TabIndex        =   17
            Top             =   3780
            Width           =   1860
         End
         Begin VB.Label Label13 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ราคาซื้อหรือได้มา : "
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   6345
            TabIndex        =   16
            Top             =   3375
            Width           =   1815
         End
         Begin VB.Label Label12 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเลขเครื่องจักรฯ : "
            ForeColor       =   &H00C00000&
            Height          =   330
            Index           =   0
            Left            =   -90
            TabIndex        =   15
            Top             =   3375
            Width           =   1860
         End
      End
      Begin VB.Frame fraUserDate 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   330
         Left            =   135
         TabIndex        =   11
         Top             =   6210
         Width           =   11310
      End
   End
End
Attribute VB_Name = "frmEMSS840"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS840"
Private Const SCREEN_ID = "EMSS840"
Private Const TITLE_NAME = "บันทึกวิธีจำหน่าย"

Private mIn_Out As String

Private mCArray As CgrdArray
Private mCGridEx As CGridEX
Private fMenu As Boolean
Private Const CONST_COL_COUNT = 24
Private Const CONST_CHKBOX = 0
Private Const CONST_NO = 1
Private Const CONST_BUDGET_YEAR_TIMES = 2
Private Const CONST_DOH_NO = 3 'รหัสเครื่องจักรในเงินทุน 9 หลักนอกเงินทุน 8 หลัก
Private Const CONST_DOH_NAME = 4 'รายละเอียดเครื่องจักร
Private Const CONST_DOH_MAKE_MODEL = 5 'ยี่ห้อ/รุ่น (EQ_MAKE_NAME +    EQ_MODEL_NAME)
Private Const CONST_DISPOSAL_NAME = 6 'จำหน่าย
Private Const CONST_DISPOSAL_METHOD_NAME = 7 'วิธีการจำหน่าย
Private Const CONST_DISPOSAL_DOH_NAME = 8 'ศูนย์เครื่องจักรกลที่จำหน่าย
Private Const CONST_CONFIRM_DISPOSAL_REMARK = 9 'หมายเหตุ การจำหน่าย /.ยังไม่จำหน่าย
Private Const CONST_CONFIRM_DISPOSAL_USER = 10 'ผู้บันทึกวิธีจำหน่าย
Private Const CONST_CONFIRM_DISPOSAL_DATETIME = 11  'วันที่บันทึกวิธีจำหน่าย
Private Const CONST_DISPOSAL_DOC_NO = 12 'เลขที่ประกาศ
Private Const CONST_DISPOSAL_DOC_DATE = 13  'วันที่ประกาศ
Private Const CONST_APPROVE_ID = 14 'ID ของการพิจารณาอนุมัติ
Private Const CONST_DOH_ID = 15  'ID ของเครื่องจักร
Private Const CONST_DISPOSAL_METHOD_ID = 16 'ID ของวิธีการจำหน่าย
Private Const CONST_FLAG_CONFIRM_DISPOSAL = 17 'Flag  Y= จำหน่าย N=ไม่จำหน่าย
Private Const CONST_Org_ID = 18
Private Const CONST_ORG_CODE = 19
Private Const CONST_ORG_NAME = 20
Private Const CONST_FLAG_CAN_EDIT = 21
Private Const CONST_OWNER_ORG_ID = 22
Private Const CONST_JN1_ORG_ID = 23
Private Type TypeDisPosal
    DISPOSAL_METHOD_ID As String
    DISPOSAL_METHOD_NAME As String
End Type
Private mArDisPosal() As TypeDisPosal
Private mOBJECT_CODE As String
Private lBudgetYear As String
Private lBudgetType As String
Private lPeriod As String
Private flagEMSS840 As Boolean
Private flagEMSS869 As Boolean
Public Property Let MENU(pFrom As Boolean)
   fMenu = pFrom
End Property
'
Public Property Let EMSS840(pFrom As Boolean)
   flagEMSS840 = pFrom
End Property

Public Property Let SetBudgetType(pData As String)
   lBudgetType = pData
End Property

Public Property Let SetBudgetYear(pData As String)
   lBudgetYear = pData
End Property

Public Property Let SetPeriod(pData As String)
   lPeriod = pData
End Property

Public Property Let gOBJECT_CODE(pData As String)
      mOBJECT_CODE = pData
End Property

Public Property Let pIn_Out(pData As String)
   mIn_Out = pData
End Property

Private Sub ChkSelect_Click()
   On Error Resume Next
   If ChkSelect.tag = "*" Then Exit Sub
   If ChkSelect.value Then
      Call ListCheckBox(-1)
   Else
      Call ListCheckBox(0)
   End If
End Sub


Private Sub ListCheckBox(ByVal mCase As Integer)
On Error Resume Next
Dim i As Long
  For i = 1 To mCArray.ItemCount
      If Trim(mCArray.data(i, CONST_FLAG_CAN_EDIT)) = "Y" Then
         mCArray.data(i, CONST_CHKBOX) = mCase
      End If
  Next
  mCGridEx.Rebind
End Sub
Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   If flagEMSS869 Then
      Dim frm As frmEMSS869
      Set frm = New frmEMSS869
      frm.SetfrmMainMenu = fMenu
      frm.SetBudgetType = lBudgetType
      Load frm
      Call Openform_Child(frm, , True)
   End If
   Unload Me
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdExit_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cmdFindOrg_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ShowPopUpOrg_Addresss(mskOrg, txtDescOrg)
   mLock.UnlockUI
   If mskOrg.enabled Then mskOrg.SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFindOrg_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If

End Sub

Private Sub SplitOrg_Code(ByVal pData As String, ByRef sOrgCode As String, ByRef sOrgSubCode As String)
On Error GoTo ErrHandle
Dim i As Integer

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


Private Function GetOrg_ID(mskAd As MaskEdBox, ByVal pCaption As String, txtDesc As SmartTextBox) As Boolean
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
If Not CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DATA_NOT_FOUND Then
   txtDesc.Text = ""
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
txtDesc.Text = pData(1)

GetOrg_ID = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetOrg_ID")
   Err.Raise gErrhandler.LastErrNo, "GetOrg_ID", gErrhandler.LastErrMsg
End Function

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
Dim iRow As Long
   If Not mLock.LockUI Then Exit Sub

   'Save
   iRow = grdEX.RowIndex(grdEX.Row)
   If Not Check_BeforeConfirm Then GoTo BEFORE_EXIT
   If Not Update_ToDB Then GoTo BEFORE_EXIT

   'Reload
   If Not LoadData Then
      Call Check_Enabled(No_Data_Found)
      mLock.UnlockUI
      If txtYear.enabled Then txtYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   grdEX.Row = iRow
   Call Check_Enabled(0)
   Call FillData
   
   mLock.UnlockUI
   If grdEX.enabled Then grdEX.SetFocus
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

Private Sub ShowPopUpOrg_Addresss(mskAd As MaskEdBox, txtDesc As SmartTextBox)
On Error GoTo ErrHandle
Dim frm As frmEMSS815
Dim sOrgCode As String
Set frm = New frmEMSS815

frm.gService_Type = gUser.Org_Level
frm.gService_Option = gOrgIntType.Internal
frm.gWITH_IN_ORG_LOGIN = FLAG_N
frm.gINCLUDE_SUB_ORG = FLAG_Y
frm.gAMPHUR_LEVEL = FLAG_N
frm.gCase = gConstCaseE8
frm.gSTATUS = FLAG_Y
frm.gSCREEN_ID = "EMSS815"
frm.gTITLE_NAME = "ค้นหาหน่วยงาน"
frm.show vbModal
If Not frm.SelectCancel Then
   sOrgCode = frm.gORG_CODE
   sOrgCode = sOrgCode & "-" & frm.gORG_SUBCODE
   mskAd.Text = sOrgCode
   mskAd.tag = frm.gORG_ID
   txtDesc.Text = frm.gOrg_Name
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

Private Sub Add_DataToGrid()
On Error GoTo ErrHandle

Dim sCode As String, sReMark As String
Dim i As Long

sReMark = Trim$(txtReMark.Text)
mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_CONFIRM_DISPOSAL_REMARK) = sReMark

If optDisposal(0).value = True Then sCode = FLAG_Y Else sCode = FLAG_N
mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_FLAG_CONFIRM_DISPOSAL) = sCode

If sCode = FLAG_Y Then
   mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_DISPOSAL_NAME) = gConstFLAG_CONFIRM_DISPOSAL_NAME_Y
   mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_DISPOSAL_METHOD_ID) = Trim$(mArDisPosal(cboDis.listindex).DISPOSAL_METHOD_ID)
   mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_DISPOSAL_METHOD_NAME) = Trim$(mArDisPosal(cboDis.listindex).DISPOSAL_METHOD_NAME)
Else
   mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_DISPOSAL_NAME) = gConstFLAG_CONFIRM_DISPOSAL_NAME_N
   mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_DISPOSAL_METHOD_ID) = ""
   mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_DISPOSAL_METHOD_NAME) = ""
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Add_DataToGrid")
   Err.Raise gErrhandler.LastErrNo, "Add_DataToGrid", gErrhandler.LastErrMsg
End Sub

Private Sub cmdSelect_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
If Not ValidateData Then GoTo BEFORE_EXIT
If Not LoadData Then
   Call Check_Enabled(No_Data_Found)
   mLock.UnlockUI
   If txtYear.enabled Then txtYear.SetFocus
   GoTo BEFORE_EXIT
End If
If grdEX.ItemCount > 0 Then grdEX.Row = 1
Call Check_Enabled(0)
Call FillData
mLock.UnlockUI
If grdEX.enabled Then grdEX.SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSelect_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
Dim sOrgCode As String, sOrgSubCode As String
ValidateData = False

'If Trim$(txtYear.Text) = "" Then
'   Call GetResMsg(0, GetMsg(Missing_Data, "ประจำปีงบประมาณ [YYYY]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'   mLock.UnlockUI
'   txtYear.SetFocus
'   GoTo BEFORE_EXIT
'Else
'   If Not IsNumeric(txtYear.Text) Or Len(txtYear.Text) <> 4 Or val(txtYear.Text) < 2500 Then
'      Call GetResMsg(0, GetMsg(Invalid_Data, "ประจำปีงบประมาณ", " [YYYY]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'      mLock.UnlockUI
'      txtYear.SetFocus
'      GoTo BEFORE_EXIT
'   End If
'End If
If Not Validate_Year(txtYear, False) Then
   mLock.UnlockUI
   txtYear.SetFocus
   GoTo BEFORE_EXIT
End If

If Trim$(txtSeqeunce.Text) <> "" Then
'   Call GetResMsg(0, GetMsg(Missing_Data, "ครั้งที่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'   mLock.UnlockUI
'   txtSeqeunce.SetFocus
'   GoTo BEFORE_EXIT
'Else
   If Not CheckNumberFloating(txtSeqeunce.Text, "99") Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ครั้งที่", " [ตัวเลขไม่เกิน 2 หลัก]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtSeqeunce.SetFocus
      GoTo BEFORE_EXIT
   End If
End If


ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub FillData()
On Error GoTo ErrHandle
Dim sCode As String, sMethod_ID As String, sReMark As String, sTemp As String
Dim i As Long
If mCArray.ItemCount > 0 Then
   sReMark = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_CONFIRM_DISPOSAL_REMARK))
   txtReMark.Text = sReMark
   sCode = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_FLAG_CONFIRM_DISPOSAL))
   sMethod_ID = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_DISPOSAL_METHOD_ID))
   mskOrg.tag = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_Org_ID))
   sTemp = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_ORG_CODE))
   If sTemp <> "" Then
      mskOrg.Text = sTemp
   End If
   txtDescOrg.Text = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_ORG_NAME))
   cboDis.listindex = -1
   For i = 0 To UBound(mArDisPosal)
      If mArDisPosal(i).DISPOSAL_METHOD_ID = sMethod_ID Then
         cboDis.listindex = i
         Exit For
      End If
   Next
   
   If gUser.ORG_ID <> Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_OWNER_ORG_ID)) Then
      If gUser.IsOrgCenter And gUser.ORG_ID = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_JN1_ORG_ID)) Then
         cmdFindOrg.enabled = True
         mskOrg.enabled = True
      Else
         cmdFindOrg.enabled = False
         mskOrg.enabled = False
      End If
   Else
      cmdFindOrg.enabled = True
      mskOrg.enabled = True
   End If
   
   cmdSave.enabled = cBoolTag(cmdSave.tag)    'True
   mLock.UnlockUI
   If sCode = FLAG_Y Then optDisposal(0).value = True Else optDisposal(1).value = True
Else
   txtReMark.Text = ""
   cboDis.listindex = -1
   cmdSave.enabled = False
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillData")
   Err.Raise gErrhandler.LastErrNo, "FillData", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle

mCArray.Clear
mCGridEx.Rebind
cboDis.Text = ""
mskOrg.Text = "___-__"
txtDescOrg.Text = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim pData() As String
Dim i As Long
Dim sYear As String, sTIMES_NO As String
Dim mServiceName As String

LoadData = False
mCArray.Clear
mCGridEx.DataClear

sYear = Trim$(txtYear.Text)
sTIMES_NO = Trim$(txtSeqeunce.Text)

pSASD = gSaSc.SASDAlloc
If Not modUtil.SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sYear) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "TIMES_NO", sTIMES_NO) Then GoTo BEFORE_EXIT
mServiceName = "E8_LstEQDisposalMethod"
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
sData = gSaSc.SASDGetValue(rcode, RET_CODE)
If val(sData) = RET_DATA_NOT_FOUND Then
   Call GetResMsg(0, GetMsg(No_Data_Found), , vbInformation, MSG_TITLE_INFORMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, RET_MSG)
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, ROW_COUNT)
Rowcount = val(sData)
ReDim pData(CONST_COL_COUNT - 1) As String

For i = 0 To Rowcount - 1
   
   pData(CONST_NO) = i + 1
   pData(CONST_BUDGET_YEAR_TIMES) = SASDGetValue_Array(gSaSc, rcode, "BUDGET_YEAR_TIMES", i)
   pData(CONST_DOH_NO) = Format_Machine(SASDGetValue_Array(gSaSc, rcode, "DOH_NO", i), True)
   pData(CONST_DOH_NAME) = SASDGetValue_Array(gSaSc, rcode, "DOH_NAME", i)
   pData(CONST_DOH_MAKE_MODEL) = SASDGetValue_Array(gSaSc, rcode, "DOH_MAKE_MODEL", i)
   
   pData(CONST_DISPOSAL_METHOD_NAME) = SASDGetValue_Array(gSaSc, rcode, "DISPOSAL_METHOD_NAME", i)
   pData(CONST_CONFIRM_DISPOSAL_REMARK) = SASDGetValue_Array(gSaSc, rcode, "CONFIRM_DISPOSAL_REMARK", i)
   pData(CONST_CONFIRM_DISPOSAL_USER) = SASDGetValue_Array(gSaSc, rcode, "CONFIRM_DISPOSAL_USER", i)
   pData(CONST_CONFIRM_DISPOSAL_DATETIME) = SASDGetValue_Array(gSaSc, rcode, "CONFIRM_DISPOSAL_DATETIME", i)
   pData(CONST_DOH_ID) = SASDGetValue_Array(gSaSc, rcode, "DOH_ID", i)
   pData(CONST_APPROVE_ID) = SASDGetValue_Array(gSaSc, rcode, "APPROVE_ID", i)
   pData(CONST_DISPOSAL_METHOD_ID) = SASDGetValue_Array(gSaSc, rcode, "DISPOSAL_METHOD_ID", i)
   pData(CONST_FLAG_CONFIRM_DISPOSAL) = SASDGetValue_Array(gSaSc, rcode, "FLAG_CONFIRM_DISPOSAL", i)
   pData(CONST_Org_ID) = SASDGetValue_Array(gSaSc, rcode, "ORG_ID", i)
   pData(CONST_ORG_CODE) = SASDGetValue_Array(gSaSc, rcode, "ORG_CODE", i)
   pData(CONST_ORG_NAME) = SASDGetValue_Array(gSaSc, rcode, "ORG_NAME", i)
   pData(CONST_FLAG_CAN_EDIT) = SASDGetValue_Array(gSaSc, rcode, "FLAG_CAN_EDIT", i)
   pData(CONST_DISPOSAL_DOH_NAME) = pData(CONST_ORG_CODE) & ":" & pData(CONST_ORG_NAME)
   
   pData(CONST_OWNER_ORG_ID) = SASDGetValue_Array(gSaSc, rcode, "OWNER_ORG_ID", i)
   pData(CONST_DISPOSAL_DOC_NO) = SASDGetValue_Array(gSaSc, rcode, "DISPOSAL_DOC_NO", i)
   pData(CONST_DISPOSAL_DOC_DATE) = ThaiDate(SASDGetValue_Array(gSaSc, rcode, "DISPOSAL_DOC_DATE", i))
   pData(CONST_JN1_ORG_ID) = SASDGetValue_Array(gSaSc, rcode, "JN1_ORG_ID", i)
  
   If Trim$(pData(CONST_FLAG_CONFIRM_DISPOSAL)) = FLAG_Y Then
      pData(CONST_DISPOSAL_NAME) = gConstFLAG_CONFIRM_DISPOSAL_NAME_Y
   Else
      pData(CONST_DISPOSAL_NAME) = gConstFLAG_CONFIRM_DISPOSAL_NAME_N
   End If

   pData(CONST_CONFIRM_DISPOSAL_DATETIME) = ThaiDate(pData(CONST_CONFIRM_DISPOSAL_DATETIME))

   
   mCArray.Add pData
  
Next

ChkSelect.value = vbUnchecked
mCGridEx.Rebind
LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function Update_ToDB() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim i As Long
Dim sData As String
Dim pData() As String
Dim sThaiDetail As String
Dim mServiceName As String
Dim sMsg As String

   sMsg = "ไม่สามารถบันทึกข้อมูลได้"
   Update_ToDB = False

Dim in_FLAG_CONFIRM_DISPOSAL As String, in_DISPOSAL_METHOD_ID As String
Dim in_CONFIRM_DISPOSAL_REMARK As String, in_DISPOSAL_ORG_ID As String
Dim in_APPROVE_ID As String, in_BUDGET_YEAR As String, in_TIMES_NO As String
Dim in_ROW_COUNT As Integer

   If optDisposal(0).value = True Then in_FLAG_CONFIRM_DISPOSAL = FLAG_Y Else in_FLAG_CONFIRM_DISPOSAL = FLAG_N
   If in_FLAG_CONFIRM_DISPOSAL = FLAG_Y Then
      in_DISPOSAL_METHOD_ID = Trim$(mArDisPosal(cboDis.listindex).DISPOSAL_METHOD_ID)
   End If
   in_CONFIRM_DISPOSAL_REMARK = Trim$(txtReMark.Text)
   in_DISPOSAL_ORG_ID = Trim$(mskOrg.tag)
   'in_APPROVE_ID = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_APPROVE_ID))
   in_BUDGET_YEAR = Trim$(txtYear.Text)
   in_TIMES_NO = Trim$(txtSeqeunce.Text)


   pSASD = gSaSc.SASDAlloc
   If Not modUtil.SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "FLAG_CONFIRM_DISPOSAL", in_FLAG_CONFIRM_DISPOSAL) Then GoTo BEFORE_EXIT
   If in_FLAG_CONFIRM_DISPOSAL = FLAG_Y Then
      If Not modUtil.SASDAddVar(gSaSc, pSASD, "DISPOSAL_METHOD_ID", in_DISPOSAL_METHOD_ID) Then GoTo BEFORE_EXIT
   End If
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "DISPOSAL_ORG_ID", in_DISPOSAL_ORG_ID) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "CONFIRM_DISPOSAL_REMARK", in_CONFIRM_DISPOSAL_REMARK) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   
   in_ROW_COUNT = 0
   For i = 1 To mCArray.ItemCount
      If val(mCArray.data(i, CONST_CHKBOX)) <> 0 Then
         in_BUDGET_YEAR = ""
         in_TIMES_NO = ""
         pData = Split(mCArray.data(i, CONST_BUDGET_YEAR_TIMES), "/")
         If UBound(pData) >= 1 Then
            in_BUDGET_YEAR = Trim$(pData(0))
            in_TIMES_NO = Trim$(pData(1))
         End If
         
         in_APPROVE_ID = mCArray.data(i, CONST_APPROVE_ID)
         
         If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "BUDGET_YEAR", in_BUDGET_YEAR, in_ROW_COUNT) Then GoTo BEFORE_EXIT
         If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "TIMES_NO", in_TIMES_NO, in_ROW_COUNT) Then GoTo BEFORE_EXIT
         If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "APPROVE_ID", in_APPROVE_ID, in_ROW_COUNT) Then GoTo BEFORE_EXIT
         in_ROW_COUNT = in_ROW_COUNT + 1
      End If
   Next
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ROW_COUNT", in_ROW_COUNT) Then GoTo BEFORE_EXIT
   mServiceName = "E8_ConfEQDisposalMethod"
   If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If rcode <= 0 Then
      Call GetResMsg(0, sMsg, mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
      Call EndProgram
      GoTo BEFORE_EXIT
   End If
   
   sData = gSaSc.SASDGetValue(rcode, RET_CODE)
   If val(sData) = RET_DUPLICATE_DATA Then
      sThaiDetail = gSaSc.SASDGetValue(rcode, RET_MSG_TH)
      sData = gSaSc.SASDGetValue(rcode, RET_MSG)
      Call GetResMsg(0, sMsg & " เนื่องจาก" & sThaiDetail, sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
      sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
      Call GetResMsg(0, sMsg, sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If
   
   Update_ToDB = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Update_ToDB")
   Err.Raise gErrhandler.LastErrNo, "Update_ToDB", gErrhandler.LastErrMsg
End Function

Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

    frmMain.lblScreenName.Caption = TITLE_NAME
    frmMain.cStatusBar1.FormNo = SCREEN_ID
    If flagEMSS840 Then
      flagEMSS840 = False
      flagEMSS869 = True
      txtYear.Text = lBudgetYear
      txtSeqeunce.Text = lPeriod
      If Not ValidateData Then GoTo BEFORE_EXIT
      If Not LoadData Then
         Call Check_Enabled(No_Data_Found)
         mLock.UnlockUI
         GoTo BEFORE_EXIT
      End If
      If grdEX.ItemCount > 0 Then grdEX.Row = 1
      Call Check_Enabled(0)
      Call FillData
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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   If Not mCArray Is Nothing Then Set mCArray = Nothing
   If Not mCGridEx Is Nothing Then Set mCGridEx = Nothing
   If Not mLock Is Nothing Then Set mLock = Nothing
    Set frmEMSS840 = Nothing
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
Set mLock = New clsLockUI
Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   '!!! Must Call ControlPermission Before InitForm_Stype !!!
   Call ControlPermission
   Call InitForm_Style(Me, True, True, False)

   cmdSelect.enabled = cBoolTag(cmdSelect.tag)
   mLock.UnlockUI
   optDisposal(0).value = True
   mLock.LockUI
   Call Check_Enabled(No_Data_Found)
   Call InitGrid
   If Not LoadData_DisPosal Then Call CHECK_ENABLED_UI(Me, False, cmdExit.name): GoTo BEFORE_EXIT
   Shape1.FillColor = COLOR_TAB_PANEL
   fraData.BackColor = COLOR_TAB_PANEL
   lblSelect(1).BackColor = COLOR_TAB_PANEL
   ChkSelect.BackColor = COLOR_TAB_PANEL
   optDisposal(0).BackColor = COLOR_TAB_PANEL
   optDisposal(1).BackColor = COLOR_TAB_PANEL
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

Private Function ControlPermission() As Boolean
On Error GoTo ErrHandle
   Me.tag = mOBJECT_CODE
    cmdSelect.tag = gE8_CMD_SERACH  ' ค้นหา
    cmdSave.tag = gE8_CMD_EDIT   ' บันทึก
'    Call SetTagPermission(Me, mOBJECT_CODE, True)
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ControlPermission")
   Err.Raise gErrhandler.LastErrNo, "ControlPermission", gErrhandler.LastErrMsg
End Function

Private Sub InitGrid()
On Error GoTo ErrHandle
Dim colNew As JSColumn

Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Dim fmtCon As JSFmtCondition

Call Grid_Init_Default(grdEX, False, True, True)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditCheckBox, "เลือก", 10, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 10, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปี / ครั้งที่", 20, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 30, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อเครื่องจักรกล", 50, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยี่ห้อ/รุ่น", 40, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำหน่าย", 20, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "โดยวิธี", 30, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เครื่องจักรกลที่จำหน่าย", 50, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเหตุ", 50, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้บันทึก", 30, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่บันทึก", 30, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ประกาศ", 40, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ประกาศ", 30, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "APPROVE_ID", 0, jgexAlignCenter, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "DOH_ID", 0, jgexAlignCenter, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "DISPOSAL_METHOD_ID", 0, jgexAlignCenter, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
m_TotalWidth = 140

Call CrateGrid(grdEX, m_GXColumns, m_TotalWidth)

Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray
Call mCArray.init(CONST_COL_COUNT)
Call mCGridEx.InitObject(grdEX, mCArray, , False)
grdEX.AllowEdit = True
mCGridEx.AutoSortColumn = False
mCGridEx.NotColumnResize = True

'เก็บไว้ก่อน
'Set fmtCon = grdEX.FmtConditions.Add(CONST_FLAG_CAN_EDIT + 1, jgexEqual, "N")
'fmtCon.FormatStyle.ForeColor = vbRed

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function Check_BeforeConfirm() As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim n As Long
   Check_BeforeConfirm = False
   If Not optDisposal(0).value And Not optDisposal(1).value Then
      Call GetResMsg(0, GetMsg(Reguire_OptionButton, "การจำหน่าย/ไม่จำหน่าย"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If

   If optDisposal(0).value Then
      If UBound(mArDisPosal) > -1 Then
         For i = 0 To UBound(mArDisPosal)
            If Trim$(mArDisPosal(i).DISPOSAL_METHOD_NAME) = Trim$(cboDis.Text) Then
               cboDis.listindex = i
               Exit For
            End If
         Next
      End If
      If cboDis.listindex = -1 Then
         If Trim$(cboDis.Text) = "" Then
            Call GetResMsg(0, GetMsg(Require_Data_Combo, "วิธีจำหน่าย"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If cboDis.enabled Then cboDis.SetFocus
            GoTo BEFORE_EXIT
         Else
            Call GetResMsg(0, GetMsg(Invalid_Data, "วิธีจำหน่าย", "กรุณาระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If cboDis.enabled Then cboDis.SetFocus
            GoTo BEFORE_EXIT
         End If
      End If
   End If
   
   n = 0
   For i = 1 To mCArray.ItemCount
      If val(mCArray.data(i, CONST_CHKBOX)) <> 0 Then
         n = n + 1
      End If
   Next
   If n <= 0 Then
      Call MsgBox("กรุณาเลือกรายการที่ต้องการบันทึกอย่างน้อย 1 รายการ", vbOK + vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If


Check_BeforeConfirm = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Check_BeforeConfirm")
   Err.Raise gErrhandler.LastErrNo, "Check_BeforeConfirm", gErrhandler.LastErrMsg
End Function


Private Sub Check_Enabled(ByVal errCode As Long)
On Error GoTo ErrHandle

If errCode = No_Data_Found Then
   fraData.enabled = False
   cmdSave.enabled = False
Else
   fraData.enabled = True
   optDisposal(0).enabled = True
   optDisposal(1).enabled = True
   cboDis.enabled = True
   txtReMark.Locked = False
   txtReMark.TabStop = True
   cmdSave.enabled = cBoolTag(cmdSave.tag)
End If


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Check_Enabled")
   Err.Raise gErrhandler.LastErrNo, "Check_Enabled", gErrhandler.LastErrMsg
End Sub

Private Sub grdEX_Change()
   On Error Resume Next
   Call CheckGrid
End Sub

Private Sub grdEX_BeforeColEdit(ByVal ColIndex As Integer, ByVal Cancel As GridEX20.JSRetBoolean)
   If ColIndex = 1 Then
      If Trim(grdEX.value(CONST_FLAG_CAN_EDIT + 1)) = "Y" Then
         Debug.Print Trim(grdEX.value(CONST_FLAG_CAN_EDIT + 1))
      Else
         Debug.Print Trim(grdEX.value(CONST_FLAG_CAN_EDIT + 1))
         If Trim(grdEX.value(CONST_DISPOSAL_METHOD_ID + 1)) = "1" Then
            Call GetResMsg(0, "รายการเครื่องจักรกลนี้ ถูกนำไปประกาศขายทอดตลาดแล้ว", , vbExclamation, MSG_TITLE_EXCLAMATION)
         Else
            Call GetResMsg(0, "รายการเครื่องจักรกลนี้ ถูกนำไปจำหน่ายโดยวิธีอื่นแล้ว", , vbExclamation, MSG_TITLE_EXCLAMATION)
         End If
         Cancel = True
      End If
   End If
End Sub

Private Sub grdEX_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call FillData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdEX_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdEX_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call FillData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdEX_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
Dim sMsg As String
   If Not mLock.LockUI Then
      Exit Sub
   End If

If KeyCode = vbKeyReturn Then
   If mskOrg.Text <> gConstOrgAddressFormat Then
      If Not GetOrg_ID(mskOrg, sMsg, txtDescOrg) Then GoTo BEFORE_EXIT
   End If
End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskOrgJN2_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If

End Sub

Private Sub optDisposal_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

If Index = 0 Then  'จำหน่าย

   cboDis.Visible = True
   lblDis.Visible = True
   lblOrg.Visible = True
   mskOrg.Visible = True
   cmdFindOrg.Visible = True
   txtDescOrg.Visible = True
   
   cboDis.enabled = True
   txtReMark.Visible = True
   txtReMark.enabled = True
   txtReMark.Text = ""
   cboDis.listindex = -1
   
Else  'ไม่จำหน่าย

   cboDis.Visible = False
   lblDis.Visible = False
   lblOrg.Visible = False
   mskOrg.Visible = False
   cmdFindOrg.Visible = False
   txtDescOrg.Visible = False
   
   txtReMark.Visible = True
   txtReMark.enabled = True
   txtReMark.Text = ""
   cboDis.listindex = -1
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "optDisposal_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtReMark_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtReMark)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtReMark_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtReMark_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtSeqeunce_Change()
On Error GoTo ErrHandle

Call ClearGrid
Call Check_Enabled(No_Data_Found)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtSeqeunce_Change")
   Err.Raise gErrhandler.LastErrNo, "txtSeqeunce_Change", gErrhandler.LastErrMsg
End Sub

Private Sub txtSeqeunce_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtSeqeunce)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtSeqeunce_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtSeqeunce_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtYear_Change()
On Error GoTo ErrHandle

Call ClearGrid
Call Check_Enabled(No_Data_Found)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_Change")
   Err.Raise gErrhandler.LastErrNo, "txtYear_Change", gErrhandler.LastErrMsg
End Sub

Private Function LoadData_DisPosal() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim mServiceName As String, sName As String
Dim pData() As String
Dim blnFlag As Boolean  ' check ดูว่า มี record status Y
Dim i As Long
LoadData_DisPosal = False
blnFlag = False
cboDis.Clear
sName = "วิธีจำหน่าย"
pSASD = gSaSc.SASDAlloc
If Not modUtil.SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
mServiceName = "E8_LstDisposalMethod"
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
If rcode <= 0 Then
   Call GetResMsg(0, "ไม่สามารถแสดงข้อมูล" & vbNewLine & sName & "ได้", mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, RET_CODE)
If val(sData) = RET_DATA_NOT_FOUND Then
   mCGridEx.Rebind
   Call GetResMsg(0, GetMsg(No_Data_Found, sName), , vbInformation, MSG_TITLE_INFORMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(0, "ไม่สามารถแสดงข้อมูล" & vbNewLine & sName & "ได้", sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, ROW_COUNT)
Rowcount = val(sData)

ReDim pData(2) As String
ReDim mArDisPosal(0) As TypeDisPosal

For i = 0 To Rowcount - 1

   pData(2) = gSaSc.SASDGetValue(rcode, "STATUS" & "[" & i & "]")
   If Trim$(pData(2)) = "Y" Then
      If i <> 0 And blnFlag Then    'ไม่ใช่ Record แรก
         ReDim Preserve mArDisPosal(UBound(mArDisPosal) + 1) As TypeDisPosal
      End If
      pData(0) = gSaSc.SASDGetValue(rcode, "DISPOSAL_METHOD_ID" & "[" & i & "]")
      pData(1) = gSaSc.SASDGetValue(rcode, "DISPOSAL_METHOD_NAME" & "[" & i & "]")
      mArDisPosal(UBound(mArDisPosal)).DISPOSAL_METHOD_ID = pData(0)
      mArDisPosal(UBound(mArDisPosal)).DISPOSAL_METHOD_NAME = pData(1)
      cboDis.AddItem mArDisPosal(UBound(mArDisPosal)).DISPOSAL_METHOD_NAME, UBound(mArDisPosal)
      blnFlag = True
   End If
Next

If Not blnFlag Then
   Call GetResMsg(0, "ข้อมูล" & sName & "ทั้งหมดถูกยกเลิก", , vbInformation, MSG_TITLE_INFORMATION)
   GoTo BEFORE_EXIT
End If

LoadData_DisPosal = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData_DisPosal")
   Err.Raise gErrhandler.LastErrNo, "LoadData_DisPosal", gErrhandler.LastErrMsg
End Function

Private Sub txtYear_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtYear)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtYear_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub CheckGrid()
On Error Resume Next
Dim i As Long
Dim lSum As Long
   
   For i = 1 To grdEX.ItemCount
     If i = grdEX.RowIndex(grdEX.Row) Then
          If val(grdEX.value(CONST_CHKBOX + 1)) <> 0 Then
             lSum = lSum + 1
          End If
     Else
         If val(mCArray.data(i, CONST_CHKBOX)) <> 0 Then
            lSum = lSum + 1
         End If
     End If
   Next
   
   ChkSelect.tag = "*"
   If lSum = grdEX.ItemCount Then
      ChkSelect.value = 1
   Else
      ChkSelect.value = 0
   End If
   
   ChkSelect.tag = ""
End Sub
