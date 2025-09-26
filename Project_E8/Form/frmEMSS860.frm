VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS860 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   9420
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   14490
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   9420
   ScaleWidth      =   14490
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6630
      Left            =   60
      TabIndex        =   3
      Top             =   0
      Width           =   11550
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "รายการ"
         Height          =   5730
         Left            =   135
         TabIndex        =   6
         Top             =   855
         Width           =   11310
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
            TabIndex        =   9
            Top             =   4500
            Width           =   11040
            Begin VB.OptionButton optDisposal 
               BackColor       =   &H00F6CB8E&
               Caption         =   "จำหน่าย"
               Height          =   285
               Index           =   0
               Left            =   330
               TabIndex        =   14
               Top             =   240
               Value           =   -1  'True
               Width           =   1140
            End
            Begin VB.OptionButton optDisposal 
               BackColor       =   &H00F6CB8E&
               Caption         =   "ยังไม่จำหน่าย"
               Height          =   285
               Index           =   1
               Left            =   330
               TabIndex        =   13
               Top             =   645
               Width           =   1590
            End
            Begin VB.ComboBox cboDis 
               Height          =   315
               Left            =   2730
               TabIndex        =   12
               Top             =   210
               Width           =   2835
            End
            Begin VB.CommandButton cmdSave 
               Caption         =   "บันทึก"
               Height          =   360
               Left            =   9840
               TabIndex        =   10
               Top             =   625
               Width           =   1140
            End
            Begin EMS.SmartTextBox txtReMark 
               Height          =   315
               Left            =   2730
               TabIndex        =   11
               Top             =   630
               Width           =   5235
               _ExtentX        =   9234
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               MaxValue        =   0
               MaxLength       =   250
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
            Begin VB.Label lblDis 
               BackStyle       =   0  'Transparent
               Caption         =   "โดยวิธี "
               ForeColor       =   &H00FF0000&
               Height          =   240
               Left            =   2190
               TabIndex        =   16
               Top             =   255
               Width           =   555
            End
            Begin VB.Label Label4 
               BackStyle       =   0  'Transparent
               Caption         =   "หมายเหตุ"
               Height          =   240
               Left            =   1950
               TabIndex        =   15
               Top             =   645
               Width           =   750
            End
         End
         Begin VB.CheckBox ChkSelect 
            Height          =   225
            Left            =   120
            TabIndex        =   7
            TabStop         =   0   'False
            Top             =   60
            Width           =   225
         End
         Begin GridEX20.GridEX grdEX 
            Height          =   4185
            Left            =   120
            TabIndex        =   8
            Top             =   330
            Width           =   11040
            _ExtentX        =   19473
            _ExtentY        =   7382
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
            FormatStyle(1)  =   "frmEMSS860.frx":0000
            FormatStyle(2)  =   "frmEMSS860.frx":015C
            FormatStyle(3)  =   "frmEMSS860.frx":020C
            FormatStyle(4)  =   "frmEMSS860.frx":02C0
            FormatStyle(5)  =   "frmEMSS860.frx":0398
            FormatStyle(6)  =   "frmEMSS860.frx":0450
            ImageCount      =   0
            PrinterProperties=   "frmEMSS860.frx":0530
         End
         Begin VB.Label Label12 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเลขเครื่องจักรฯ : "
            ForeColor       =   &H00C00000&
            Height          =   330
            Index           =   0
            Left            =   -90
            TabIndex        =   21
            Top             =   3375
            Width           =   1860
         End
         Begin VB.Label Label13 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ราคาซื้อหรือได้มา : "
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   6345
            TabIndex        =   20
            Top             =   3375
            Width           =   1815
         End
         Begin VB.Label Label14 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเหตุ : "
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   -90
            TabIndex        =   19
            Top             =   3780
            Width           =   1860
         End
         Begin VB.Label Label15 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "บาท "
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   8775
            TabIndex        =   18
            Top             =   3375
            Width           =   1140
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
            MouseIcon       =   "frmEMSS860.frx":0708
            MousePointer    =   99  'Custom
            TabIndex        =   17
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
      End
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
         Left            =   180
         TabIndex        =   4
         Top             =   180
         Width           =   11310
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   315
            Index           =   0
            Left            =   6795
            TabIndex        =   22
            TabStop         =   0   'False
            Top             =   180
            Width           =   375
         End
         Begin VB.CommandButton cmdSelect 
            Caption         =   "แสดงข้อมูล"
            Height          =   375
            Left            =   9870
            TabIndex        =   5
            Top             =   120
            Width           =   1335
         End
         Begin EMS.SmartTextBox txtDocNo 
            Height          =   315
            Left            =   5025
            TabIndex        =   0
            Top             =   180
            Width           =   1740
            _ExtentX        =   3069
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   40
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
         Begin VB.Label lblJN 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "อ้างอิงถึงเลขที่ จน.5"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   3600
            TabIndex        =   23
            Top             =   225
            Width           =   1335
         End
      End
   End
   Begin VB.Frame fraButtom 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "Frame4"
      Height          =   510
      Left            =   60
      TabIndex        =   1
      Top             =   6615
      Width           =   11445
      Begin VB.CommandButton cmdExit 
         Caption         =   "ออก"
         Height          =   375
         Left            =   10080
         TabIndex        =   2
         Top             =   45
         Width           =   1335
      End
   End
End
Attribute VB_Name = "frmEMSS860"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS860"
Private Const SCREEN_ID = "EMSS860"
Private Const TITLE_NAME = "บันทึกวิธีจำหน่าย"

Private mIn_Out As String

Private mCArray As CgrdArray
Private mCGridEx As CGridEX

Private Const CONST_COL_COUNT = 23
Private Const CONST_CHKBOX = 0
Private Const CONST_NO = 1
Private Const CONST_JN5_D_ID = 2
Private Const CONST_MAKE_ID = 3
Private Const CONST_MAKE_CODE = 4
Private Const CONST_MAKE_NAME = 5
Private Const CONST_PART_ID = 6
Private Const CONST_PART_CODE = 7
Private Const CONST_PART_NAME = 8
Private Const CONST_DISPOSAL_TH_NAME = 9
Private Const CONST_DISPOSAL_NAME = 10
Private Const CONST_UNIT_PRICE = 11
Private Const CONST_QUANTITY = 12
Private Const CONST_PRICE = 13
Private Const CONST_CURRENT_PRICE = 14
Private Const CONST_LAST_SALES_PRICE = 15
Private Const CONST_FLAG_DISPOSAL = 16
Private Const CONST_OPINION_REMARK = 17
Private Const CONST_DISPOSAL_METHOD_ID = 18
Private Const CONST_CONFIRM_DISPOSAL_REMARK = 19
Private Const CONST_CONFIRM_DISPOSAL_DATETIME = 20
Private Const CONST_CONFRIM_DISPOSAL_USER = 21
Private Const CONST_FLAG_CAN_EDIT = 22

Private Const CAN_EDIT_Y = "Y"
Private Const CAN_EDIT_N = "N"
Private Type TypeDisPosal
    DISPOSAL_METHOD_ID As String
    DISPOSAL_METHOD_NAME As String
End Type

Private mArDisPosal() As TypeDisPosal
Private mOBJECT_CODE As String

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

Private Sub cmdCancel_Click()

End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

    Unload Me
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdExit_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cmdFind_Click(Index As Integer)
On Error GoTo ErrHandle
   Dim loadFlag As Boolean
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim FrmPopUp As frmEMSS830
   Set FrmPopUp = New frmEMSS830
       FrmPopUp.gORG_ID = gUser.Org_ID
       FrmPopUp.gCase = gConstCaseJN5
       FrmPopUp.gService_Option = "JN5"
       
   Load FrmPopUp
   FrmPopUp.show vbModal
   loadFlag = FrmPopUp.gConfirm
   txtDocNo.tag = FrmPopUp.gJN5_ID
   txtDocNo.Text = FrmPopUp.gDOC_NO
   Unload FrmPopUp
   
'   If loadFlag Then
'      If LoadData("S") Then GoTo BEFORE_EXIT
'   End If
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
pData(6) = "'"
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
   If Not LoadData("E") Then
      Call Check_Enabled(No_Data_Found)
      mLock.UnlockUI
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
Dim Frm As frmEMSS815
Dim sOrgCode As String
Set Frm = New frmEMSS815

Frm.gService_Type = gUser.Org_Level
Frm.gService_Option = gOrgIntType.Internal
Frm.gWITH_IN_ORG_LOGIN = FLAG_N
Frm.gINCLUDE_SUB_ORG = FLAG_Y
Frm.gAMPHUR_LEVEL = FLAG_N
Frm.gCase = gConstCaseE8
Frm.gSTATUS = FLAG_Y
Frm.gSCREEN_ID = "EMSS815"
Frm.gTITLE_NAME = "ค้นหาหน่วยงาน"
Frm.show vbModal
If Not Frm.SelectCancel Then
   sOrgCode = Frm.gORG_CODE
   sOrgCode = sOrgCode & "-" & Frm.gORG_SUBCODE
   mskAd.Text = sOrgCode
   mskAd.tag = Frm.gORG_ID
   txtDesc.Text = Frm.gOrg_Name
   mLock.UnlockUI
   If mskAd.enabled Then mskAd.SetFocus
End If

Unload Frm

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
mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_OPINION_REMARK) = sReMark

If optDisposal(0).value = True Then
   sCode = FLAG_Y
   mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_FLAG_DISPOSAL) = FLAG_Y
Else
   sCode = FLAG_N
   mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_FLAG_DISPOSAL) = FLAG_N
End If

If sCode = FLAG_Y Then
   mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_CONFIRM_DISPOSAL_REMARK) = gConstFLAG_CONFIRM_DISPOSAL_NAME_Y
   mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_DISPOSAL_METHOD_ID) = Trim$(mArDisPosal(cboDis.listindex).DISPOSAL_METHOD_ID)
Else
   mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_CONFIRM_DISPOSAL_REMARK) = gConstFLAG_CONFIRM_DISPOSAL_NAME_N
   mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_DISPOSAL_METHOD_ID) = ""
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
If txtDocNo.tag = "" Then
   If Not LoadData("E") Then
      Call Check_Enabled(No_Data_Found)
      mLock.UnlockUI
      GoTo BEFORE_EXIT
   End If
ElseIf Not LoadData("S") Then
   Call Check_Enabled(No_Data_Found)
   mLock.UnlockUI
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

If Trim$(txtDocNo.Text) = "" Then
   Call GetResMsg(0, GetMsg(Missing_Data, "เลขที่บันทึกข้อความ จน.5"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   txtDocNo.SetFocus
   GoTo BEFORE_EXIT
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
Dim sCode As String, sMethod_ID As String, sReMark As String
Dim i As Long
If mCArray.ItemCount > 0 Then
   sReMark = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_CONFIRM_DISPOSAL_REMARK))
   txtReMark.Text = sReMark
   sCode = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_FLAG_DISPOSAL))
   sMethod_ID = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_DISPOSAL_METHOD_ID))
   cboDis.listindex = -1
   For i = 0 To UBound(mArDisPosal)
      If mArDisPosal(i).DISPOSAL_METHOD_ID = sMethod_ID Then
         cboDis.listindex = i
         Exit For
      End If
   Next
   
   txtReMark.Text = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_CONFIRM_DISPOSAL_REMARK))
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

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Function LoadData(ByVal sService_option As String) As Boolean
   On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim sData As String
   Dim pData() As String
   Dim i As Long
   Dim sYear As String, sTIMES_NO As String
   Dim mServiceName As String
   Dim blnEOF As Boolean
   Dim out_JN5_ID As String
   Dim out_JN5_D_ID As String
   Dim out_MAKE_ID As String
   Dim out_make_code As String
   Dim out_MAKE_NAME As String
   Dim out_PART_ID As String
   Dim out_PART_CODE As String
   Dim out_PART_NAME As String
   Dim out_DISPOSAL_NAME As String
   Dim out_UNIT_PRICE As String
   Dim out_QUANTITY As String
   Dim out_price As String
   Dim out_CURRENT_PRICE As String
   Dim out_LAST_SALES_PRICE As String
   Dim out_FLAG_DISPOSAL As String
   Dim out_OPINION_REMARK As String
   Dim out_DISPOSAL_METHOD_ID As String
   Dim out_CONFIRM_DISPOSAL_REMARK As String
   Dim out_CONFIRM_DISPOSAL_DATETIME As String
   Dim out_CONFRIM_DISPOSAL_USER As String
   Dim out_FLAG_CAN_EDIT As String
   Dim lng_JN5_ID As Long
   Dim lng_JN5_D_ID As Long
   Dim lng_MAKE_ID As Long
   Dim lng_make_code As Long
   Dim lng_MAKE_NAME As Long
   Dim lng_PART_ID As Long
   Dim lng_PART_CODE As Long
   Dim lng_PART_NAME As Long
   Dim lng_DISPOSAL_NAME As Long
   Dim lng_UNIT_PRICE As Long
   Dim lng_QUANTITY As Long
   Dim lng_price As Long
   Dim lng_CURRENT_PRICE As Long
   Dim lng_LAST_SALES_PRICE As Long
   Dim lng_FLAG_DISPOSAL As Long
   Dim lng_OPINION_REMARK As Long
   Dim lng_DISPOSAL_METHOD_ID As Long
   Dim lng_CONFIRM_DISPOSAL_REMARK As Long
   Dim lng_CONFIRM_DISPOSAL_DATETIME As Long
   Dim lng_CONFRIM_DISPOSAL_USER As Long
   Dim lng_FLAG_CAN_EDIT As Long

   LoadData = False
   mCArray.Clear
   mCGridEx.DataClear
   
   pSASD = gSaSc.SASDAlloc
   If Not modUtil.SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", sService_option) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "JN5_ID", txtDocNo.tag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", txtDocNo.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
      
   mServiceName = "E8_LstPartDisposalMethod"
   If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   sData = gSaSc.SASDGetValue(rcode, RET_CODE)
   If val(sData) = RET_DATA_NOT_FOUND Then
      sData = gSaSc.SASDGetValue(rcode, RET_MSG_TH)
      Call GetResMsg(0, sData, , vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
      sData = gSaSc.SASDGetValue(rcode, RET_MSG)
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If

   sData = gSaSc.SASDGetValue(rcode, ROW_COUNT)
   Rowcount = val(sData)
   ReDim pData(CONST_COL_COUNT - 1) As String
   out_JN5_ID = SASDGetValue(gSaSc, rcode, "JN5_ID")
   out_JN5_D_ID = SASDGetValue(gSaSc, rcode, "JN5_D_ID")
   out_MAKE_ID = SASDGetValue(gSaSc, rcode, "MAKE_ID")
   out_make_code = SASDGetValue(gSaSc, rcode, "MAKE_CODE")
   out_MAKE_NAME = SASDGetValue(gSaSc, rcode, "MAKE_NAME")
   out_PART_ID = SASDGetValue(gSaSc, rcode, "PART_ID")
   out_PART_CODE = SASDGetValue(gSaSc, rcode, "PART_CODE")
   out_PART_NAME = SASDGetValue(gSaSc, rcode, "PART_NAME")
   out_DISPOSAL_NAME = SASDGetValue(gSaSc, rcode, "DISPOSAL_METHOD_NAME")
   out_UNIT_PRICE = SASDGetValue(gSaSc, rcode, "UNIT_PRICE")
   out_QUANTITY = SASDGetValue(gSaSc, rcode, "QUANTITY")
   out_price = SASDGetValue(gSaSc, rcode, "PRICE")
   out_CURRENT_PRICE = SASDGetValue(gSaSc, rcode, "CURRENT_PRICE")
   out_LAST_SALES_PRICE = SASDGetValue(gSaSc, rcode, "LAST_SALES_PRICE")
   out_FLAG_DISPOSAL = SASDGetValue(gSaSc, rcode, "FLAG_CONFIRM_DISPOSAL")
   out_OPINION_REMARK = SASDGetValue(gSaSc, rcode, "OPINION_REMARK")
   out_DISPOSAL_METHOD_ID = SASDGetValue(gSaSc, rcode, "DISPOSAL_METHOD_ID")
   out_CONFIRM_DISPOSAL_REMARK = SASDGetValue(gSaSc, rcode, "CONFIRM_DISPOSAL_REMARK")
   out_CONFIRM_DISPOSAL_DATETIME = SASDGetValue(gSaSc, rcode, "CONFIRM_DISPOSAL_DATETIME")
   out_CONFRIM_DISPOSAL_USER = SASDGetValue(gSaSc, rcode, "CONFRIM_DISPOSAL_USER")
   out_FLAG_CAN_EDIT = SASDGetValue(gSaSc, rcode, "FLAG_CAN_EDIT")
   lng_JN5_ID = 1
   lng_JN5_D_ID = 1
   lng_MAKE_ID = 1
   lng_make_code = 1
   lng_MAKE_NAME = 1
   lng_PART_ID = 1
   lng_PART_CODE = 1
   lng_PART_NAME = 1
   lng_DISPOSAL_NAME = 1
   lng_UNIT_PRICE = 1
   lng_QUANTITY = 1
   lng_price = 1
   lng_CURRENT_PRICE = 1
   lng_LAST_SALES_PRICE = 1
   lng_FLAG_DISPOSAL = 1
   lng_OPINION_REMARK = 1
   lng_DISPOSAL_METHOD_ID = 1
   lng_CONFIRM_DISPOSAL_REMARK = 1
   lng_CONFIRM_DISPOSAL_DATETIME = 1
   lng_CONFRIM_DISPOSAL_USER = 1
   lng_FLAG_CAN_EDIT = 1
For i = 0 To Rowcount - 1
   ReDim pData(CONST_COL_COUNT - 1) As String
   pData(CONST_NO) = i + 1
   pData(CONST_CHKBOX) = 0
   txtDocNo.tag = Trim$(GetParam(out_JN5_ID, lng_JN5_ID, blnEOF))
   pData(CONST_JN5_D_ID) = Trim$(GetParam(out_JN5_D_ID, lng_JN5_D_ID, blnEOF))
   pData(CONST_MAKE_ID) = Trim$(GetParam(out_MAKE_ID, lng_MAKE_ID, blnEOF))
   pData(CONST_MAKE_CODE) = Trim$(GetParam(out_make_code, lng_make_code, blnEOF))
   pData(CONST_MAKE_NAME) = Trim$(GetParam(out_MAKE_NAME, lng_MAKE_NAME, blnEOF))
   pData(CONST_PART_ID) = Trim$(GetParam(out_PART_ID, lng_PART_ID, blnEOF))
   pData(CONST_PART_CODE) = Trim$(GetParam(out_PART_CODE, lng_PART_CODE, blnEOF))
   pData(CONST_PART_NAME) = Trim$(GetParam(out_PART_NAME, lng_PART_NAME, blnEOF))
   pData(CONST_DISPOSAL_NAME) = Trim$(GetParam(out_DISPOSAL_NAME, lng_DISPOSAL_NAME, blnEOF))
   pData(CONST_UNIT_PRICE) = Format_Number(Trim$(GetParam(out_UNIT_PRICE, lng_UNIT_PRICE, blnEOF)), 2, True)
   pData(CONST_QUANTITY) = Format_Number(Trim$(GetParam(out_QUANTITY, lng_QUANTITY, blnEOF)), 0, True)
   pData(CONST_PRICE) = Format_Number(Trim$(GetParam(out_price, lng_price, blnEOF)), 2, True)
   pData(CONST_CURRENT_PRICE) = Format_Number(Trim$(GetParam(out_CURRENT_PRICE, lng_CURRENT_PRICE, blnEOF)), 2, True)
   pData(CONST_LAST_SALES_PRICE) = Format_Number(Trim$(GetParam(out_LAST_SALES_PRICE, lng_LAST_SALES_PRICE, blnEOF)), 2, True)
   pData(CONST_FLAG_DISPOSAL) = Trim$(GetParam(out_FLAG_DISPOSAL, lng_FLAG_DISPOSAL, blnEOF))
   pData(CONST_OPINION_REMARK) = Trim$(GetParam(out_OPINION_REMARK, lng_OPINION_REMARK, blnEOF))
   pData(CONST_DISPOSAL_METHOD_ID) = Trim$(GetParam(out_DISPOSAL_METHOD_ID, lng_DISPOSAL_METHOD_ID, blnEOF))
   pData(CONST_CONFIRM_DISPOSAL_REMARK) = Trim$(GetParam(out_CONFIRM_DISPOSAL_REMARK, lng_CONFIRM_DISPOSAL_REMARK, blnEOF))
   pData(CONST_CONFIRM_DISPOSAL_DATETIME) = ThaiDate(Trim$(GetParam(out_CONFIRM_DISPOSAL_DATETIME, lng_CONFIRM_DISPOSAL_DATETIME, blnEOF)))
   pData(CONST_CONFRIM_DISPOSAL_USER) = Trim$(GetParam(out_CONFRIM_DISPOSAL_USER, lng_CONFRIM_DISPOSAL_USER, blnEOF))
   pData(CONST_FLAG_CAN_EDIT) = Trim$(GetParam(out_FLAG_CAN_EDIT, lng_FLAG_CAN_EDIT, blnEOF))
   
   If pData(CONST_FLAG_DISPOSAL) = FLAG_Y Then
      pData(CONST_DISPOSAL_TH_NAME) = gConstFLAG_CONFIRM_DISPOSAL_NAME_Y
   Else
      pData(CONST_DISPOSAL_TH_NAME) = gConstFLAG_CONFIRM_DISPOSAL_NAME_N
   End If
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
Dim in_JN5_D_ID As String, in_BUDGET_YEAR As String, in_TIMES_NO As String
Dim in_ROW_COUNT As Integer

   If optDisposal(0).value = True Then in_FLAG_CONFIRM_DISPOSAL = FLAG_Y Else in_FLAG_CONFIRM_DISPOSAL = FLAG_N
   If in_FLAG_CONFIRM_DISPOSAL = FLAG_Y Then
      in_DISPOSAL_METHOD_ID = Trim$(mArDisPosal(cboDis.listindex).DISPOSAL_METHOD_ID)
   End If
   in_CONFIRM_DISPOSAL_REMARK = Trim$(txtReMark.Text)

   pSASD = gSaSc.SASDAlloc
   If Not modUtil.SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "FLAG_CONFIRM_DISPOSAL", in_FLAG_CONFIRM_DISPOSAL) Then GoTo BEFORE_EXIT
   
   If in_FLAG_CONFIRM_DISPOSAL = FLAG_Y Then
      If Not modUtil.SASDAddVar(gSaSc, pSASD, "DISPOSAL_METHOD_ID", in_DISPOSAL_METHOD_ID) Then GoTo BEFORE_EXIT
   End If
   
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "JN5_ID", txtDocNo.tag) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "CONFIRM_DISPOSAL_REMARK", in_CONFIRM_DISPOSAL_REMARK) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "USER_NAME", gUserName) Then GoTo BEFORE_EXIT
   
   in_ROW_COUNT = 0
   For i = 1 To mCArray.ItemCount
      If val(mCArray.data(i, CONST_CHKBOX)) <> 0 Then
         in_JN5_D_ID = mCArray.data(i, CONST_JN5_D_ID)
         If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "JN5_D_ID", in_JN5_D_ID, in_ROW_COUNT) Then GoTo BEFORE_EXIT
         in_ROW_COUNT = in_ROW_COUNT + 1
      End If
   Next
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ROW_COUNT", in_ROW_COUNT) Then GoTo BEFORE_EXIT
   mServiceName = "E8_ConfPartDisposalMethod"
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
    Set frmEMSS860 = Nothing
    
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
   cmdFind(0).enabled = cBoolTag(cmdFind(0).tag)
   mLock.UnlockUI
   optDisposal(0).value = True
   mLock.LockUI
   Call Check_Enabled(No_Data_Found)
   Call InitGrid
   If Not LoadData_DisPosal Then Call CHECK_ENABLED_UI(Me, False, cmdExit.Name): GoTo BEFORE_EXIT
   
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
   cmdFind(0).tag = gE8_CMD_SERACH ' lookup ค้นหา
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

Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditCheckBox, "เลือก", 7, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 7, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "JN5_D_ID", 0, jgexAlignCenter, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "MAKE_ID", 0, jgexAlignLeft, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสยี่ห้อ", 10, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อยี่ห้อ", 20, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PART_ID", 0, jgexAlignCenter, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขพัสดุ", 14, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อพัสดุ", 31, jgexAlignLeft)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 15, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "โดยวิธี", 20, jgexAlignLeft)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาต่อหน่าย", 15, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวน", 15, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาซื้อ", 15, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาปัจจุบัน", 15, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาขายทอดตลาดครั้งสุดท้าย", 25, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 0, jgexAlignCenter, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเหตุ", 0, jgexAlignCenter, , , False)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสอ้างอิงวิธีการจำหน่าย", 0, jgexAlignLeft, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเหตุการจำหน่าย/ยังไม่จำหน่าย", 30, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่บันทึกวิธีจำหน่าย", 20, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้ที่บันทึกวิธีจำหน่าย ", 20, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "FLAG_CAN_EDIT", 0, jgexAlignCenter, , , False)
m_TotalWidth = 105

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


Private Sub Check_Enabled(ByVal errcode As Long)
On Error GoTo ErrHandle

If errcode = No_Data_Found Then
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

Private Sub grdEX_BeforeColEdit(ByVal ColIndex As Integer, ByVal Cancel As GridEX20.JSRetBoolean)
   If ColIndex = 1 Then
      If Trim(grdEX.value(CONST_FLAG_CAN_EDIT + 1)) = CAN_EDIT_Y Then
         Debug.Print Trim(grdEX.value(CONST_FLAG_CAN_EDIT + 1))
      Else
         Debug.Print Trim(grdEX.value(CONST_FLAG_CAN_EDIT + 1))
         
         If Trim(grdEX.value(CONST_DISPOSAL_METHOD_ID + 1)) = "1" Then
            Call GetResMsg(0, "รายการวัสดุเครื่องจักรกลนี้ ถูกนำไปประกาศขายทอดตลาดแล้ว", , vbExclamation, MSG_TITLE_EXCLAMATION)
         Else
            Call GetResMsg(0, "รายการวัสดุเครื่องจักรกลนี้ ถูกนำไปจำหน่ายโดยวิธีอื่นแล้ว", , vbExclamation, MSG_TITLE_EXCLAMATION)
         End If
         
         Cancel = True
      End If
   End If
End Sub


Private Sub grdEX_Change()
   On Error Resume Next
   Call CheckGrid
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

Private Sub optDisposal_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

If Index = 0 Then  'จำหน่าย
   cboDis.Visible = True
   lblDis.Visible = True
   cboDis.enabled = True
   txtReMark.Visible = True
   txtReMark.enabled = True
   txtReMark.Text = ""
   cboDis.listindex = -1

Else  'ไม่จำหน่าย

   cboDis.Visible = False
   lblDis.Visible = False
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

Private Sub txtDocNo_Change()
On Error GoTo ErrHandle
mCArray.Clear
mCGridEx.Rebind
cboDis.Text = ""
txtDocNo.tag = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_Change")
   Err.Raise gErrhandler.LastErrNo, "txtDocNo_Change", gErrhandler.LastErrMsg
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

Private Sub txtDocNo_KeyDown(KeyCode As Integer, Shift As Integer)
   On Error GoTo ErrHandle
      If Not mLock.LockUI Then
         Exit Sub
      End If
   Dim sCode As String
   If KeyCode = vbKeyReturn Then
         If Trim$(txtDocNo.Text) = "" Then
            'SendKeys "{TAB}"
         Else
            If Not (cmdSelect.enabled Or cBoolTag(cmdSelect.tag)) Then
               Call ShowMsgbox_NoPermission(TITLE_NAME)
               GoTo BEFORE_EXIT
            End If
            
            sCode = Trim$(txtDocNo.Text)
            If Not ValidateData Then GoTo BEFORE_EXIT
            If txtDocNo.tag = "" Then
               If Not LoadData("E") Then
                  Call Check_Enabled(No_Data_Found)
                  mLock.UnlockUI
                  GoTo BEFORE_EXIT
               End If
            End If
            If grdEX.ItemCount > 0 Then grdEX.Row = 1
            Call Check_Enabled(0)
            Call FillData
            mLock.UnlockUI
            If grdEX.enabled Then grdEX.SetFocus
         End If
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
